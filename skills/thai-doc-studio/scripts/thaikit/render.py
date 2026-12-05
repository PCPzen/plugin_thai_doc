"""Gate G3 — Real Render Engine (Word COM on Windows + LibreOffice fallback) & PyMuPDF Analysis."""
from __future__ import annotations

import math
import subprocess
import tempfile
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

from .doctor import find_soffice_exe, find_word_exe
from .model import DocumentModel
from .normalize import canonical_for_roundtrip
from .rules.registry import Finding

SUBSTITUTE_HINTS = (
    "loma",
    "tahoma",
    "dejavu",
    "freeserif",
    "freesans",
    "calibri",
    "arial",
    "angsana",
    "cordia",
    "leelawadee",
    "browallia",
    "liberation",
    "noto",
)


@dataclass
class RenderResult:
    status: str  # PASS | PARTIAL | FAIL | UNAVAILABLE
    backend: str  # word-com | libreoffice | external-pdf | none
    pdf_path: str | None = None
    page_count: int = 0
    fonts_used: list[str] = field(default_factory=list)
    substitute_fonts: list[str] = field(default_factory=list)
    true_font_verified: bool = False
    blank_pages: list[int] = field(default_factory=list)
    overflow_pages: list[int] = field(default_factory=list)
    roundtrip_ratio: float = 1.0
    roundtrip_missing_samples: list[str] = field(default_factory=list)
    png_paths: list[str] = field(default_factory=list)
    contact_sheet_path: str | None = None
    findings: list[Finding] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        d = asdict(self)
        d["findings"] = [f.to_dict() for f in self.findings]
        return d


def render_docx_via_word_com(docx_path: Path, pdf_out: Path, timeout_sec: int = 60) -> tuple[bool, str]:
    """Export `.docx` to `.pdf` using real Microsoft Word COM on Windows."""
    ps_script = r"""
param([string]$InPath, [string]$OutPath)
$word = $null
$doc = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($InPath, $false, $true, $false)
    try { $doc.Fields.Update() | Out-Null } catch {}
    # 17 = wdExportFormatPDF
    $doc.ExportAsFixedFormat($OutPath, 17, $false, 0, 0, 1, 1, 0, $true, $true, 1, $true, $true, $false)
    Write-Output "OK"
} catch {
    Write-Error $_.Exception.Message
    exit 1
} finally {
    if ($doc -ne $null) {
        try { $doc.Close($false) } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } catch {}
    }
    if ($word -ne $null) {
        try { $word.Quit() } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
"""
    with tempfile.NamedTemporaryFile("w", suffix=".ps1", delete=False, encoding="utf-8") as tf:
        tf.write(ps_script)
        ps_file = Path(tf.name)
    try:
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ps_file), str(docx_path.resolve()), str(pdf_out.resolve())],
            capture_output=True,
            text=True,
            timeout=timeout_sec,
        )
        if proc.returncode == 0 and pdf_out.exists() and pdf_out.stat().st_size > 0:
            return True, "word-com OK"
        err = (proc.stderr or proc.stdout or "").strip()
        return False, f"word-com failed (rc={proc.returncode}): {err[:240]}"
    except Exception as exc:
        return False, f"word-com exception: {exc}"
    finally:
        try:
            ps_file.unlink(missing_ok=True)
        except OSError:
            pass


def render_docx_via_libreoffice(docx_path: Path, out_dir: Path, soffice_exe: str, timeout_sec: int = 60) -> tuple[bool, Path | None, str]:
    try:
        proc = subprocess.run(
            [soffice_exe, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(docx_path.resolve())],
            capture_output=True,
            text=True,
            timeout=timeout_sec,
        )
        pdf_out = out_dir / f"{docx_path.stem}.pdf"
        if proc.returncode == 0 and pdf_out.exists() and pdf_out.stat().st_size > 0:
            return True, pdf_out, "libreoffice OK"
        err = (proc.stderr or proc.stdout or "").strip()
        return False, None, f"libreoffice failed (rc={proc.returncode}): {err[:240]}"
    except Exception as exc:
        return False, None, f"libreoffice exception: {exc}"


def _render_pngs_and_contact_sheet(pdf_path: Path, png_dir: Path, dpi: int = 120) -> tuple[list[str], str | None]:
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    from PIL import Image

    png_dir.mkdir(parents=True, exist_ok=True)
    pngs: list[str] = []
    doc = fitz.open(str(pdf_path))
    try:
        scale = dpi / 72.0
        mat = fitz.Matrix(scale, scale)
        for idx, page in enumerate(doc, start=1):
            pix = page.get_pixmap(matrix=mat, alpha=False)
            out_file = png_dir / f"page_{idx:02d}.png"
            pix.save(str(out_file))
            pngs.append(str(out_file))
    finally:
        doc.close()

    if not pngs:
        return [], None

    # Build contact sheet grid (3 columns) for rapid visual inspection
    imgs = [Image.open(p) for p in pngs]
    try:
        thumb_w = 420
        thumbs = []
        for im in imgs:
            ratio = thumb_w / im.width
            thumbs.append(im.resize((thumb_w, max(1, int(im.height * ratio))), Image.Resampling.LANCZOS))
        cols = min(3, len(thumbs))
        rows = math.ceil(len(thumbs) / cols)
        cell_h = max(t.height for t in thumbs)
        pad = 16
        sheet = Image.new("RGB", (cols * (thumb_w + pad) + pad, rows * (cell_h + pad) + pad), (240, 240, 240))
        for i, th in enumerate(thumbs):
            r, c = divmod(i, cols)
            sheet.paste(th, (pad + c * (thumb_w + pad), pad + r * (cell_h + pad)))
        sheet_path = png_dir / "contact_sheet.png"
        sheet.save(str(sheet_path))
        return pngs, str(sheet_path)
    finally:
        for im in imgs:
            im.close()


def analyze_rendered_pdf(
    pdf_path: Path,
    model: DocumentModel,
    profile: dict[str, Any],
    backend_name: str,
    png_dir: Path | None = None,
) -> RenderResult:
    """Inspect real rendered PDF via PyMuPDF: fonts (FNT-05), margins/overflow (TBL-05), blanks, tofu, round-trip (ING-06)."""
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz

    res = RenderResult(status="PASS", backend=backend_name, pdf_path=str(pdf_path))
    typo = profile.get("typography", {})
    allowed_fonts_low = [f.lower().replace(" ", "") for f in typo.get("allowed_fonts", ["TH Sarabun New", "TH SarabunPSK"])]

    sec_portrait = next((s for s in model.sections if s.orientation == "portrait"), model.sections[0] if model.sections else None)
    sec_landscape = next((s for s in model.sections if s.orientation == "landscape"), sec_portrait)
    # Convert cm margins to PDF points (1 cm = 28.3465 pt)
    p_left_pt = (sec_portrait.margin_left_cm * 28.3465) if sec_portrait else 72.0
    p_right_pt = (sec_portrait.margin_right_cm * 28.3465) if sec_portrait else 72.0
    l_left_pt = (sec_landscape.margin_left_cm * 28.3465) if sec_landscape else p_left_pt
    l_right_pt = (sec_landscape.margin_right_cm * 28.3465) if sec_landscape else p_right_pt

    doc = fitz.open(str(pdf_path))
    try:
        res.page_count = len(doc)
        fonts_set: set[str] = set()
        subs_set: set[str] = set()
        pdf_all_text_parts: list[str] = []
        tofu_pages: list[int] = []

        for idx, page in enumerate(doc, start=1):
            rect = page.rect
            txt = page.get_text("text") or ""
            pdf_all_text_parts.append(txt)
            if len(txt.strip()) < 3 and len(page.get_images(full=True)) == 0:
                res.blank_pages.append(idx)

            if "\ufffd" in txt or "\u25a1" in txt:
                tofu_pages.append(idx)

            # Fonts actually present in rendered PDF
            for f in page.get_fonts(full=True):
                raw_name = (f[3] or f[4] or "").strip()
                clean_name = raw_name.split("+")[-1] if "+" in raw_name else raw_name
                if not clean_name:
                    continue
                fonts_set.add(clean_name)
                low = clean_name.lower().replace(" ", "").replace("-", "")
                if any(h in low for h in SUBSTITUTE_HINTS) and not any(af in low for af in allowed_fonts_low):
                    subs_set.add(clean_name)

            # Bounding-box overflow check against printable area (orientation-aware; allow 8 pt grace for page numbers/strokes)
            is_land = rect.width > rect.height
            margin_left_pt = l_left_pt if is_land else p_left_pt
            margin_right_pt = l_right_pt if is_land else p_right_pt
            max_x = rect.width - max(18.0, margin_right_pt - 12.0)
            min_x = max(12.0, margin_left_pt - 14.0)
            pdict = page.get_text("dict") or {}
            page_overflow = False
            for blk in pdict.get("blocks", []):
                if blk.get("type") != 0:
                    continue
                for line in blk.get("lines", []):
                    for sp in line.get("spans", []):
                        stxt = sp.get("text", "").strip()
                        if not stxt:
                            continue
                        x0, y0, x1, y1 = sp.get("bbox", [0, 0, 0, 0])
                        # Ignore header/footer bands (top 1.8 cm or bottom 1.8 cm)
                        if y0 < 50.0 or y1 > rect.height - 50.0:
                            continue
                        if x1 > max_x + 6.0 or x0 < min_x - 8.0:
                            page_overflow = True
                            break
                    if page_overflow:
                        break
                if page_overflow:
                    break
            if page_overflow:
                res.overflow_pages.append(idx)

        res.fonts_used = sorted(fonts_set)
        res.substitute_fonts = sorted(subs_set)
        res.true_font_verified = any(
            any(af in f.lower().replace(" ", "").replace("-", "") for af in allowed_fonts_low)
            for f in res.fonts_used
        ) and not res.substitute_fonts

        if res.substitute_fonts or not res.true_font_verified:
            strictness = (profile.get("strictness") or "standard").lower()
            sev = "ERROR" if strictness == "strict" else "INFO"
            res.findings.append(
                Finding(
                    "FNT-05",
                    sev,
                    f"PDF ที่เรนเดอร์ใช้ฟอนต์สำรอง/ไม่พบฟอนต์ตามโปรไฟล์จริง (พบใน PDF: {', '.join(res.fonts_used[:6])}) — ถือเป็นเรนเดอร์เทียบเคียง (PARTIAL)",
                    "rendered.pdf",
                    "FNT-05:substitute_font",
                    False,
                )
            )
            res.notes.append("เรนเดอร์ด้วยฟอนต์เทียบเคียง (ยังไม่มี TH Sarabun New/PSK บนเครื่องเรนเดอร์)")

        if res.blank_pages:
            res.findings.append(
                Finding("PAR-05", "WARN", f"พบหน้าว่างใน PDF ที่เรนเดอร์: หน้า {res.blank_pages}", f"page#{res.blank_pages[0]}", "RND:blank_page", False)
            )
        if res.overflow_pages:
            res.findings.append(
                Finding("TBL-05", "WARN", f"พบข้อความหรือขอบตารางล้นระยะขอบพิมพ์ใน PDF: หน้า {res.overflow_pages}", f"page#{res.overflow_pages[0]}", "TBL-05:margin_overflow", False)
            )
        if tofu_pages:
            res.findings.append(
                Finding("FNT-07", "WARN", f"พบอักขระสี่เหลี่ยมว่าง (tofu/missing glyph) ใน PDF: หน้า {tofu_pages}", f"page#{tofu_pages[0]}", "FNT-07:tofu", False)
            )

        # ING-06: Round-trip text parity (DOCX visible body vs PDF text)
        if model.file_type == "docx":
            pdf_canon = canonical_for_roundtrip("\n".join(pdf_all_text_parts))
            # Check paragraph-level chunks (>= 12 canonical chars) so we catch dropped boxes/cells cleanly
            chunks = []
            for p in model.paragraphs + [p for t in model.tables for r in t.rows for c in r.cells for p in c.paragraphs] + model.textbox_paragraphs:
                vis = "".join(r.text for r in p.runs if not r.vanish).strip()
                c_txt = canonical_for_roundtrip(vis)
                if len(c_txt) >= 12:
                    chunks.append((p.location, vis[:50], c_txt))
            if chunks:
                matched = 0
                for loc, sample, c_txt in chunks:
                    # Check anchor substrings (head & tail) to survive line wraps
                    probe = c_txt[:24]
                    if probe in pdf_canon or c_txt[-20:] in pdf_canon:
                        matched += 1
                    else:
                        if len(res.roundtrip_missing_samples) < 5:
                            res.roundtrip_missing_samples.append(f"{loc}: '{sample}'")
                res.roundtrip_ratio = round(matched / len(chunks), 4)
                if res.roundtrip_ratio < 0.96:
                    res.findings.append(
                        Finding(
                            "ING-06",
                            "ERROR",
                            f"Round-trip DOCX↔PDF ไม่ครบ ({res.roundtrip_ratio*100:.1f}%) พบข้อความหาย/ถูกตัด: {'; '.join(res.roundtrip_missing_samples[:3])}",
                            "rendered.pdf",
                            "ING-06:roundtrip_loss",
                            False,
                        )
                    )
    finally:
        doc.close()

    if png_dir is not None:
        res.png_paths, res.contact_sheet_path = _render_pngs_and_contact_sheet(pdf_path, png_dir)

    if any(f.severity == "ERROR" for f in res.findings):
        res.status = "FAIL"
    elif not res.true_font_verified or any(f.severity == "WARN" for f in res.findings):
        res.status = "PARTIAL"
    else:
        res.status = "PASS"
    return res


def run_render_gate(
    model: DocumentModel,
    profile: dict[str, Any],
    *,
    external_pdf: str | Path | None = None,
    png_dir: str | Path | None = None,
    no_render: bool = False,
) -> RenderResult:
    """Execute Gate G3 using external PDF, Microsoft Word COM, or LibreOffice fallback."""
    if external_pdf:
        p = Path(external_pdf)
        if not p.exists():
            return RenderResult(status="FAIL", backend="external-pdf", notes=[f"External PDF not found: {p}"])
        return analyze_rendered_pdf(p, model, profile, "external-pdf", Path(png_dir) if png_dir else None)

    if model.file_type == "pdf":
        return analyze_rendered_pdf(Path(model.path), model, profile, "direct-pdf", Path(png_dir) if png_dir else None)

    if no_render:
        return RenderResult(status="UNAVAILABLE", backend="none", notes=["ข้ามการเรนเดอร์ตามคำสั่ง (--no-render) — ไม่สามารถรับรองเลย์เอาต์จริงได้"])

    docx_path = Path(model.path)
    out_root = Path(png_dir) if png_dir else Path(tempfile.mkdtemp(prefix="thaikit_render_"))
    out_root.mkdir(parents=True, exist_ok=True)
    pdf_target = out_root / f"{docx_path.stem}.rendered.pdf"

    notes: list[str] = []
    word_exe = find_word_exe()
    if word_exe:
        ok, msg = render_docx_via_word_com(docx_path, pdf_target)
        if ok:
            res = analyze_rendered_pdf(pdf_target, model, profile, "word-com", Path(png_dir) if png_dir else None)
            res.notes.insert(0, "เรนเดอร์ด้วย Microsoft Word จริง (COM)")
            return res
        notes.append(msg)

    soffice = find_soffice_exe()
    if soffice:
        ok, lo_pdf, msg = render_docx_via_libreoffice(docx_path, out_root, soffice)
        if ok and lo_pdf:
            res = analyze_rendered_pdf(lo_pdf, model, profile, "libreoffice", Path(png_dir) if png_dir else None)
            res.notes.insert(0, "เรนเดอร์ด้วย LibreOffice (ผลตัดบรรทัดอาจต่างจาก Word เล็กน้อย)")
            return res
        notes.append(msg)

    notes.append("ไม่สามารถเรนเดอร์ DOCX→PDF ได้ (Word COM/LibreOffice ไม่พร้อมหรือไม่สามารถรันได้ใน sandbox)")
    return RenderResult(status="UNAVAILABLE", backend="none", notes=notes)
