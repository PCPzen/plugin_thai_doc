"""Gate G3 — Real Render Engine v3.0 (Hardened Word COM + LibreOffice fallback, SHA-256 cache, Parallel PyMuPDF & Smart G4 Sampling)."""
from __future__ import annotations

import math
import re
import shutil
import subprocess
import tempfile
import zipfile
from concurrent.futures import ThreadPoolExecutor
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

from .doctor import find_soffice_exe, find_word_exe
from .model import DocumentModel
from .normalize import canonical_for_roundtrip
from .rules.registry import Finding

THAI_CHAR_RE = re.compile(r"[\u0E00-\u0E7F]")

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

RENDER_CACHE_DIR = Path(tempfile.gettempdir()) / "thaikit_render_cache"


@dataclass
class RenderResult:
    status: str  # PASS | PARTIAL | FAIL | UNAVAILABLE
    backend: str  # word-com | word-com-cached | libreoffice | external-pdf | none
    pdf_path: str | None = None
    page_count: int = 0
    fonts_used: list[str] = field(default_factory=list)
    substitute_fonts: list[str] = field(default_factory=list)
    true_font_verified: bool = False
    blank_pages: list[int] = field(default_factory=list)
    overflow_pages: list[int] = field(default_factory=list)
    sampled_pages: list[int] = field(default_factory=list)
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


def _prepare_safe_docx_copy(docx_path: Path) -> Path:
    """Create a temp copy of `.docx` with `<w:updateFields/>` stripped so headless Word COM never hangs on modal dialogs."""
    tmp_copy = Path(tempfile.mktemp(prefix="thaikit_safe_", suffix=".docx"))
    try:
        with zipfile.ZipFile(docx_path, "r") as zin:
            if "word/settings.xml" in zin.namelist():
                settings_raw = zin.read("word/settings.xml").decode("utf-8", errors="ignore")
                if "updateFields" in settings_raw:
                    settings_clean = re.sub(r"<w:updateFields[^/]*/?>", "", settings_raw)
                    with zipfile.ZipFile(tmp_copy, "w", zipfile.ZIP_DEFLATED) as zout:
                        for item in zin.infolist():
                            if item.filename == "word/settings.xml":
                                zout.writestr(item, settings_clean.encode("utf-8"))
                            else:
                                zout.writestr(item, zin.read(item.filename))
                    return tmp_copy
        shutil.copy2(docx_path, tmp_copy)
        return tmp_copy
    except Exception:
        shutil.copy2(docx_path, tmp_copy)
        return tmp_copy


def parse_page_spec(spec: str | None, total_pages: int) -> list[int]:
    """Parse a page specification like `'1-5,12,20-22'` into sorted 1-based page numbers."""
    if not spec or total_pages <= 0:
        return list(range(1, total_pages + 1))
    selected: set[int] = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            try:
                lo = max(1, int(a.strip()))
                hi = min(total_pages, int(b.strip()))
                selected.update(range(lo, hi + 1))
            except ValueError:
                continue
        else:
            try:
                p = int(part)
                if 1 <= p <= total_pages:
                    selected.add(p)
            except ValueError:
                continue
    return sorted(selected) if selected else list(range(1, total_pages + 1))


def select_smart_g4_pages(
    pdf_path: Path,
    overflow_pages: list[int],
    blank_pages: list[int],
    max_pages: int = 18,
) -> list[int]:
    """Select high-risk pages for token-efficient G4 visual audit (cover, TOC, overflows, blanks, diagrams, dividers, end)."""
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz

    doc = fitz.open(str(pdf_path))
    try:
        n = len(doc)
        if n <= max_pages:
            return list(range(1, n + 1))

        picks: list[int] = []
        seen: set[int] = set()

        def _add(p: int):
            if 1 <= p <= n and p not in seen and len(picks) < max_pages:
                seen.add(p)
                picks.append(p)

        # 1. Cover + Front matter / TOC (pages 1..4) and last page
        for p in (1, 2, 3, 4, n):
            _add(p)
        # 2. All detected overflow & blank pages
        for p in overflow_pages[:5]:
            _add(p)
        for p in blank_pages[:3]:
            _add(p)
        # 3. Pages with images/diagrams or chapter/appendix dividers
        image_pages: list[int] = []
        divider_pages: list[int] = []
        for idx, page in enumerate(doc, start=1):
            if idx in seen:
                continue
            txt = (page.get_text("text") or "").strip()
            if page.get_images(full=True):
                image_pages.append(idx)
            elif len(txt) < 120 and ("ภาคผนวก" in txt or "บทที่" in txt):
                divider_pages.append(idx)
        for p in divider_pages[:3]:
            _add(p)
        # Evenly sample image/diagram pages
        if image_pages and len(picks) < max_pages:
            rem = max_pages - len(picks)
            step = max(1, len(image_pages) // max(1, rem))
            for p in image_pages[::step]:
                _add(p)
        # Fill any remaining budget evenly across body
        if len(picks) < max_pages:
            step = max(1, n // max(1, max_pages - len(picks) + 1))
            for p in range(step, n, step):
                _add(p)
        return sorted(picks)
    finally:
        doc.close()


def render_docx_via_word_com(
    docx_path: Path,
    pdf_out: Path,
    timeout_sec: int = 120,
    *,
    update_toc_in_place: bool = False,
) -> tuple[bool, str]:
    """Export `.docx` to `.pdf` using real Microsoft Word COM on Windows (hardened against modal hangs)."""
    safe_copy: Path | None = None
    in_path = docx_path.resolve()
    if not update_toc_in_place:
        safe_copy = _prepare_safe_docx_copy(docx_path)
        in_path = safe_copy.resolve()

    ps_script = r"""
param([string]$InPath, [string]$OutPath, [string]$SaveInPlace)
$word = $null
$doc = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    try { $word.AutomationSecurity = 3 } catch {}
    $readOnly = ($SaveInPlace -ne "1")
    $doc = $word.Documents.Open($InPath, $false, $readOnly, $false)
    if ($SaveInPlace -eq "1") {
        try {
            foreach ($toc in $doc.TablesOfContents) { $toc.Update() | Out-Null }
            foreach ($tof in $doc.TablesOfFigures) { $tof.Update() | Out-Null }
            $doc.Fields.Update() | Out-Null
            $doc.Save()
        } catch {}
    }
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
            [
                "powershell",
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                str(ps_file),
                str(in_path),
                str(pdf_out.resolve()),
                "1" if update_toc_in_place else "0",
            ],
            capture_output=True,
            text=True,
            timeout=timeout_sec,
        )
        if proc.returncode == 0 and pdf_out.exists() and pdf_out.stat().st_size > 0:
            return True, "word-com OK"
        err = (proc.stderr or proc.stdout or "").strip()
        return False, f"word-com failed (rc={proc.returncode}): {err[:240]}"
    except subprocess.TimeoutExpired:
        return False, f"word-com timed out after {timeout_sec}s"
    except Exception as exc:
        return False, f"word-com exception: {exc}"
    finally:
        try:
            ps_file.unlink(missing_ok=True)
        except OSError:
            pass
        if safe_copy is not None:
            try:
                safe_copy.unlink(missing_ok=True)
            except OSError:
                pass


def render_docx_via_libreoffice(docx_path: Path, out_dir: Path, soffice_exe: str, timeout_sec: int = 90) -> tuple[bool, Path | None, str]:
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


def _render_single_page_worker(args: tuple[str, int, str, float]) -> str:
    pdf_str, page_num, out_path, scale = args
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz

    doc = fitz.open(pdf_str)
    try:
        page = doc[page_num - 1]
        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
        pix.save(out_path)
        return out_path
    finally:
        doc.close()


def _render_pngs_and_contact_sheet(
    pdf_path: Path,
    png_dir: Path,
    dpi: int = 120,
    page_indices: list[int] | None = None,
    max_workers: int = 4,
) -> tuple[list[str], str | None]:
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    from PIL import Image

    png_dir.mkdir(parents=True, exist_ok=True)
    doc = fitz.open(str(pdf_path))
    total = len(doc)
    doc.close()
    if total == 0:
        return [], None

    targets = page_indices if page_indices else list(range(1, total + 1))
    scale = dpi / 72.0
    tasks = [(str(pdf_path), idx, str(png_dir / f"page_{idx:03d}.png"), scale) for idx in targets]

    if len(tasks) <= 4 or max_workers <= 1:
        pngs = [_render_single_page_worker(t) for t in tasks]
    else:
        with ThreadPoolExecutor(max_workers=min(max_workers, len(tasks))) as pool:
            pngs = list(pool.map(_render_single_page_worker, tasks))

    if not pngs:
        return [], None

    # Build contact sheet grid (3 columns; cap to first 36 rendered pages to keep file size fast & crisp)
    sheet_sources = pngs[:36]
    imgs = [Image.open(p) for p in sheet_sources]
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
    *,
    pages: str | None = None,
    smart_sample: bool = False,
) -> RenderResult:
    """Inspect real rendered PDF via PyMuPDF: fonts (FNT-05), margins/overflow (TBL-05), blanks, tofu, round-trip (ING-06)."""
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz

    res = RenderResult(status="PASS", backend=backend_name, pdf_path=str(pdf_path))
    typo = profile.get("typography", {})
    allowed_fonts_low = [f.lower().replace(" ", "").replace("-", "") for f in typo.get("allowed_fonts", ["TH Sarabun New", "TH SarabunPSK"])]

    sec_portrait = next((s for s in model.sections if s.orientation == "portrait"), model.sections[0] if model.sections else None)
    sec_landscape = next((s for s in model.sections if s.orientation == "landscape"), sec_portrait)
    p_left_pt = (sec_portrait.margin_left_cm * 28.3465) if sec_portrait else 72.0
    p_right_pt = (sec_portrait.margin_right_cm * 28.3465) if sec_portrait else 72.0
    l_left_pt = (sec_landscape.margin_left_cm * 28.3465) if sec_landscape else p_left_pt
    l_right_pt = (sec_landscape.margin_right_cm * 28.3465) if sec_landscape else p_right_pt

    doc = fitz.open(str(pdf_path))
    try:
        res.page_count = len(doc)
        fonts_set: set[str] = set()
        thai_fonts_set: set[str] = set()
        thai_subs_set: set[str] = set()
        pdf_all_text_parts: list[str] = []
        tofu_pages: list[int] = []
        toc_error_pages: list[tuple[int, str]] = []
        orphan_heading_pages: list[tuple[int, str]] = []
        toc_err_re = re.compile(r"(Error!\s*Bookmark|No table of figures entries found|TOC\s*\\o)")
        orphan_head_re = re.compile(r"^(ตารางที่\s+|ขั้นที่\s*\d|ขั้นตอนที่\s*\d|ตอนที่\s*\d|ส่วนที่\s*\d)")

        for idx, page in enumerate(doc, start=1):
            rect = page.rect
            txt = page.get_text("text") or ""
            pdf_all_text_parts.append(txt)
            if len(txt.strip()) < 3 and len(page.get_images(full=True)) == 0:
                res.blank_pages.append(idx)

            if "\ufffd" in txt or "\u25a1" in txt:
                tofu_pages.append(idx)

            m_toc = toc_err_re.search(txt)
            if m_toc:
                toc_error_pages.append((idx, m_toc.group(1)))

            for f in page.get_fonts(full=True):
                raw_name = (f[3] or f[4] or "").strip()
                clean_name = raw_name.split("+")[-1] if "+" in raw_name else raw_name
                if clean_name:
                    fonts_set.add(clean_name)

            # Orientation-aware margin overflow, Thai-span font verification & bottom-of-page orphan check
            is_land = rect.width > rect.height
            margin_left_pt = l_left_pt if is_land else p_left_pt
            margin_right_pt = l_right_pt if is_land else p_right_pt
            max_x = rect.width - max(18.0, margin_right_pt - 12.0)
            min_x = max(12.0, margin_left_pt - 14.0)
            pdict = page.get_text("dict") or {}
            page_overflow = False
            last_body_y0 = 0.0
            last_body_txt = ""
            for blk in pdict.get("blocks", []):
                if blk.get("type") != 0:
                    continue
                for line in blk.get("lines", []):
                    ltxt_parts = []
                    lx0, ly0, lx1, ly1 = line.get("bbox", [0, 0, 0, 0])
                    for sp in line.get("spans", []):
                        stxt = sp.get("text", "").strip()
                        if not stxt:
                            continue
                        ltxt_parts.append(stxt)
                        # Track fonts specifically used for Thai spans (avoids false positives from Arial/Calibri bullets)
                        if THAI_CHAR_RE.search(stxt):
                            sf = (sp.get("font") or "").split("+")[-1].strip()
                            if sf:
                                thai_fonts_set.add(sf)
                                sf_low = sf.lower().replace(" ", "").replace("-", "")
                                if any(h in sf_low for h in SUBSTITUTE_HINTS) and not any(af in sf_low for af in allowed_fonts_low):
                                    thai_subs_set.add(sf)

                        if not page_overflow:
                            x0, y0, x1, y1 = sp.get("bbox", [0, 0, 0, 0])
                            if y0 < 50.0 or y1 > rect.height - 50.0:
                                continue
                            if x1 > max_x + 6.0 or x0 < min_x - 8.0:
                                page_overflow = True
                    ltxt = " ".join(ltxt_parts).strip()
                    if ltxt and ly0 >= 52.0 and ly1 <= rect.height - 42.0 and ly0 >= last_body_y0:
                        last_body_y0 = ly0
                        last_body_txt = ltxt
            if page_overflow:
                res.overflow_pages.append(idx)
            if last_body_txt and last_body_y0 > rect.height * 0.74 and orphan_head_re.match(last_body_txt) and "...." not in last_body_txt:
                orphan_heading_pages.append((idx, last_body_txt[:50]))

        res.fonts_used = sorted(fonts_set)
        res.substitute_fonts = sorted(thai_subs_set)
        # Verify against Thai-span fonts first (or all fonts if document has no Thai text)
        check_pool = thai_fonts_set if thai_fonts_set else fonts_set
        has_allowed_font = any(
            any(af in f.lower().replace(" ", "").replace("-", "") for af in allowed_fonts_low)
            for f in check_pool
        )
        res.true_font_verified = has_allowed_font and not res.substitute_fonts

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
        if toc_error_pages:
            samples = ", ".join(f"หน้า {p} ({msg})" for p, msg in toc_error_pages[:4])
            res.findings.append(
                Finding(
                    "TOC-01",
                    "ERROR",
                    f"พบข้อผิดพลาดสารบัญ/Bookmark ใน PDF: {samples} — แก้ได้ด้วย thaikit fix --wire-lot-lof --repair-toc",
                    f"page#{toc_error_pages[0][0]}",
                    "TOC-01:broken_toc_bookmark",
                    True,
                )
            )
        if orphan_heading_pages:
            samples = ", ".join(f"หน้า {p} ('{t}')" for p, t in orphan_heading_pages[:4])
            res.findings.append(
                Finding(
                    "LAY-01",
                    "WARN",
                    f"พบหัวข้อ/คำบรรยายตารางค้างเดี่ยวอยู่ท้ายหน้าจำนวน {len(orphan_heading_pages)} จุด: {samples} — แก้ได้ด้วย thaikit fix --prevent-orphans",
                    f"page#{orphan_heading_pages[0][0]}",
                    "LAY-01:orphan_bottom_heading",
                    True,
                )
            )

        # ING-06: Round-trip text parity (DOCX visible body vs PDF text)
        if model.file_type == "docx":
            pdf_canon = canonical_for_roundtrip("\n".join(pdf_all_text_parts))
            chunks = []
            for p in model.paragraphs + [p for t in model.tables for r in t.rows for c in r.cells for p in c.paragraphs] + model.textbox_paragraphs:
                vis = "".join(r.text for r in p.runs if not r.vanish).strip()
                c_txt = canonical_for_roundtrip(vis)
                if len(c_txt) >= 12:
                    chunks.append((p.location, vis[:50], c_txt))
            if chunks:
                matched = 0
                for loc, sample, c_txt in chunks:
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
        if pages:
            target_pages = parse_page_spec(pages, res.page_count)
        elif smart_sample:
            target_pages = select_smart_g4_pages(pdf_path, res.overflow_pages, res.blank_pages)
        else:
            target_pages = list(range(1, res.page_count + 1))
        res.sampled_pages = target_pages
        res.png_paths, res.contact_sheet_path = _render_pngs_and_contact_sheet(pdf_path, png_dir, page_indices=target_pages)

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
    pdf_out: str | Path | None = None,
    no_render: bool = False,
    pages: str | None = None,
    smart_sample: bool = False,
    use_cache: bool = True,
    update_toc: bool = False,
) -> RenderResult:
    """Execute Gate G3 using external PDF, SHA-256 render cache, Microsoft Word COM, or LibreOffice fallback."""
    if external_pdf:
        p = Path(external_pdf)
        if not p.exists():
            return RenderResult(status="FAIL", backend="external-pdf", notes=[f"External PDF not found: {p}"])
        return analyze_rendered_pdf(p, model, profile, "external-pdf", Path(png_dir) if png_dir else None, pages=pages, smart_sample=smart_sample)

    if model.file_type == "pdf":
        return analyze_rendered_pdf(Path(model.path), model, profile, "direct-pdf", Path(png_dir) if png_dir else None, pages=pages, smart_sample=smart_sample)

    if no_render:
        return RenderResult(status="UNAVAILABLE", backend="none", notes=["ข้ามการเรนเดอร์ตามคำสั่ง (--no-render) — ไม่สามารถรับรองเลย์เอาต์จริงได้"])

    docx_path = Path(model.path)
    out_root = Path(png_dir) if png_dir else Path(tempfile.mkdtemp(prefix="thaikit_render_"))
    out_root.mkdir(parents=True, exist_ok=True)

    # Check SHA-256 render cache (bypass if update_toc=True)
    RENDER_CACHE_DIR.mkdir(parents=True, exist_ok=True)
    cached_pdf = RENDER_CACHE_DIR / f"{model.sha256[:24]}.pdf"
    if use_cache and not update_toc and cached_pdf.exists() and cached_pdf.stat().st_size > 0:
        if pdf_out:
            Path(pdf_out).parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(cached_pdf, pdf_out)
        res = analyze_rendered_pdf(cached_pdf, model, profile, "word-com-cached", Path(png_dir) if png_dir else None, pages=pages, smart_sample=smart_sample)
        res.notes.insert(0, "ใช้ PDF จาก SHA-256 Render Cache (ไฟล์ไม่เปลี่ยนแปลง)")
        return res

    pdf_target = Path(pdf_out) if pdf_out else (out_root / f"{docx_path.stem}.rendered.pdf")
    pdf_target.parent.mkdir(parents=True, exist_ok=True)

    notes: list[str] = []
    word_exe = find_word_exe()
    if word_exe:
        ok, msg = render_docx_via_word_com(docx_path, pdf_target, update_toc_in_place=update_toc)
        if ok:
            try:
                shutil.copy2(pdf_target, cached_pdf)
            except OSError:
                pass
            res = analyze_rendered_pdf(pdf_target, model, profile, "word-com", Path(png_dir) if png_dir else None, pages=pages, smart_sample=smart_sample)
            res.notes.insert(0, "เรนเดอร์ด้วย Microsoft Word จริง (COM)")
            return res
        notes.append(msg)

    soffice = find_soffice_exe()
    if soffice:
        ok, lo_pdf, msg = render_docx_via_libreoffice(docx_path, out_root, soffice)
        if ok and lo_pdf:
            if pdf_out and lo_pdf.resolve() != Path(pdf_out).resolve():
                shutil.copy2(lo_pdf, pdf_out)
            try:
                shutil.copy2(lo_pdf, cached_pdf)
            except OSError:
                pass
            res = analyze_rendered_pdf(lo_pdf, model, profile, "libreoffice", Path(png_dir) if png_dir else None, pages=pages, smart_sample=smart_sample)
            res.notes.insert(0, "เรนเดอร์ด้วย LibreOffice (ผลตัดบรรทัดอาจต่างจาก Word เล็กน้อย)")
            return res
        notes.append(msg)

    notes.append("ไม่สามารถเรนเดอร์ DOCX→PDF ได้ (Word COM/LibreOffice ไม่พร้อมหรือไม่สามารถรันได้ใน sandbox)")
    return RenderResult(status="UNAVAILABLE", backend="none", notes=notes)
