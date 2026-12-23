"""Section-Scoped Layout Compactor with Zero-Data-Loss Integrity Proof (`thaikit compact`) — v4.0.

Compacts table margins, line spacing, font sizes, and image heights within targeted sections
(e.g. `ภาคผนวก จ`, `ภาคผนวก ฉ`) to reduce page count while proving 100% content preservation
(character count, table count, table cell count, and image count must match exactly before & after).
"""
from __future__ import annotations

import shutil
from dataclasses import asdict, dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from .xml_guard import validate_docx_xml

EMU_PER_CM = 360000
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"


@dataclass
class ContentFingerprint:
    non_ws_chars: int
    paragraphs: int
    tables: int
    table_cells: int
    images: int


@dataclass
class CompactReport:
    source_path: str
    output_path: str
    sections_targeted: list[str]
    tables_compacted: int
    paragraphs_compacted: int
    images_scaled: int
    before: ContentFingerprint
    after: ContentFingerprint
    integrity_passed: bool
    xml_valid: bool
    backup_path: str | None = None
    notes: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def _p_text(el) -> str:
    return "".join(t.text or "" for t in el.iter(qn("w:t"))).strip()


def _fingerprint_doc(doc: Document) -> ContentFingerprint:
    body = doc.element.body
    all_t = "".join(t.text or "" for t in body.iter(qn("w:t")))
    non_ws = sum(1 for ch in all_t if not ch.isspace())
    paras = len(list(body.iter(qn("w:p"))))
    tbls = len(list(body.iter(qn("w:tbl"))))
    cells = len(list(body.iter(qn("w:tc"))))
    imgs = len(list(body.iter(f"{{{WP_NS}}}extent")))
    return ContentFingerprint(
        non_ws_chars=non_ws,
        paragraphs=paras,
        tables=tbls,
        table_cells=cells,
        images=imgs,
    )


def _set_run_sz(r_el, half_pt: int) -> None:
    rpr = r_el.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        r_el.insert(0, rpr)
    for tag in ("w:sz", "w:szCs"):
        el = rpr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rpr.append(el)
        el.set(qn("w:val"), str(half_pt))


def _set_p_spacing(p_el, before: int = 0, after: int = 20, line: int = 220) -> None:
    ppr = p_el.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        p_el.insert(0, ppr)
    sp = ppr.find(qn("w:spacing"))
    if sp is None:
        sp = OxmlElement("w:spacing")
        ppr.append(sp)
    sp.set(qn("w:before"), str(before))
    sp.set(qn("w:after"), str(after))
    sp.set(qn("w:line"), str(line))
    sp.set(qn("w:lineRule"), "auto")


def _scale_drawing_max_cm(el, max_w_cm: float, max_h_cm: float) -> int:
    max_w = int(max_w_cm * EMU_PER_CM)
    max_h = int(max_h_cm * EMU_PER_CM)
    scaled = 0
    for ext in el.iter(f"{{{WP_NS}}}extent"):
        cx = int(ext.get("cx") or 0)
        cy = int(ext.get("cy") or 0)
        if cx <= 0 or cy <= 0:
            continue
        ratio = min(max_w / cx, max_h / cy, 1.0)
        if ratio < 0.99:
            ncx, ncy = int(cx * ratio), int(cy * ratio)
            ext.set("cx", str(ncx))
            ext.set("cy", str(ncy))
            parent = ext.getparent()
            if parent is not None:
                for a_ext in parent.iter(f"{{{A_NS}}}ext"):
                    if a_ext.get("cx") and a_ext.get("cy"):
                        a_ext.set("cx", str(ncx))
                        a_ext.set("cy", str(ncy))
            scaled += 1
    return scaled


def _detect_section_spans(children: list, target_headers: list[str]) -> set[int]:
    """Identify body child indices belonging to the requested section headings."""
    if not target_headers:
        return set(range(len(children)))
    norm_targets = [t.strip().lower() for t in target_headers if t.strip()]
    selected: set[int] = set()
    active = False

    # Major heading boundary patterns (new chapter or appendix ends current section unless also targeted)
    boundary_prefixes = ("บทที่ ", "บรรณานุกรม", "ภาคผนวก ", "ประวัติผู้จัดทำ")

    for i, el in enumerate(children):
        if el.tag == qn("w:p"):
            txt = _p_text(el)
            low = txt.lower()
            # Skip front-matter TOC entries
            if el.find(f".//{qn('w:instrText')}") is not None or "\t" in txt:
                if active:
                    selected.add(i)
                continue
            if txt and len(txt) <= 120:
                if any(low.startswith(t) for t in norm_targets):
                    active = True
                    selected.add(i)
                    continue
                if active and any(txt.startswith(bp) for bp in boundary_prefixes):
                    active = False
                    continue
        if active:
            selected.add(i)
    return selected


def compact_docx_sections(
    docx_path: str | Path,
    *,
    output_path: str | Path | None = None,
    sections: list[str] | None = None,
    table_font_pt: float = 12.5,
    prose_font_pt: float = 14.0,
    two_up_images: bool = True,
    max_img_w_cm: float = 13.5,
    max_img_h_cm: float = 10.2,
    apply: bool = True,
) -> CompactReport:
    """Compact layout in targeted sections while mathematically verifying 0 data loss."""
    src = Path(docx_path)
    out = Path(output_path) if output_path else src
    doc = Document(str(src))
    before_fp = _fingerprint_doc(doc)

    body = doc.element.body
    children = list(body)
    indices = _detect_section_spans(children, sections or [])

    tbl_half = int(round(table_font_pt * 2))
    prose_half = int(round(prose_font_pt * 2))
    tables_comp = 0
    paras_comp = 0
    imgs_scaled = 0

    for i in sorted(indices):
        el = children[i]
        if el.tag == qn("w:tbl"):
            tables_comp += 1
            tbl_pr = el.find(qn("w:tblPr"))
            if tbl_pr is not None:
                old_m = tbl_pr.find(qn("w:tblCellMar"))
                if old_m is not None:
                    tbl_pr.remove(old_m)
                new_m = OxmlElement("w:tblCellMar")
                for side, val in (("top", "28"), ("bottom", "28"), ("left", "65"), ("right", "65")):
                    me = OxmlElement(f"w:{side}")
                    me.set(qn("w:w"), val)
                    me.set(qn("w:type"), "dxa")
                    new_m.append(me)
                tbl_pr.append(new_m)
            for p_el in el.iter(qn("w:p")):
                _set_p_spacing(p_el, before=0, after=10, line=215)
                for r_el in p_el.findall(qn("w:r")):
                    _set_run_sz(r_el, tbl_half)
            if two_up_images:
                imgs_scaled += _scale_drawing_max_cm(el, max_img_w_cm, max_img_h_cm)
        elif el.tag == qn("w:p"):
            txt = _p_text(el)
            # Keep standalone appendix divider headings intact
            if txt.startswith("ภาคผนวก") and len(txt) <= 80:
                continue
            if txt:
                paras_comp += 1
                _set_p_spacing(el, before=20, after=20, line=220)
                for r_el in el.findall(qn("w:r")):
                    _set_run_sz(r_el, prose_half)
            if two_up_images:
                imgs_scaled += _scale_drawing_max_cm(el, max_img_w_cm, max_img_h_cm)

    after_fp = _fingerprint_doc(doc)
    integrity_ok = before_fp == after_fp

    backup_path: str | None = None
    xml_ok = True
    notes: list[str] = []

    if not integrity_ok:
        notes.append(f"ABORTED: Content fingerprint mismatch! before={before_fp}, after={after_fp}")
        return CompactReport(
            source_path=str(src),
            output_path=str(out),
            sections_targeted=sections or ["ALL"],
            tables_compacted=tables_comp,
            paragraphs_compacted=paras_comp,
            images_scaled=imgs_scaled,
            before=before_fp,
            after=after_fp,
            integrity_passed=False,
            xml_valid=False,
            notes=notes,
        )

    if apply:
        if out.resolve() == src.resolve():
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            bak = src.with_name(f"{src.stem}.{ts}.bak{src.suffix}")
            shutil.copy2(src, bak)
            backup_path = str(bak)
        doc.save(str(out))
        health = validate_docx_xml(out)
        xml_ok = health.is_valid
        if not xml_ok:
            notes.append(f"XML Guard failed: {'; '.join(health.errors)}")
            if backup_path:
                shutil.copy2(backup_path, out)

    return CompactReport(
        source_path=str(src),
        output_path=str(out),
        sections_targeted=sections or ["ALL"],
        tables_compacted=tables_comp,
        paragraphs_compacted=paras_comp,
        images_scaled=imgs_scaled,
        before=before_fp,
        after=after_fp,
        integrity_passed=integrity_ok,
        xml_valid=xml_ok,
        backup_path=backup_path,
        notes=notes,
    )


def format_compact_report(rep: CompactReport) -> str:
    status = "PASS (0 DATA LOSS)" if (rep.integrity_passed and rep.xml_valid) else "FAILED"
    lines = [
        f"=== THAIKIT COMPACT [{status}] ===",
        f"Source    : {rep.source_path}",
        f"Output    : {rep.output_path}",
        f"Sections  : {', '.join(rep.sections_targeted)}",
        f"Compacted : {rep.tables_compacted} tables, {rep.paragraphs_compacted} paragraphs, {rep.images_scaled} images scaled",
        f"Integrity : chars {rep.before.non_ws_chars}=={rep.after.non_ws_chars} | tables {rep.before.tables}=={rep.after.tables} | cells {rep.before.table_cells}=={rep.after.table_cells} | images {rep.before.images}=={rep.after.images}",
        f"XML Guard : {'PASS' if rep.xml_valid else 'FAIL'}",
    ]
    if rep.backup_path:
        lines.append(f"Backup    : {rep.backup_path}")
    for n in rep.notes:
        lines.append(f"  [!] {n}")
    return "\n".join(lines)
