"""Document Merger / Binder (`thaikit merge`) — merge multiple `.docx` files with full OOXML relationship, numbering, style, and section integrity."""
from __future__ import annotations

import copy
import io
import json
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

import yaml
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm

from .format_book import (
    _add_page_number_field,
    _enable_update_fields,
    _set_pg_num_type,
    _set_rfonts,
    _set_sz,
    format_book_docx,
)

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V_NS = "urn:schemas-microsoft-com:vml"


@dataclass
class MergeItem:
    path: str
    role: str = "body"  # cover | front | body | appendix
    orientation: str = "portrait"  # portrait | landscape


@dataclass
class MergeReport:
    output_path: str
    profile_name: str
    items_merged: int
    images_copied: int = 0
    hyperlinks_copied: int = 0
    numberings_remapped: int = 0
    styles_copied: int = 0
    toc_inserted: bool = False
    formatted: bool = False
    warnings: list[str] = field(default_factory=list)
    sources: list[dict[str, str]] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def load_merge_manifest(manifest_path: str | Path) -> tuple[list[MergeItem], dict[str, Any]]:
    """Load a YAML merge manifest describing book parts, roles, orientations, and options."""
    mp = Path(manifest_path)
    data = yaml.safe_load(mp.read_text(encoding="utf-8")) or {}
    base_dir = mp.parent
    items: list[MergeItem] = []
    for raw in data.get("items", []):
        if isinstance(raw, str):
            p = Path(raw)
            if not p.is_absolute():
                p = base_dir / p
            items.append(MergeItem(path=str(p)))
        elif isinstance(raw, dict):
            p = Path(str(raw["path"]))
            if not p.is_absolute():
                p = base_dir / p
            items.append(
                MergeItem(
                    path=str(p),
                    role=str(raw.get("role", "body")),
                    orientation=str(raw.get("orientation", "portrait")),
                )
            )
    opts = {
        "profile": data.get("profile", "report-th"),
        "insert_toc": bool(data.get("insert_toc", False)),
        "insert_lot": bool(data.get("insert_lot", False)),
        "insert_lof": bool(data.get("insert_lof", False)),
        "page_number_position": str(data.get("page_number_position", "header-right")),
        "format_after_merge": bool(data.get("format_after_merge", False)),
    }
    return items, opts


def _copy_missing_styles(src_doc: Document, dst_doc: Document) -> int:
    dst_styles = dst_doc.styles.element
    existing_ids = {
        st.get(qn("w:styleId"))
        for st in dst_styles.findall(qn("w:style"))
        if st.get(qn("w:styleId"))
    }
    copied = 0
    for st in src_doc.styles.element.findall(qn("w:style")):
        sid = st.get(qn("w:styleId"))
        if sid and sid not in existing_ids:
            dst_styles.append(copy.deepcopy(st))
            existing_ids.add(sid)
            copied += 1
    return copied


def _remap_numbering(src_doc: Document, dst_doc: Document) -> tuple[dict[str, str], int]:
    """Copy source numbering definitions into dst_doc with fresh non-colliding IDs."""
    try:
        src_num_part = src_doc.part.numbering_part
    except NotImplementedError:
        return {}, 0
    if src_num_part is None:
        return {}, 0
    src_el = src_num_part.element
    src_abs = src_el.findall(qn("w:abstractNum"))
    src_nums = src_el.findall(qn("w:num"))
    if not src_abs and not src_nums:
        return {}, 0

    dst_el = dst_doc.part.numbering_part.element
    existing_abs = [
        int(x.get(qn("w:abstractNumId")))
        for x in dst_el.findall(qn("w:abstractNum"))
        if x.get(qn("w:abstractNumId")) and x.get(qn("w:abstractNumId")).isdigit()
    ]
    existing_nums = [
        int(x.get(qn("w:numId")))
        for x in dst_el.findall(qn("w:num"))
        if x.get(qn("w:numId")) and x.get(qn("w:numId")).isdigit()
    ]
    next_abs = (max(existing_abs) if existing_abs else 0) + 1
    next_num = (max(existing_nums) if existing_nums else 0) + 1

    abs_map: dict[str, str] = {}
    first_num = dst_el.find(qn("w:num"))
    for ab in src_abs:
        old_id = ab.get(qn("w:abstractNumId"))
        if old_id is None:
            continue
        new_id = str(next_abs)
        next_abs += 1
        abs_map[old_id] = new_id
        cloned = copy.deepcopy(ab)
        cloned.set(qn("w:abstractNumId"), new_id)
        if first_num is not None:
            first_num.addprevious(cloned)
        else:
            dst_el.append(cloned)

    num_map: dict[str, str] = {}
    for nm in src_nums:
        old_id = nm.get(qn("w:numId"))
        if old_id is None:
            continue
        new_id = str(next_num)
        next_num += 1
        num_map[old_id] = new_id
        cloned = copy.deepcopy(nm)
        cloned.set(qn("w:numId"), new_id)
        ab_ref = cloned.find(qn("w:abstractNumId"))
        if ab_ref is not None:
            old_ab = ab_ref.get(qn("w:val"))
            if old_ab in abs_map:
                ab_ref.set(qn("w:val"), abs_map[old_ab])
        dst_el.append(cloned)

    return num_map, len(num_map)


def _copy_relationships(src_doc: Document, dst_doc: Document) -> tuple[dict[str, str], int, int]:
    """Copy images and external hyperlinks from src_doc into dst_doc, returning old_rId -> new_rId."""
    rid_map: dict[str, str] = {}
    img_cnt = 0
    link_cnt = 0
    for old_rid, rel in src_doc.part.rels.items():
        if rel.reltype == RT.IMAGE and not rel.is_external:
            try:
                blob = rel.target_part.blob
                new_rid, _ = dst_doc.part.get_or_add_image(io.BytesIO(blob))
                rid_map[old_rid] = new_rid
                img_cnt += 1
            except Exception:
                continue
        elif rel.reltype == RT.HYPERLINK and rel.is_external:
            try:
                new_rid = dst_doc.part.relate_to(rel.target_ref, RT.HYPERLINK, is_external=True)
                rid_map[old_rid] = new_rid
                link_cnt += 1
            except Exception:
                continue
    return rid_map, img_cnt, link_cnt


def _rewrite_element_ids(el, rid_map: dict[str, str], num_map: dict[str, str]) -> None:
    """Rewrite relationship IDs and numIds in a cloned XML subtree."""
    rel_attrs = (f"{{{R_NS}}}embed", f"{{{R_NS}}}link", f"{{{R_NS}}}id")
    for node in el.iter():
        for attr in rel_attrs:
            old_val = node.get(attr)
            if old_val and old_val in rid_map:
                node.set(attr, rid_map[old_val])
        if node.tag == qn("w:numId"):
            old_nid = node.get(qn("w:val"))
            if old_nid and old_nid in num_map:
                node.set(qn("w:val"), num_map[old_nid])


def _apply_section_geometry(sec, profile: dict[str, Any], orientation: str) -> None:
    page_cfg = profile.get("page", {})
    margins = page_cfg.get("margins_cm", {})
    w_cm = float(page_cfg.get("width_cm", 21.0))
    h_cm = float(page_cfg.get("height_cm", 29.7))
    if orientation == "landscape":
        sec.orientation = WD_ORIENT.LANDSCAPE
        sec.page_width = Cm(h_cm)
        sec.page_height = Cm(w_cm)
    else:
        sec.orientation = WD_ORIENT.PORTRAIT
        sec.page_width = Cm(w_cm)
        sec.page_height = Cm(h_cm)
    sec.top_margin = Cm(float(margins.get("top", 2.54)))
    sec.bottom_margin = Cm(float(margins.get("bottom", 2.54)))
    sec.left_margin = Cm(float(margins.get("left", 2.54)))
    sec.right_margin = Cm(float(margins.get("right", 2.54)))


def _configure_section_numbering(
    sec,
    role: str,
    *,
    is_first_of_role: bool,
    position: str,
    font_name: str,
    size_pt: float,
) -> None:
    sec.header.is_linked_to_previous = False
    sec.footer.is_linked_to_previous = False
    # Clear existing header/footer paragraphs cleanly
    for part in (sec.header, sec.footer):
        for p in part.paragraphs:
            p.text = ""

    if role == "cover":
        _set_pg_num_type(sec, "none")
        return

    if role == "front":
        _set_pg_num_type(sec, "thaiLetters", 1 if is_first_of_role else None)
    else:
        _set_pg_num_type(sec, "decimal", 1 if (role == "body" and is_first_of_role) else None)

    target_part = sec.footer if position == "footer-center" else sec.header
    align = "center" if position == "footer-center" else "right"
    _add_page_number_field(target_part.paragraphs[0], font_name, size_pt, align)


def _insert_field_paragraph(doc: Document, title: str, instr: str, placeholder: str, font_name: str, h_pt: float, body_pt: float) -> None:
    p_title = doc.add_paragraph()
    ppr = p_title._p.get_or_add_pPr()
    ppr.append(parse_xml(f'<w:jc {nsdecls("w")} w:val="center"/>'))
    ppr.append(OxmlElement("w:keepNext"))
    r_t = p_title.add_run(title)
    rpr_t = r_t._r.get_or_add_rPr()
    _set_rfonts(rpr_t, font_name)
    _set_sz(rpr_t, h_pt)
    rpr_t.append(OxmlElement("w:b"))
    rpr_t.append(OxmlElement("w:bCs"))

    p_fld = doc.add_paragraph()
    p_el = p_fld._p
    for kind in ("begin",):
        r = OxmlElement("w:r")
        fc = OxmlElement("w:fldChar")
        fc.set(qn("w:fldCharType"), kind)
        r.append(fc)
        p_el.append(r)
    r_i = OxmlElement("w:r")
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = f" {instr} "
    r_i.append(it)
    p_el.append(r_i)
    r_s = OxmlElement("w:r")
    fc_s = OxmlElement("w:fldChar")
    fc_s.set(qn("w:fldCharType"), "separate")
    r_s.append(fc_s)
    p_el.append(r_s)

    r_p = p_fld.add_run(placeholder)
    rpr_p = r_p._r.get_or_add_rPr()
    _set_rfonts(rpr_p, font_name)
    _set_sz(rpr_p, body_pt)

    r_e = OxmlElement("w:r")
    fc_e = OxmlElement("w:fldChar")
    fc_e.set(qn("w:fldCharType"), "end")
    r_e.append(fc_e)
    p_el.append(r_e)


def merge_docx_files(
    items: list[MergeItem],
    output_path: str | Path,
    profile: dict[str, Any],
    *,
    insert_toc: bool = False,
    insert_lot: bool = False,
    insert_lof: bool = False,
    page_number_position: str = "header-right",
    format_after_merge: bool = False,
) -> MergeReport:
    """Merge multiple `.docx` files into a single cohesive book/document."""
    if not items:
        raise ValueError("No input .docx files provided for merge")

    dst_path = Path(output_path)
    dst_doc = Document()
    # Remove default initial empty paragraph once we populate content
    initial_empty_p = dst_doc.paragraphs[0]._p if dst_doc.paragraphs else None

    typo = profile.get("typography", {})
    main_font = str(typo.get("font_name", "TH Sarabun New"))
    roles_cfg = typo.get("roles", {})
    body_pt = float(roles_cfg.get("body_pt", 16))
    h1_pt = float(roles_cfg.get("heading1_pt", 18))

    report = MergeReport(
        output_path=str(dst_path),
        profile_name=str(profile.get("name", "custom")),
        items_merged=0,
    )

    seen_roles: set[str] = set()
    toc_done = False

    def _maybe_insert_front_toc(next_role: str) -> None:
        nonlocal toc_done
        if toc_done or not (insert_toc or insert_lot or insert_lof):
            return
        if next_role not in {"body", "appendix"}:
            return
        sec = dst_doc.sections[0] if report.items_merged == 0 else dst_doc.add_section(WD_SECTION.NEW_PAGE)
        _apply_section_geometry(sec, profile, "portrait")
        first_front = "front" not in seen_roles
        seen_roles.add("front")
        _configure_section_numbering(
            sec, "front", is_first_of_role=first_front, position=page_number_position, font_name=main_font, size_pt=body_pt
        )
        if insert_toc:
            _insert_field_paragraph(
                dst_doc, "สารบัญ", 'TOC \\o "1-3" \\h \\z \\u', "อัปเดตฟิลด์ใน Word (คลิกขวา > Update Field หรือ F9) เพื่อแสดงสารบัญ", main_font, h1_pt, body_pt
            )
        if insert_lot:
            _insert_field_paragraph(
                dst_doc, "สารบัญตาราง", 'TOC \\h \\z \\c "Table"', "อัปเดตฟิลด์ใน Word เพื่อแสดงสารบัญตาราง", main_font, h1_pt, body_pt
            )
        if insert_lof:
            _insert_field_paragraph(
                dst_doc, "สารบัญภาพ", 'TOC \\h \\z \\c "Figure"', "อัปเดตฟิลด์ใน Word เพื่อแสดงสารบัญภาพ", main_font, h1_pt, body_pt
            )
        toc_done = True
        report.toc_inserted = True

    for item in items:
        src_p = Path(item.path)
        if not src_p.exists():
            raise FileNotFoundError(f"Merge input not found: {src_p}")

        _maybe_insert_front_toc(item.role)

        # Create or reuse section
        if report.items_merged == 0 and not toc_done:
            sec = dst_doc.sections[0]
        else:
            sec = dst_doc.add_section(WD_SECTION.NEW_PAGE)

        _apply_section_geometry(sec, profile, item.orientation)
        is_first_role = item.role not in seen_roles
        seen_roles.add(item.role)
        _configure_section_numbering(
            sec,
            item.role,
            is_first_of_role=is_first_role,
            position=page_number_position,
            font_name=main_font,
            size_pt=body_pt,
        )

        src_doc = Document(str(src_p))
        report.styles_copied += _copy_missing_styles(src_doc, dst_doc)
        rid_map, img_c, lnk_c = _copy_relationships(src_doc, dst_doc)
        report.images_copied += img_c
        report.hyperlinks_copied += lnk_c
        num_map, num_c = _remap_numbering(src_doc, dst_doc)
        report.numberings_remapped += num_c

        dst_body = dst_doc.element.body
        tail_sect = dst_body.find(qn("w:sectPr"))

        for child in src_doc.element.body:
            if child.tag == qn("w:sectPr"):
                continue
            cloned = copy.deepcopy(child)
            # Strip inline sectPr inside paragraphs to avoid unexpected mid-chapter breaks
            if cloned.tag == qn("w:p"):
                ppr = cloned.find(qn("w:pPr"))
                if ppr is not None:
                    sp = ppr.find(qn("w:sectPr"))
                    if sp is not None:
                        ppr.remove(sp)
            _rewrite_element_ids(cloned, rid_map, num_map)
            if tail_sect is not None:
                tail_sect.addprevious(cloned)
            else:
                dst_body.append(cloned)

        report.items_merged += 1
        report.sources.append({"path": str(src_p), "role": item.role, "orientation": item.orientation})

    # Clean up the default initial empty paragraph if it has no sectPr
    if initial_empty_p is not None and initial_empty_p.getparent() is not None:
        ppr0 = initial_empty_p.find(qn("w:pPr"))
        if ppr0 is None or ppr0.find(qn("w:sectPr")) is None:
            if not "".join(t.text or "" for t in initial_empty_p.findall(f".//{qn('w:t')}")).strip():
                initial_empty_p.getparent().remove(initial_empty_p)

    _enable_update_fields(dst_doc)
    dst_path.parent.mkdir(parents=True, exist_ok=True)
    dst_doc.save(str(dst_path))

    if format_after_merge:
        # Preserve merge's cover/front/body page numbering by passing page_numbers="none"
        format_book_docx(dst_path, profile, output_path=dst_path, apply=True, page_numbers="none")
        report.formatted = True

    return report


def format_merge_report(rep: MergeReport) -> str:
    lines = [
        "=== THAIKIT MERGE BOOK ===",
        f"Output     : {rep.output_path}",
        f"Profile    : {rep.profile_name}",
        f"Files      : {rep.items_merged}",
        f"Assets     : images={rep.images_copied} · hyperlinks={rep.hyperlinks_copied} · numberings={rep.numberings_remapped} · styles={rep.styles_copied}",
        f"TOC Added  : {'YES' if rep.toc_inserted else 'NO'}",
        f"Formatted  : {'YES' if rep.formatted else 'NO'}",
    ]
    for i, s in enumerate(rep.sources, start=1):
        lines.append(f"  {i}. [{s['role']}/{s['orientation']}] {Path(s['path']).name}")
    for w in rep.warnings:
        lines.append(f"  [!] {w}")
    return "\n".join(lines)
