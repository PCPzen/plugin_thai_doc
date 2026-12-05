"""Document Formatter / Typesetter (`thaikit format`) — profile-driven Thai book & worksheet formatter."""
from __future__ import annotations

import json
import re
import shutil
from dataclasses import asdict, dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm

from .fix import _is_special_empty_paragraph
from .normalize import normalize_thai

THAI_RE = re.compile(r"[\u0E00-\u0E7F]")
LEADING_WS_RE = re.compile(r"^[ \t]+")


@dataclass
class FormatAction:
    category: str  # page | style | typography | paragraph | table | header_footer | metadata
    location: str
    description: str


@dataclass
class FormatReport:
    source_path: str
    output_path: str
    profile_name: str
    dry_run: bool
    backup_path: str | None = None
    log_path: str | None = None
    actions: list[FormatAction] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "source_path": self.source_path,
            "output_path": self.output_path,
            "profile_name": self.profile_name,
            "dry_run": self.dry_run,
            "backup_path": self.backup_path,
            "log_path": self.log_path,
            "total_actions": len(self.actions),
            "actions": [asdict(a) for a in self.actions],
        }


def _set_rfonts(rpr, font_name: str) -> None:
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for attr in ("asciiTheme", "hAnsiTheme", "csTheme", "eastAsiaTheme"):
        k = qn(f"w:{attr}")
        if k in rf.attrib:
            del rf.attrib[k]
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rf.set(qn(f"w:{attr}"), font_name)


def _set_sz(rpr, pt: float) -> None:
    val = str(int(round(pt * 2)))
    for tag in ("w:sz", "w:szCs"):
        el = rpr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rpr.append(el)
        el.set(qn("w:val"), val)


def _set_lang_th(rpr) -> None:
    el = rpr.find(qn("w:lang"))
    if el is None:
        el = OxmlElement("w:lang")
        rpr.append(el)
    el.set(qn("w:val"), "th-TH")
    el.set(qn("w:bidi"), "th-TH")


def _sync_bcs_ics(rpr) -> bool:
    changed = False
    b_el = rpr.find(qn("w:b"))
    if b_el is not None and (b_el.get(qn("w:val")) or "1") not in {"0", "false"}:
        if rpr.find(qn("w:bCs")) is None:
            rpr.append(OxmlElement("w:bCs"))
            changed = True
    i_el = rpr.find(qn("w:i"))
    if i_el is not None and (i_el.get(qn("w:val")) or "1") not in {"0", "false"}:
        if rpr.find(qn("w:iCs")) is None:
            rpr.append(OxmlElement("w:iCs"))
            changed = True
    return changed


def _add_page_number_field(paragraph, font_name: str, size_pt: float = 16.0, align: str = "right") -> None:
    p_el = paragraph._p
    ppr = p_el.get_or_add_pPr()
    jc = ppr.find(qn("w:jc"))
    if jc is None:
        jc = OxmlElement("w:jc")
        ppr.append(jc)
    jc.set(qn("w:val"), align)

    r_begin = OxmlElement("w:r")
    fc_b = OxmlElement("w:fldChar")
    fc_b.set(qn("w:fldCharType"), "begin")
    r_begin.append(fc_b)
    p_el.append(r_begin)

    r_instr = OxmlElement("w:r")
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = " PAGE "
    r_instr.append(it)
    p_el.append(r_instr)

    r_sep = OxmlElement("w:r")
    fc_s = OxmlElement("w:fldChar")
    fc_s.set(qn("w:fldCharType"), "separate")
    r_sep.append(fc_s)
    p_el.append(r_sep)

    r_val = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    _set_rfonts(rpr, font_name)
    _set_sz(rpr, size_pt)
    c = OxmlElement("w:color")
    c.set(qn("w:val"), "000000")
    rpr.append(c)
    r_val.append(rpr)
    t = OxmlElement("w:t")
    t.text = "1"
    r_val.append(t)
    p_el.append(r_val)

    r_end = OxmlElement("w:r")
    fc_e = OxmlElement("w:fldChar")
    fc_e.set(qn("w:fldCharType"), "end")
    r_end.append(fc_e)
    p_el.append(r_end)


def _set_pg_num_type(sec, fmt: str | None, start: int | None = None) -> None:
    sect_pr = sec._sectPr
    for old in sect_pr.findall(qn("w:pgNumType")):
        sect_pr.remove(old)
    if fmt and fmt != "none":
        pn = OxmlElement("w:pgNumType")
        pn.set(qn("w:fmt"), fmt)
        if start is not None:
            pn.set(qn("w:start"), str(start))
        sect_pr.append(pn)


def _enable_update_fields(doc: Document) -> bool:
    st = doc.settings.element
    uf = st.find(qn("w:updateFields"))
    if uf is not None and uf.get(qn("w:val")) == "true":
        return False
    if uf is None:
        uf = OxmlElement("w:updateFields")
        st.append(uf)
    uf.set(qn("w:val"), "true")
    return True


def _has_any_page_field(doc: Document) -> bool:
    for sec in doc.sections:
        for part in (sec.header, sec.footer):
            el = part._element
            for it in el.findall(f".//{qn('w:instrText')}"):
                if "PAGE" in (it.text or "").upper():
                    return True
            for fs in el.findall(f".//{qn('w:fldSimple')}"):
                if "PAGE" in (fs.get(qn("w:instr")) or "").upper():
                    return True
    return False


def _is_borderless_layout_table(tbl_el) -> bool:
    tbl_pr = tbl_el.find(qn("w:tblPr"))
    if tbl_pr is not None:
        b_el = tbl_pr.find(qn("w:tblBorders"))
        if b_el is not None:
            vals = [ch.get(qn("w:val"), "none") for ch in b_el]
            if not any(v not in {"none", "nil"} for v in vals):
                return True
    return False


def _nearest_allowed(val: float, allowed: set[int], fallback: float) -> float:
    if not allowed:
        return fallback
    if round(val) in allowed:
        return val
    return float(min(allowed, key=lambda x: abs(x - val)))


def format_book_docx(
    docx_path: str | Path,
    profile: dict[str, Any],
    *,
    output_path: str | Path | None = None,
    apply: bool = True,
    page_numbers: str = "auto",  # auto | header-right | footer-center | book | none
    chapter_page_break: bool = False,
    first_line_cm: float | None = None,
    standardize_tables: bool = True,
) -> FormatReport:
    """Format an existing `.docx` into a clean, publication-ready Thai document following `profile`."""
    src = Path(docx_path)
    dst = Path(output_path) if output_path else src
    report = FormatReport(
        source_path=str(src),
        output_path=str(dst),
        profile_name=str(profile.get("name", "custom")),
        dry_run=not apply,
    )
    doc = Document(str(src))

    page_cfg = profile.get("page", {})
    margins = page_cfg.get("margins_cm", {})
    w_cm = float(page_cfg.get("width_cm", 21.0))
    h_cm = float(page_cfg.get("height_cm", 29.7))
    m_top = float(margins.get("top", 2.54))
    m_bot = float(margins.get("bottom", 2.54))
    m_left = float(margins.get("left", 2.54))
    m_right = float(margins.get("right", 2.54))

    typo = profile.get("typography", {})
    main_font = str(typo.get("font_name", "TH Sarabun New"))
    roles = typo.get("roles", {})
    body_pt = float(roles.get("body_pt", 16))
    h1_pt = float(roles.get("heading1_pt", 18))
    h2_pt = float(roles.get("heading2_pt", 18))
    h3_pt = float(roles.get("heading3_pt", 16))
    title_pt = float(roles.get("title_pt", 20))
    table_pt = float(roles.get("table_pt", 15))
    caption_pt = float(roles.get("caption_pt", 15))
    allowed_sizes = {int(x) for x in typo.get("allowed_sizes_pt", [14, 15, 16, 18, 20])}
    body_align = str(typo.get("body_alignment", "left"))
    forbid_td = bool(typo.get("forbid_thai_distribute", False))
    monochrome = bool(typo.get("monochrome_only", False))
    allowed_colors = {c.upper() for c in typo.get("allowed_colors", ["000000", "AUTO", ""])}

    struct_cfg = profile.get("structure", {})
    allow_maiyamok_sp = bool(struct_cfg.get("allow_space_before_maiyamok", False))
    req_page_nums = bool(struct_cfg.get("require_page_numbers", True))

    pkg_cfg = profile.get("package", {})
    forbid_authors = {a.lower() for a in pkg_cfg.get("forbid_default_authors", ["user", "administrator", "owner", "windows 11", "admin"])}

    # 1. Page setup (respecting existing landscape sections)
    section_printable_twips: list[int] = []
    for s_idx, sec in enumerate(doc.sections, start=1):
        is_land = sec.orientation == WD_ORIENT.LANDSCAPE or (
            sec.page_width and sec.page_height and sec.page_width > sec.page_height
        )
        tgt_w = h_cm if is_land else w_cm
        tgt_h = w_cm if is_land else h_cm
        sec_print = int(round((tgt_w - m_left - m_right) * 567.0))
        section_printable_twips.append(max(4000, sec_print))
        report.actions.append(
            FormatAction(
                "page",
                f"section#{s_idx}",
                f"ตั้งหน้ากระดาษ {tgt_w}×{tgt_h} ซม. ขอบ บ/ล/ซ/ข = {m_top}/{m_bot}/{m_left}/{m_right} ซม.",
            )
        )
        if apply:
            sec.page_width = Cm(tgt_w)
            sec.page_height = Cm(tgt_h)
            sec.top_margin = Cm(m_top)
            sec.bottom_margin = Cm(m_bot)
            sec.left_margin = Cm(m_left)
            sec.right_margin = Cm(m_right)

    # 2. docDefaults & Styles normalization
    styles_el = doc.styles.element
    report.actions.append(
        FormatAction("style", "word/styles.xml", f"ตั้ง docDefaults ฟอนต์ '{main_font}' ขนาด {body_pt:g}pt ภาษา th-TH")
    )
    if apply:
        dd = styles_el.find(qn("w:docDefaults"))
        if dd is None:
            dd = OxmlElement("w:docDefaults")
            styles_el.insert(0, dd)
        rdef = dd.find(qn("w:rPrDefault"))
        if rdef is None:
            rdef = OxmlElement("w:rPrDefault")
            dd.insert(0, rdef)
        rpr_def = rdef.find(qn("w:rPr"))
        if rpr_def is None:
            rpr_def = OxmlElement("w:rPr")
            rdef.append(rpr_def)
        _set_rfonts(rpr_def, main_font)
        _set_sz(rpr_def, body_pt)
        _set_lang_th(rpr_def)
        if monochrome:
            col = rpr_def.find(qn("w:color"))
            if col is None:
                col = OxmlElement("w:color")
                rpr_def.append(col)
            col.set(qn("w:val"), "000000")

        role_style_map = {
            "normal": (body_pt, False),
            "title": (title_pt, True),
            "heading 1": (h1_pt, True),
            "heading 2": (h2_pt, True),
            "heading 3": (h3_pt, True),
            "heading 4": (h3_pt, True),
            "caption": (caption_pt, False),
            "tabletext": (table_pt, False),
            "header": (body_pt, False),
            "footer": (body_pt, False),
        }
        for st in styles_el.findall(qn("w:style")):
            if st.get(qn("w:type")) not in {"paragraph", "character"}:
                continue
            name_el = st.find(qn("w:name"))
            sname = (name_el.get(qn("w:val")) if name_el is not None else st.get(qn("w:styleId")) or "").lower()
            if "code" in sname:
                continue
            rpr = st.find(qn("w:rPr"))
            if rpr is None and sname in role_style_map:
                rpr = OxmlElement("w:rPr")
                st.append(rpr)
            if rpr is not None:
                if rpr.find(qn("w:rFonts")) is not None or sname in role_style_map:
                    _set_rfonts(rpr, main_font)
                if sname in role_style_map:
                    pt_sz, force_bold = role_style_map[sname]
                    _set_sz(rpr, pt_sz)
                    if force_bold:
                        if rpr.find(qn("w:b")) is None:
                            rpr.append(OxmlElement("w:b"))
                        if rpr.find(qn("w:bCs")) is None:
                            rpr.append(OxmlElement("w:bCs"))
                _sync_bcs_ics(rpr)
                if monochrome:
                    col = rpr.find(qn("w:color"))
                    if col is not None and (col.get(qn("w:val")) or "").upper() not in allowed_colors:
                        col.set(qn("w:val"), "000000")

            if sname.startswith("heading"):
                ppr = st.find(qn("w:pPr"))
                if ppr is None:
                    ppr = OxmlElement("w:pPr")
                    st.append(ppr)
                if ppr.find(qn("w:keepNext")) is None:
                    ppr.append(OxmlElement("w:keepNext"))
                if ppr.find(qn("w:keepLines")) is None:
                    ppr.append(OxmlElement("w:keepLines"))
                if chapter_page_break and sname == "heading 1":
                    if ppr.find(qn("w:pageBreakBefore")) is None:
                        ppr.append(OxmlElement("w:pageBreakBefore"))

    # Helper for run normalization
    def _format_runs_in_paragraph(p_el, loc: str, *, is_code: bool, default_pt: float) -> int:
        fixed_cnt = 0
        for r_el in p_el.findall(qn("w:r")):
            t_els = r_el.findall(qn("w:t"))
            full_txt = "".join(t.text or "" for t in t_els)
            if not full_txt:
                continue
            has_thai = bool(THAI_RE.search(full_txt))

            # Thai normalization
            for t_el in t_els:
                if not t_el.text:
                    continue
                norm = normalize_thai(t_el.text, fix_maiyamok_space=not allow_maiyamok_sp, fix_double_space=True)
                if norm.changed:
                    fixed_cnt += 1
                    if apply:
                        t_el.text = norm.normalized

            if is_code:
                continue

            rpr = r_el.find(qn("w:rPr"))
            if rpr is None:
                if has_thai:
                    fixed_cnt += 1
                    if apply:
                        rpr = OxmlElement("w:rPr")
                        r_el.insert(0, rpr)
                        _set_lang_th(rpr)
                continue

            # Replace non-profile fonts & strip theme fonts
            rf = rpr.find(qn("w:rFonts"))
            if rf is not None:
                cur_fonts = {
                    rf.get(qn(f"w:{a}"))
                    for a in ("ascii", "hAnsi", "cs", "eastAsia")
                    if rf.get(qn(f"w:{a}"))
                }
                has_theme = any(qn(f"w:{a}Theme") in rf.attrib for a in ("ascii", "hAnsi", "cs", "eastAsia"))
                if has_theme or any(f != main_font for f in cur_fonts):
                    fixed_cnt += 1
                    if apply:
                        _set_rfonts(rpr, main_font)

            # Sync bCs/iCs
            if has_thai:
                b_el = rpr.find(qn("w:b"))
                i_el = rpr.find(qn("w:i"))
                need_bcs = b_el is not None and (b_el.get(qn("w:val")) or "1") not in {"0", "false"} and rpr.find(qn("w:bCs")) is None
                need_ics = i_el is not None and (i_el.get(qn("w:val")) or "1") not in {"0", "false"} and rpr.find(qn("w:iCs")) is None
                if need_bcs or need_ics:
                    fixed_cnt += 1
                    if apply:
                        _sync_bcs_ics(rpr)

            # Sync sz / szCs & snap out-of-range sizes
            sz_el = rpr.find(qn("w:sz"))
            szcs_el = rpr.find(qn("w:szCs"))
            raw_v = (sz_el.get(qn("w:val")) if sz_el is not None else None) or (szcs_el.get(qn("w:val")) if szcs_el is not None else None)
            if raw_v:
                try:
                    cur_pt = int(raw_v) / 2.0
                    tgt_pt = _nearest_allowed(cur_pt, allowed_sizes, default_pt)
                    tgt_val = str(int(round(tgt_pt * 2)))
                    if (sz_el is None or sz_el.get(qn("w:val")) != tgt_val) or (szcs_el is None or szcs_el.get(qn("w:val")) != tgt_val):
                        fixed_cnt += 1
                        if apply:
                            _set_sz(rpr, tgt_pt)
                except ValueError:
                    pass

            # Language th-TH on Thai runs
            if has_thai:
                lg = rpr.find(qn("w:lang"))
                lv = (lg.get(qn("w:val")) or "") if lg is not None else ""
                lb = (lg.get(qn("w:bidi")) or "") if lg is not None else ""
                if "th" not in lv.lower() and "th" not in lb.lower():
                    fixed_cnt += 1
                    if apply:
                        _set_lang_th(rpr)

            # Monochrome color enforcement
            if monochrome:
                col = rpr.find(qn("w:color"))
                if col is not None and (col.get(qn("w:val")) or "").upper() not in allowed_colors:
                    fixed_cnt += 1
                    if apply:
                        col.set(qn("w:val"), "000000")
                hl = rpr.find(qn("w:highlight"))
                if hl is not None and hl.get(qn("w:val")) not in {None, "none"}:
                    fixed_cnt += 1
                    if apply:
                        rpr.remove(hl)
        return fixed_cnt

    # 3. Body paragraphs
    empty_removed = 0
    runs_adjusted = 0
    align_adjusted = 0
    heading_adjusted = 0
    empty_to_remove = []

    for idx, p in enumerate(doc.paragraphs, start=1):
        p_el = p._p
        raw_txt = p.text
        stripped = raw_txt.strip()
        if not stripped:
            if not _is_special_empty_paragraph(p_el):
                empty_removed += 1
                empty_to_remove.append(p_el)
            continue

        sname = (p.style.name if p.style else "") or ""
        sname_low = sname.lower()
        is_code = "code" in sname_low
        is_heading = "heading" in sname_low or "title" in sname_low
        ppr = p_el.find(qn("w:pPr"))

        # Strip leading raw spaces/tabs on normal non-code paragraphs
        if not is_code and LEADING_WS_RE.match(raw_txt):
            first_t = p_el.find(f".//{qn('w:t')}")
            if first_t is not None and first_t.text:
                new_t = LEADING_WS_RE.sub("", first_t.text)
                if new_t != first_t.text:
                    runs_adjusted += 1
                    if apply:
                        first_t.text = new_t

        # Alignment
        jc = ppr.find(qn("w:jc")) if ppr is not None else None
        cur_jc = jc.get(qn("w:val")) if jc is not None else None
        if forbid_td and cur_jc == "thaiDistribute":
            align_adjusted += 1
            if apply and jc is not None:
                jc.set(qn("w:val"), "left")
        elif not is_heading and not is_code and cur_jc is None and body_align in {"left", "thaiDistribute", "both"}:
            align_adjusted += 1
            if apply:
                if ppr is None:
                    ppr = OxmlElement("w:pPr")
                    p_el.insert(0, ppr)
                jc_new = OxmlElement("w:jc")
                jc_new.set(qn("w:val"), body_align)
                ppr.append(jc_new)

        # Optional first-line indent for prose body paragraphs
        if first_line_cm is not None and not is_heading and not is_code and len(stripped) > 80:
            has_num = ppr is not None and ppr.find(qn("w:numPr")) is not None
            if not has_num and cur_jc not in {"center", "right"}:
                if apply:
                    p.paragraph_format.first_line_indent = Cm(first_line_cm)

        # Heading keepNext / keepLines
        if "heading" in sname_low:
            need_kn = ppr is None or ppr.find(qn("w:keepNext")) is None
            if need_kn:
                heading_adjusted += 1
                if apply:
                    if ppr is None:
                        ppr = OxmlElement("w:pPr")
                        p_el.insert(0, ppr)
                    ppr.append(OxmlElement("w:keepNext"))

        runs_adjusted += _format_runs_in_paragraph(
            p_el, f"para#{idx}", is_code=is_code, default_pt=h1_pt if is_heading else body_pt
        )

    if empty_removed:
        report.actions.append(FormatAction("paragraph", "body", f"ลบย่อหน้าว่างส่วนเกินอย่างปลอดภัย {empty_removed} จุด"))
        if apply:
            for p_el in empty_to_remove:
                parent = p_el.getparent()
                if parent is not None:
                    parent.remove(p_el)
    if align_adjusted:
        report.actions.append(FormatAction("paragraph", "body", f"ปรับการจัดแนวข้อความตามโปรไฟล์ ({body_align}) {align_adjusted} ย่อหน้า"))
    if heading_adjusted:
        report.actions.append(FormatAction("paragraph", "headings", f"เติม w:keepNext ป้องกันหัวข้อตกท้ายหน้า {heading_adjusted} จุด"))
    if runs_adjusted:
        report.actions.append(FormatAction("typography", "runs", f"ปรับมาตรฐานฟอนต์/ขนาด/ภาษา/ข้อความไทย {runs_adjusted} รายการ"))

    # 4. Tables standardization
    if standardize_tables:
        tbl_count = 0
        cur_sec = 0
        for ch in doc.element.body:
            if ch.tag == qn("w:p"):
                ppr_c = ch.find(qn("w:pPr"))
                if ppr_c is not None and ppr_c.find(qn("w:sectPr")) is not None:
                    cur_sec = min(cur_sec + 1, max(0, len(section_printable_twips) - 1))
                continue
            if ch.tag != qn("w:tbl"):
                continue
            if _is_borderless_layout_table(ch):
                continue
            tbl_count += 1
            printable = section_printable_twips[cur_sec] if section_printable_twips else 9026

            if apply:
                tbl_pr = ch.find(qn("w:tblPr"))
                if tbl_pr is None:
                    tbl_pr = OxmlElement("w:tblPr")
                    ch.insert(0, tbl_pr)

                # Fixed layout
                lay = tbl_pr.find(qn("w:tblLayout"))
                if lay is None:
                    lay = OxmlElement("w:tblLayout")
                    tbl_pr.append(lay)
                lay.set(qn("w:type"), "fixed")

                # Grid columns scaled to fit printable width
                tgrid = ch.find(qn("w:tblGrid"))
                grid_cols = tgrid.findall(qn("w:gridCol")) if tgrid is not None else []
                if grid_cols:
                    raw_ws = []
                    for gc in grid_cols:
                        try:
                            raw_ws.append(max(400, int(gc.get(qn("w:w")) or 0)))
                        except ValueError:
                            raw_ws.append(int(printable / len(grid_cols)))
                    total_w = sum(raw_ws)
                    if total_w > printable or total_w == 0:
                        scale = printable / max(1, total_w)
                        scaled = [max(400, int(w * scale)) for w in raw_ws]
                        diff = printable - sum(scaled)
                        scaled[-1] = max(400, scaled[-1] + diff)
                        raw_ws = scaled
                        for gc, nw in zip(grid_cols, raw_ws):
                            gc.set(qn("w:w"), str(nw))
                    tbl_w = tbl_pr.find(qn("w:tblW"))
                    if tbl_w is None:
                        tbl_w = OxmlElement("w:tblW")
                        tbl_pr.insert(0, tbl_w)
                    tbl_w.set(qn("w:w"), str(sum(raw_ws)))
                    tbl_w.set(qn("w:type"), "dxa")

                # Consistent clean borders & cell margins (prevents TBL-09 style drift)
                old_b = tbl_pr.find(qn("w:tblBorders"))
                if old_b is not None:
                    tbl_pr.remove(old_b)
                tbl_pr.append(
                    parse_xml(
                        f'<w:tblBorders {nsdecls("w")}>'
                        '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                        '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                        '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                        "</w:tblBorders>"
                    )
                )
                old_m = tbl_pr.find(qn("w:tblCellMar"))
                if old_m is not None:
                    tbl_pr.remove(old_m)
                tbl_pr.append(
                    parse_xml(
                        f'<w:tblCellMar {nsdecls("w")}>'
                        '<w:top w:w="60" w:type="dxa"/><w:left w:w="100" w:type="dxa"/>'
                        '<w:bottom w:w="60" w:type="dxa"/><w:right w:w="100" w:type="dxa"/>'
                        "</w:tblCellMar>"
                    )
                )

                rows = ch.findall(qn("w:tr"))
                for r_idx, tr_el in enumerate(rows):
                    tr_pr = tr_el.find(qn("w:trPr"))
                    if tr_pr is None:
                        tr_pr = OxmlElement("w:trPr")
                        tr_el.insert(0, tr_pr)
                    if r_idx == 0 and len(rows) >= 2 and tr_pr.find(qn("w:tblHeader")) is None:
                        tr_pr.append(OxmlElement("w:tblHeader"))
                    if tr_pr.find(qn("w:cantSplit")) is None:
                        tr_pr.append(OxmlElement("w:cantSplit"))
                    for tc_el in tr_el.findall(qn("w:tc")):
                        for tp in tc_el.findall(qn("w:p")):
                            _format_runs_in_paragraph(tp, f"table#{tbl_count}", is_code=False, default_pt=table_pt)
        if tbl_count:
            report.actions.append(
                FormatAction("table", "tables", f"จัดมาตรฐานตารางข้อมูล {tbl_count} ตาราง (fixed layout, tblHeader, cantSplit, เส้นขอบ/ระยะขอบสม่ำเสมอ)")
            )

    # 5. Headers, Footers, Page Numbers & updateFields
    if apply and _enable_update_fields(doc):
        report.actions.append(FormatAction("header_footer", "word/settings.xml", "เปิด w:updateFields='true' เพื่ออัปเดตฟิลด์อัตโนมัติใน Word"))

    if page_numbers != "none" and doc.sections:
        if page_numbers == "book" and len(doc.sections) >= 2:
            report.actions.append(FormatAction("header_footer", "sections", "จัดเลขหน้าแบบรูปเล่ม (ปกไม่แสดง / ส่วนหน้า ก ข ค / เนื้อหาเริ่ม 1)"))
            if apply:
                n_sec = len(doc.sections)
                for idx, sec in enumerate(doc.sections):
                    sec.header.is_linked_to_previous = False
                    sec.footer.is_linked_to_previous = False
                    if n_sec >= 3 and idx == 0:
                        _set_pg_num_type(sec, "none")
                    elif n_sec >= 3 and idx == 1:
                        _set_pg_num_type(sec, "thaiLetters", 1)
                        _add_page_number_field(sec.header.paragraphs[0], main_font, body_pt, "right")
                    else:
                        _set_pg_num_type(sec, "decimal", 1 if (idx == (2 if n_sec >= 3 else 1)) else None)
                        _add_page_number_field(sec.header.paragraphs[0], main_font, body_pt, "right")
        elif page_numbers in {"header-right", "footer-center"} or (page_numbers == "auto" and req_page_nums and not _has_any_page_field(doc)):
            pos = "footer-center" if page_numbers == "footer-center" else "header-right"
            report.actions.append(FormatAction("header_footer", "page_numbers", f"เติมฟิลด์เลขหน้าอัตโนมัติ ({pos})"))
            if apply:
                for sec in doc.sections:
                    target_part = sec.footer if pos == "footer-center" else sec.header
                    align = "center" if pos == "footer-center" else "right"
                    target_part.is_linked_to_previous = False
                    _add_page_number_field(target_part.paragraphs[0], main_font, body_pt, align)

    # 6. Metadata hygiene
    cp = doc.core_properties
    if (cp.author or "").strip().lower() in forbid_authors:
        report.actions.append(FormatAction("metadata", "docProps/core.xml", f"ล้างค่า creator เริ่มต้นของเครื่อง ('{cp.author}')"))
        if apply:
            cp.author = ""
    if (cp.last_modified_by or "").strip().lower() in forbid_authors:
        report.actions.append(FormatAction("metadata", "docProps/core.xml", f"ล้างค่า lastModifiedBy เริ่มต้นของเครื่อง ('{cp.last_modified_by}')"))
        if apply:
            cp.last_modified_by = ""

    # 7. Save with backup & log
    if apply:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        if dst.resolve() == src.resolve():
            bak = src.with_name(f"{src.stem}.{ts}.bak{src.suffix}")
            shutil.copy2(src, bak)
            report.backup_path = str(bak)
        dst.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(dst))
        log_path = dst.with_name(f"{dst.stem}.{ts}.formatlog.json")
        log_path.write_text(json.dumps(report.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8")
        report.log_path = str(log_path)

    return report


def format_book_report(rep: FormatReport) -> str:
    mode = "DRY-RUN (ยังไม่เขียนไฟล์)" if rep.dry_run else "APPLIED (จัดรูปเล่มแล้ว)"
    lines = [
        f"=== THAIKIT FORMAT BOOK [{mode}] ===",
        f"Source  : {rep.source_path}",
        f"Output  : {rep.output_path}",
        f"Profile : {rep.profile_name}",
        f"Actions : {len(rep.actions)}",
    ]
    if rep.backup_path:
        lines.append(f"Backup  : {rep.backup_path}")
    if rep.log_path:
        lines.append(f"Log     : {rep.log_path}")
    for a in rep.actions:
        lines.append(f"  - [{a.category}] {a.location}: {a.description}")
    return "\n".join(lines)
