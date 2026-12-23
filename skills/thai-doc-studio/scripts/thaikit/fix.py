"""Safe Auto-Fixer (`thaikit fix`) — dry-run default, strict allow-list, automatic backup & log."""
from __future__ import annotations

import json
import re
import shutil
from dataclasses import asdict, dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from .normalize import normalize_thai
from .xml_guard import validate_docx_xml

ALLOW_LIST = {
    "FNT-03",  # sync bCs/iCs with b/i on Thai runs
    "FNT-04",  # sync szCs with sz (incl. SDT/TOC runs & TOC styles)
    "FNT-06",  # add w:lang th-TH
    "FNT-11",  # replace thaiDistribute with left (when profile forbids it)
    "PAR-01",  # remove empty spacer paragraphs
    "PAR-05",  # add keepNext to headings
    "PAR-07",  # normalize decomposed Sara Am, ZWSP/BOM, double space, space before ๆ/ฯ
    "PAR-13",  # natural Thai clause spacing & NBSP after list numbers for Word en-us (opt-in --thai-wrap)
    "TBL-02",  # proportionally scale oversized tables to fit printable width (opt-in --fit-tables)
    "TBL-03",  # add tblHeader to data table first row
    "TBL-04",  # add cantSplit to table rows
    "TBL-09",  # unify border & cell margin style across bordered data tables (opt-in --unify-table-style)
    "PKG-01",  # clear default machine metadata creator/lastModifiedBy
    "CLR-01",  # convert colored text, styles/TOC, table shadings & borders to pure B&W (opt-in --bw)
    "DUP-01",  # merge split tables separated by identical headings & remove adjacent dup headings (opt-in --merge-split-tables)
    "LAY-01",  # add keepNext to table Row 0 & caption/step headings to prevent orphaned headers/headings (opt-in --prevent-orphans)
    "LAY-02",  # format appendix divider pages (centered TH Sarabun New 20pt bold black, opt-in --appendix-dividers)
    "TOC-01",  # wire LOT/LOF TableCaption/FigureCaption & restore missing _Toc bookmarks (opt-in --wire-lot-lof / --repair-toc)
}

DEFAULT_FIX_RULES = ALLOW_LIST - {"CLR-01", "DUP-01", "TBL-02", "TBL-09", "LAY-01", "LAY-02", "TOC-01", "PAR-13"}

THAI_RE = re.compile(r"[\u0E00-\u0E7F]")


@dataclass
class FixAction:
    rule_id: str
    location: str
    description: str
    before: str = ""
    after: str = ""


@dataclass
class FixReport:
    target_path: str
    dry_run: bool
    saved_path: str | None = None
    backup_path: str | None = None
    log_path: str | None = None
    actions: list[FixAction] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "target_path": self.target_path,
            "saved_path": self.saved_path or self.target_path,
            "dry_run": self.dry_run,
            "backup_path": self.backup_path,
            "log_path": self.log_path,
            "total_actions": len(self.actions),
            "actions": [asdict(a) for a in self.actions],
        }


M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def _is_special_empty_paragraph(p_el) -> bool:
    """Return True if an empty-text paragraph contains structural/visual XML that must NEVER be deleted."""
    ppr = p_el.find(qn("w:pPr"))
    if ppr is not None and ppr.find(qn("w:sectPr")) is not None:
        return True
    for tag in (
        qn("w:drawing"),
        qn("w:pict"),
        qn("w:object"),
        qn("w:fldSimple"),
        qn("w:instrText"),
        qn("w:br"),
        qn("w:bookmarkStart"),
        f"{{{M_NS}}}oMath",
        f"{{{M_NS}}}oMathPara",
    ):
        if p_el.find(f".//{tag}") is not None:
            return True
    return False


def _is_grayscale_hex(val: str | None) -> bool:
    if not val:
        return True
    v = val.strip().upper().lstrip("#")
    if v in ("", "AUTO", "NONE", "TRANSPARENT"):
        return True
    if len(v) == 6 and all(c in "0123456789ABCDEF" for c in v):
        return v[0:2] == v[2:4] == v[4:6]
    return False


def _p_plain_text(p_el) -> str:
    return "".join(t.text or "" for t in p_el.iter(qn("w:t"))).strip()


def _resolve_unlocked_out_path(src: Path) -> Path:
    """Return a non-colliding `<stem>_vNext.docx` path when `src` is locked by Microsoft Word."""
    cand = src.with_name(f"{src.stem}_vNext{src.suffix}")
    idx = 2
    while cand.exists():
        cand = src.with_name(f"{src.stem}_vNext{idx}{src.suffix}")
        idx += 1
    return cand


def run_safe_fix(
    docx_path: str | Path,
    profile: dict[str, Any],
    *,
    apply: bool = False,
    only_rules: set[str] | None = None,
    bw: bool = False,
    merge_split_tables: bool = False,
    fit_tables: bool = False,
    prevent_orphans: bool = False,
    wire_lot_lof: bool = False,
    repair_toc: bool = False,
    unify_table_style: bool = False,
    thai_wrap: bool = False,
    appendix_dividers: bool = False,
) -> FixReport:
    """Plan or apply allow-listed safe XML/text fixes without ever modifying prose meaning or numbers."""
    src = Path(docx_path)
    if only_rules:
        enabled = ALLOW_LIST & {r.upper() for r in only_rules}
    else:
        enabled = set(DEFAULT_FIX_RULES)
    if bw:
        enabled.add("CLR-01")
    if merge_split_tables:
        enabled.add("DUP-01")
    if fit_tables:
        enabled.add("TBL-02")
    if prevent_orphans:
        enabled.add("LAY-01")
    if wire_lot_lof or repair_toc:
        enabled.add("TOC-01")
    if unify_table_style:
        enabled.add("TBL-09")
    if thai_wrap:
        enabled.add("PAR-13")
    if appendix_dividers:
        enabled.add("LAY-02")
    report = FixReport(target_path=str(src), dry_run=not apply)
    doc = Document(str(src))

    typo = profile.get("typography", {})
    struct = profile.get("structure", {})
    pkg = profile.get("package", {})
    forbid_td = bool(typo.get("forbid_thai_distribute", False))
    allow_maiyamok_sp = bool(struct.get("allow_space_before_maiyamok", False))
    forbid_authors = {a.lower() for a in pkg.get("forbid_default_authors", ["user", "administrator", "owner", "windows 11", "admin"])}

    def _fix_paragraph_runs(p_el, loc_prefix: str):
        for r_idx, r_el in enumerate(p_el.findall(qn("w:r")), start=1):
            t_els = r_el.findall(qn("w:t"))
            full_txt = "".join(t.text or "" for t in t_els)
            if not full_txt:
                continue
            has_thai = bool(THAI_RE.search(full_txt))
            rpr = r_el.find(qn("w:rPr"))

            # PAR-07: Safe Thai normalization inside each <w:t>
            if "PAR-07" in enabled:
                for t_el in t_els:
                    if not t_el.text:
                        continue
                    norm = normalize_thai(t_el.text, fix_maiyamok_space=not allow_maiyamok_sp, fix_double_space=True)
                    if norm.changed:
                        kinds = ",".join(tr.kind for tr in norm.transforms)
                        report.actions.append(
                            FixAction("PAR-07", f"{loc_prefix}.r{r_idx}", f"ซ่อมข้อความไทย ({kinds})", t_el.text[:60], norm.normalized[:60])
                        )
                        if apply:
                            t_el.text = norm.normalized

            if rpr is not None:
                # FNT-03: Sync bCs / iCs for Thai runs
                if "FNT-03" in enabled and has_thai:
                    b_el = rpr.find(qn("w:b"))
                    bcs_el = rpr.find(qn("w:bCs"))
                    if b_el is not None and (b_el.get(qn("w:val")) or "1") not in {"0", "false"} and bcs_el is None:
                        report.actions.append(FixAction("FNT-03", f"{loc_prefix}.r{r_idx}", "เพิ่ม w:bCs คู่กับ w:b สำหรับข้อความไทย"))
                        if apply:
                            rpr.append(OxmlElement("w:bCs"))
                    i_el = rpr.find(qn("w:i"))
                    ics_el = rpr.find(qn("w:iCs"))
                    if i_el is not None and (i_el.get(qn("w:val")) or "1") not in {"0", "false"} and ics_el is None:
                        report.actions.append(FixAction("FNT-03", f"{loc_prefix}.r{r_idx}", "เพิ่ม w:iCs คู่กับ w:i สำหรับข้อความไทย"))
                        if apply:
                            rpr.append(OxmlElement("w:iCs"))

                # FNT-04: Sync szCs with sz
                if "FNT-04" in enabled:
                    sz_el = rpr.find(qn("w:sz"))
                    szcs_el = rpr.find(qn("w:szCs"))
                    if sz_el is not None and sz_el.get(qn("w:val")):
                        v = sz_el.get(qn("w:val"))
                        if szcs_el is None or szcs_el.get(qn("w:val")) != v:
                            report.actions.append(FixAction("FNT-04", f"{loc_prefix}.r{r_idx}", f"ซิงก์ w:szCs={v} ให้ตรงกับ w:sz"))
                            if apply:
                                if szcs_el is None:
                                    szcs_el = OxmlElement("w:szCs")
                                    rpr.append(szcs_el)
                                szcs_el.set(qn("w:val"), v)

            # FNT-06: Ensure w:lang="th-TH" on Thai runs
            if "FNT-06" in enabled and has_thai:
                lang_el = rpr.find(qn("w:lang")) if rpr is not None else None
                cur_val = lang_el.get(qn("w:val"), "") if lang_el is not None else ""
                cur_bidi = lang_el.get(qn("w:bidi"), "") if lang_el is not None else ""
                if "th" not in cur_val.lower() and "th" not in cur_bidi.lower():
                    report.actions.append(FixAction("FNT-06", f"{loc_prefix}.r{r_idx}", "ตั้งค่า w:lang='th-TH'"))
                    if apply:
                        if rpr is None:
                            rpr = OxmlElement("w:rPr")
                            r_el.insert(0, rpr)
                        if lang_el is None:
                            lang_el = OxmlElement("w:lang")
                            rpr.append(lang_el)
                        lang_el.set(qn("w:val"), "th-TH")
                        lang_el.set(qn("w:bidi"), "th-TH")

    # 0. Styles-level FNT-03 fix (e.g., Heading styles with w:b / w:i missing w:bCs / w:iCs)
    if "FNT-03" in enabled:
        styles_el = doc.styles.element
        for st in styles_el.findall(qn("w:style")):
            sid = st.get(qn("w:styleId")) or "unknown"
            rpr = st.find(qn("w:rPr"))
            if rpr is None:
                continue
            b_el = rpr.find(qn("w:b"))
            bcs_el = rpr.find(qn("w:bCs"))
            if b_el is not None and (b_el.get(qn("w:val")) or "1") not in {"0", "false"} and bcs_el is None:
                report.actions.append(FixAction("FNT-03", f"style:{sid}", f"เพิ่ม w:bCs คู่กับ w:b ในสไตล์ '{sid}'"))
                if apply:
                    rpr.append(OxmlElement("w:bCs"))
            i_el = rpr.find(qn("w:i"))
            ics_el = rpr.find(qn("w:iCs"))
            if i_el is not None and (i_el.get(qn("w:val")) or "1") not in {"0", "false"} and ics_el is None:
                report.actions.append(FixAction("FNT-03", f"style:{sid}", f"เพิ่ม w:iCs คู่กับ w:i ในสไตล์ '{sid}'"))
                if apply:
                    rpr.append(OxmlElement("w:iCs"))

    # 1. Body paragraphs
    empty_to_remove = []
    for idx, p in enumerate(doc.paragraphs, start=1):
        loc = f"para#{idx}"
        p_el = p._p
        ppr = p_el.find(qn("w:pPr"))
        txt = p.text.strip()
        if not txt:
            if "PAR-01" in enabled and not _is_special_empty_paragraph(p_el):
                report.actions.append(FixAction("PAR-01", loc, "ลบย่อหน้าว่างส่วนเกิน"))
                empty_to_remove.append(p_el)
            continue

        # FNT-11: Replace thaiDistribute with left if profile forbids it
        if "FNT-11" in enabled and forbid_td and ppr is not None:
            jc = ppr.find(qn("w:jc"))
            if jc is not None and jc.get(qn("w:val")) == "thaiDistribute":
                report.actions.append(FixAction("FNT-11", loc, "เปลี่ยนจัดแนว thaiDistribute -> left ป้องกันอักษรไทยแตก", "thaiDistribute", "left"))
                if apply:
                    jc.set(qn("w:val"), "left")

        # PAR-05: Ensure keepNext on heading styles
        sname = (p.style.name if p.style else "") or ""
        if "PAR-05" in enabled and "heading" in sname.lower():
            kn = ppr.find(qn("w:keepNext")) if ppr is not None else None
            if kn is None:
                report.actions.append(FixAction("PAR-05", loc, f"เพิ่ม w:keepNext ให้หัวข้อ '{txt[:25]}'"))
                if apply:
                    if ppr is None:
                        ppr = OxmlElement("w:pPr")
                        p_el.insert(0, ppr)
                    ppr.append(OxmlElement("w:keepNext"))

        _fix_paragraph_runs(p_el, loc)

    if apply:
        for p_el in empty_to_remove:
            parent = p_el.getparent()
            if parent is not None:
                parent.remove(p_el)

    # 2. Tables (all tables incl. nested via XML traversal)
    for t_idx, tbl_el in enumerate(doc.element.body.findall(f".//{qn('w:tbl')}"), start=1):
        tloc = f"table#{t_idx}"
        rows = tbl_el.findall(qn("w:tr"))
        tbl_pr = tbl_el.find(qn("w:tblPr"))
        # Skip borderless layout tables
        has_borders = True
        if tbl_pr is not None:
            b_el = tbl_pr.find(qn("w:tblBorders"))
            if b_el is not None:
                has_borders = any(ch.get(qn("w:val"), "none") not in {"none", "nil"} for ch in b_el)

        for r_idx, tr_el in enumerate(rows):
            tr_pr = tr_el.find(qn("w:trPr"))
            if "TBL-03" in enabled and has_borders and r_idx == 0 and len(rows) >= 2:
                if tr_pr is None or tr_pr.find(qn("w:tblHeader")) is None:
                    report.actions.append(FixAction("TBL-03", f"{tloc}.row1", "เพิ่ม w:tblHeader ให้แถวหัวตารางซ้ำทุกหน้า"))
                    if apply:
                        if tr_pr is None:
                            tr_pr = OxmlElement("w:trPr")
                            tr_el.insert(0, tr_pr)
                        tr_pr.append(OxmlElement("w:tblHeader"))
            if "TBL-04" in enabled and has_borders:
                if tr_pr is None or tr_pr.find(qn("w:cantSplit")) is None:
                    report.actions.append(FixAction("TBL-04", f"{tloc}.row{r_idx+1}", "เพิ่ม w:cantSplit ป้องกันแถวตารางฉีกข้ามหน้า"))
                    if apply:
                        if tr_pr is None:
                            tr_pr = OxmlElement("w:trPr")
                            tr_el.insert(0, tr_pr)
                        tr_pr.append(OxmlElement("w:cantSplit"))

            for c_idx, tc_el in enumerate(tr_el.findall(qn("w:tc")), start=1):
                for p_i, p_el in enumerate(tc_el.findall(qn("w:p")), start=1):
                    _fix_paragraph_runs(p_el, f"{tloc}[r{r_idx+1},c{c_idx}].p{p_i}")

    # 3. PKG-01: Sanitize default machine author metadata
    if "PKG-01" in enabled:
        cp = doc.core_properties
        if (cp.author or "").strip().lower() in forbid_authors:
            report.actions.append(FixAction("PKG-01", "docProps/core.xml", "ล้างค่า creator เริ่มต้นของเครื่อง", cp.author, ""))
            if apply:
                cp.author = ""
        if (cp.last_modified_by or "").strip().lower() in forbid_authors:
            report.actions.append(FixAction("PKG-01", "docProps/core.xml", "ล้างค่า lastModifiedBy เริ่มต้นของเครื่อง", cp.last_modified_by, ""))
            if apply:
                cp.last_modified_by = ""

    # 3b. FNT-04 inside <w:sdt> (TOC / Structured Document Tags)
    if "FNT-04" in enabled:
        for sdt_idx, sdt_el in enumerate(doc.element.body.findall(f".//{qn('w:sdt')}"), start=1):
            for r_idx, r_el in enumerate(sdt_el.findall(f".//{qn('w:r')}"), start=1):
                rpr = r_el.find(qn("w:rPr"))
                if rpr is None:
                    continue
                sz_el = rpr.find(qn("w:sz"))
                szcs_el = rpr.find(qn("w:szCs"))
                if sz_el is not None and sz_el.get(qn("w:val")):
                    v = sz_el.get(qn("w:val"))
                    if szcs_el is None or szcs_el.get(qn("w:val")) != v:
                        report.actions.append(FixAction("FNT-04", f"sdt#{sdt_idx}.r{r_idx}", f"ซิงก์ w:szCs={v} ในสารบัญ/SDT"))
                        if apply:
                            if szcs_el is None:
                                szcs_el = OxmlElement("w:szCs")
                                rpr.append(szcs_el)
                            szcs_el.set(qn("w:val"), v)

    # 4. DUP-01 (--merge-split-tables): Merge split tables separated by identical repeated headings (no '(ต่อ)')
    if "DUP-01" in enabled:
        body_el = doc.element.body
        children = list(body_el)
        i = 0
        while i + 3 < len(children):
            e0, e1, e2, e3 = children[i], children[i + 1], children[i + 2], children[i + 3]
            if e0.tag == qn("w:p") and e1.tag == qn("w:tbl") and e2.tag == qn("w:p") and e3.tag == qn("w:tbl"):
                t0 = re.sub(r"\s+", " ", _p_plain_text(e0)).strip()
                t2 = re.sub(r"\s+", " ", _p_plain_text(e2)).strip()
                if t0 and t0 == t2 and "(ต่อ)" not in t2 and len(t0) >= 8:
                    report.actions.append(
                        FixAction("DUP-01", f"body[{i+2}]", f"รวมตารางที่แตกข้ามหน้าและลบหัวข้อซ้ำ '{t2[:45]}'")
                    )
                    if apply:
                        e1_rows = e1.findall(qn("w:tr"))
                        e3_rows = e3.findall(qn("w:tr"))
                        e1_hdr = _p_plain_text(e1_rows[0]) if e1_rows else ""
                        for tr in e3_rows:
                            if e1_hdr and _p_plain_text(tr) == e1_hdr:
                                continue
                            e1.append(tr)
                        body_el.remove(e2)
                        body_el.remove(e3)
                        children = list(body_el)
                        continue
            i += 1

    # 5. TBL-02 (--fit-tables): Scale oversized table widths to fit strictly inside printable width
    if "TBL-02" in enabled:
        sec0 = doc.sections[0]
        printable_twips = int(round((sec0.page_width.cm - sec0.left_margin.cm - sec0.right_margin.cm) * 567.0)) - 60
        for t_idx, tbl_el in enumerate(doc.element.body.findall(f".//{qn('w:tbl')}"), start=1):
            grid = tbl_el.find(qn("w:tblGrid"))
            if grid is None:
                continue
            gcols = grid.findall(qn("w:gridCol"))
            widths = [int(gc.get(qn("w:w")) or 0) for gc in gcols]
            total_w = sum(widths)
            if total_w > printable_twips and total_w > 0 and printable_twips > 1000:
                scale = printable_twips / total_w
                new_widths = [max(300, int(w * scale)) for w in widths]
                diff = printable_twips - sum(new_widths)
                new_widths[-1] = max(300, new_widths[-1] + diff)
                report.actions.append(
                    FixAction("TBL-02", f"table#{t_idx}", f"ย่อความกว้างตารางจาก {total_w/567:.2f} ซม. เป็น {sum(new_widths)/567:.2f} ซม.")
                )
                if apply:
                    for gc, nw in zip(gcols, new_widths):
                        gc.set(qn("w:w"), str(nw))
                    tbl_pr = tbl_el.find(qn("w:tblPr"))
                    if tbl_pr is not None:
                        tw = tbl_pr.find(qn("w:tblW"))
                        if tw is not None and (tw.get(qn("w:type")) or "dxa") == "dxa":
                            tw.set(qn("w:w"), str(sum(new_widths)))
                    for tr in tbl_el.findall(qn("w:tr")):
                        c_pos = 0
                        for tc in tr.findall(qn("w:tc")):
                            tc_pr = tc.find(qn("w:tcPr"))
                            span = 1
                            if tc_pr is not None:
                                gs = tc_pr.find(qn("w:gridSpan"))
                                if gs is not None and gs.get(qn("w:val")):
                                    span = int(gs.get(qn("w:val")))
                                tcw = tc_pr.find(qn("w:tcW"))
                                if tcw is not None and (tcw.get(qn("w:type")) or "dxa") == "dxa":
                                    cell_w = sum(new_widths[c_pos : c_pos + span])
                                    if cell_w > 0:
                                        tcw.set(qn("w:w"), str(cell_w))
                            c_pos += span

    # 6. CLR-01 (--bw): Pure Black & White Academic Print Mode (document + styles + headers/footers)
    if "CLR-01" in enabled:
        theme_attrs = [
            qn("w:themeColor"), qn("w:themeTint"), qn("w:themeShade"),
            qn("w:themeFill"), qn("w:themeFillTint"), qn("w:themeFillShade"),
        ]
        border_tags = {
            qn("w:top"), qn("w:bottom"), qn("w:left"), qn("w:right"),
            qn("w:insideH"), qn("w:insideV"), qn("w:between"), qn("w:bar"),
        }
        xml_roots = [("document", doc.element.body), ("styles", doc.styles.element)]
        for s_i, sec in enumerate(doc.sections, start=1):
            xml_roots.append((f"header#{s_i}", sec.header._element))
            xml_roots.append((f"footer#{s_i}", sec.footer._element))

        for root_name, root_el in xml_roots:
            c_cnt = s_cnt = b_cnt = 0
            for el in root_el.iter(qn("w:color")):
                old_v = el.get(qn("w:val"), "")
                had_t = any(a in el.attrib for a in theme_attrs)
                if old_v.upper() != "000000" or had_t:
                    c_cnt += 1
                    if apply:
                        el.set(qn("w:val"), "000000")
                        for a in theme_attrs:
                            el.attrib.pop(a, None)
            for el in root_el.iter(qn("w:shd")):
                old_f = el.get(qn("w:fill"), "")
                had_t = any(a in el.attrib for a in theme_attrs)
                if (old_f and not _is_grayscale_hex(old_f)) or had_t:
                    s_cnt += 1
                    if apply:
                        for a in theme_attrs:
                            el.attrib.pop(a, None)
                        if old_f and not _is_grayscale_hex(old_f):
                            el.set(qn("w:fill"), "F2F2F2")
            for el in root_el.iter():
                if el.tag in border_tags:
                    old_c = el.get(qn("w:color"), "")
                    had_t = any(a in el.attrib for a in theme_attrs)
                    if (old_c and not _is_grayscale_hex(old_c)) or had_t:
                        b_cnt += 1
                        if apply:
                            for a in theme_attrs:
                                el.attrib.pop(a, None)
                            if old_c and not _is_grayscale_hex(old_c):
                                el.set(qn("w:color"), "000000")
            if c_cnt or s_cnt or b_cnt:
                report.actions.append(
                    FixAction("CLR-01", root_name, f"แปลงสีเป็นขาว-ดำล้วน (ข้อความ {c_cnt}, พื้นหลัง {s_cnt}, เส้นขอบ {b_cnt})")
                )

        # Ensure TOC/Hyperlink/Heading styles explicitly enforce #000000 and no blue hyperlink underline
        for st in doc.styles.element.findall(qn("w:style")):
            sid = st.get(qn("w:styleId")) or ""
            if sid in {"Normal", "Hyperlink", "FollowedHyperlink", "TOCHeading", "Title", "Subtitle"} or sid.startswith(("TOC", "Heading")):
                rpr = st.find(qn("w:rPr"))
                if rpr is None:
                    if apply:
                        rpr = OxmlElement("w:rPr")
                        st.append(rpr)
                    else:
                        continue
                col = rpr.find(qn("w:color"))
                if col is None or (col.get(qn("w:val")) or "").upper() != "000000":
                    report.actions.append(FixAction("CLR-01", f"style:{sid}", f"บังคับสีดำ #000000 ให้สไตล์ '{sid}'"))
                    if apply:
                        if col is None:
                            col = OxmlElement("w:color")
                            rpr.append(col)
                        col.set(qn("w:val"), "000000")
                        for a in theme_attrs:
                            col.attrib.pop(a, None)
                if sid in {"Hyperlink", "FollowedHyperlink"} and rpr.find(qn("w:u")) is not None:
                    if apply:
                        rpr.remove(rpr.find(qn("w:u")))

    # 6b. Sync w:sz == w:szCs on TOC styles in styles.xml so FNT-04 stays 0 after Word updates TOC
    if "FNT-04" in enabled:
        for st in doc.styles.element.findall(qn("w:style")):
            sid = st.get(qn("w:styleId")) or ""
            if sid.startswith("TOC"):
                rpr = st.find(qn("w:rPr"))
                if rpr is not None:
                    sz_el = rpr.find(qn("w:sz"))
                    szcs_el = rpr.find(qn("w:szCs"))
                    if sz_el is not None and sz_el.get(qn("w:val")):
                        v = sz_el.get(qn("w:val"))
                        if szcs_el is None or szcs_el.get(qn("w:val")) != v:
                            report.actions.append(FixAction("FNT-04", f"style:{sid}", f"ซิงก์ w:szCs={v} ในสไตล์ '{sid}'"))
                            if apply:
                                if szcs_el is None:
                                    szcs_el = OxmlElement("w:szCs")
                                    rpr.append(szcs_el)
                                szcs_el.set(qn("w:val"), v)

    # 7. LAY-01 (--prevent-orphans): Keep table header Row 0 & caption/step headings attached to following content
    if "LAY-01" in enabled:
        def _ensure_kn(p_el) -> bool:
            ppr = p_el.find(qn("w:pPr"))
            if ppr is None:
                if apply:
                    ppr = OxmlElement("w:pPr")
                    p_el.insert(0, ppr)
                else:
                    return True
            if ppr.find(qn("w:keepNext")) is None:
                if apply:
                    ppr.append(OxmlElement("w:keepNext"))
                return True
            return False

        cap_cnt = 0
        for p_el in doc.element.body.findall(qn("w:p")):
            txt = _p_plain_text(p_el)
            if txt.startswith(("ตารางที่ ", "ขั้นที่", "ขั้นตอนที่ ", "ตอนที่ ", "ส่วนที่ ", "เกณฑ์การประเมิน")):
                if _ensure_kn(p_el):
                    cap_cnt += 1
        tbl_kn_cnt = 0
        for tbl_el in doc.element.body.findall(f".//{qn('w:tbl')}"):
            rows = tbl_el.findall(qn("w:tr"))
            if len(rows) < 2:
                continue
            changed = False
            for tc in rows[0].findall(qn("w:tc")):
                for p_el in tc.findall(qn("w:p")):
                    if _ensure_kn(p_el):
                        changed = True
            if changed:
                tbl_kn_cnt += 1
        if cap_cnt or tbl_kn_cnt:
            report.actions.append(
                FixAction("LAY-01", "document", f"เพิ่ม keepNext ป้องกันหัวตาราง/หัวข้อค้างเดี่ยว (หัวตาราง {tbl_kn_cnt}, หัวข้อ/คำบรรยาย {cap_cnt})")
            )

    # 8. TOC-01 (--wire-lot-lof / --repair-toc): Wire TableCaption/FigureCaption LOT/LOF & restore missing _Toc bookmarks
    if "TOC-01" in enabled:
        body_el = doc.element.body
        children = list(body_el)
        # Find where main body starts (after front-matter TOC)
        body_start = 0
        for idx, el in enumerate(children):
            if idx > 15 and el.tag == qn("w:p") and _p_plain_text(el).startswith(("บทที่ 1", "1. บทนำ")):
                body_start = idx
                break

        if wire_lot_lof or (only_rules and "TOC-01" in enabled):
            # Ensure TableCaption & FigureCaption styles exist
            existing_sids = {s.get(qn("w:styleId")) for s in doc.styles.element.findall(qn("w:style"))}
            for sid in ("TableCaption", "FigureCaption"):
                if sid not in existing_sids and apply:
                    st = OxmlElement("w:style")
                    st.set(qn("w:type"), "paragraph")
                    st.set(qn("w:styleId"), sid)
                    st.set(qn("w:customStyle"), "1")
                    nm = OxmlElement("w:name")
                    nm.set(qn("w:val"), sid)
                    st.append(nm)
                    bo = OxmlElement("w:basedOn")
                    bo.set(qn("w:val"), "Normal")
                    st.append(bo)
                    doc.styles.element.append(st)

            t_tagged = f_tagged = 0
            for idx, el in enumerate(children):
                if idx < body_start or el.tag != qn("w:p"):
                    continue
                txt = _p_plain_text(el)
                if not txt or "(ต่อ)" in txt:
                    continue
                tgt_sid = None
                if re.match(r"^ตารางที่\s+[ก-ฮ0-9]+", txt):
                    tgt_sid = "TableCaption"
                    t_tagged += 1
                elif re.match(r"^ภาพที่\s+[ก-ฮ0-9]+", txt):
                    tgt_sid = "FigureCaption"
                    f_tagged += 1
                if tgt_sid and apply:
                    ppr = el.find(qn("w:pPr"))
                    if ppr is None:
                        ppr = OxmlElement("w:pPr")
                        el.insert(0, ppr)
                    ps = ppr.find(qn("w:pStyle"))
                    if ps is None:
                        ps = OxmlElement("w:pStyle")
                        ppr.insert(0, ps)
                    ps.set(qn("w:val"), tgt_sid)

            for idx, el in enumerate(children[:body_start]):
                if el.tag == qn("w:p"):
                    txt = _p_plain_text(el)
                    if txt == "สารบัญตาราง" and idx + 1 < body_start and apply:
                        for instr in children[idx + 1].iter(qn("w:instrText")):
                            if instr.text and "TOC" in instr.text:
                                instr.text = ' TOC \\h \\z \\t "TableCaption,1" '
                    elif txt == "สารบัญภาพ" and idx + 1 < body_start and apply:
                        for instr in children[idx + 1].iter(qn("w:instrText")):
                            if instr.text and "TOC" in instr.text:
                                instr.text = ' TOC \\h \\z \\t "FigureCaption,1" '
            if t_tagged or f_tagged:
                report.actions.append(FixAction("TOC-01", "LOT/LOF", f"ผูกสไตล์สารบัญตาราง ({t_tagged}) และสารบัญภาพ ({f_tagged})"))

        if repair_toc or (only_rules and "TOC-01" in enabled):
            existing_bms = {b.get(qn("w:name")) for b in body_el.iter(qn("w:bookmarkStart")) if b.get(qn("w:name"))}
            max_bm_id = max([int(b.get(qn("w:id")) or 0) for b in body_el.iter(qn("w:bookmarkStart"))] + [500])
            repaired = 0
            for idx, el in enumerate(children[:body_start]):
                if el.tag != qn("w:p"):
                    continue
                bm_name = None
                for instr in el.iter(qn("w:instrText")):
                    if instr.text and "_Toc" in instr.text:
                        m = re.search(r"(_Toc\d+)", instr.text)
                        if m and m.group(1) not in existing_bms:
                            bm_name = m.group(1)
                if not bm_name:
                    continue
                clean_h = re.sub(r"(Error!.*|\.{2,}.*|\d+)$", "", _p_plain_text(el)).strip()
                if len(clean_h) < 4:
                    continue
                pref = clean_h[:20]
                for b_el in children[body_start:]:
                    if b_el.tag == qn("w:p") and _p_plain_text(b_el).startswith(pref):
                        repaired += 1
                        if apply:
                            max_bm_id += 1
                            bs = OxmlElement("w:bookmarkStart")
                            bs.set(qn("w:id"), str(max_bm_id))
                            bs.set(qn("w:name"), bm_name)
                            be = OxmlElement("w:bookmarkEnd")
                            be.set(qn("w:id"), str(max_bm_id))
                            pos = 1 if (len(b_el) > 0 and b_el[0].tag == qn("w:pPr")) else 0
                            b_el.insert(pos, bs)
                            b_el.append(be)
                            existing_bms.add(bm_name)
                        break
            if repaired:
                report.actions.append(FixAction("TOC-01", "TOC", f"กู้คืน Bookmark สารบัญที่หายไปจำนวน {repaired} จุด"))

    # 9. TBL-09 (--unify-table-style): Harmonize single black 4-unit borders & standard cell margins across bordered data tables
    if "TBL-09" in enabled:
        unified = 0
        for tbl_el in doc.element.body.findall(f".//{qn('w:tbl')}"):
            tbl_pr = tbl_el.find(qn("w:tblPr"))
            if tbl_pr is None:
                continue
            b_el = tbl_pr.find(qn("w:tblBorders"))
            if b_el is None:
                st_el = tbl_pr.find(qn("w:tblStyle"))
                st_val = (st_el.get(qn("w:val")) or "") if st_el is not None else ""
                rows_chk = tbl_el.findall(qn("w:tr"))
                r0_cells = [_p_plain_text(tc) for tc in (rows_chk[0].findall(qn("w:tc")) if rows_chk else [])]
                is_toc_tbl = len(r0_cells) == 2 and r0_cells[1] in {"หน้า", "Page"}
                if is_toc_tbl and "Grid" not in st_val:
                    continue  # skip borderless TOC tables (เรื่อง | หน้า)
            elif not any(ch.get(qn("w:val"), "none") not in {"none", "nil"} for ch in b_el):
                continue  # skip explicitly borderless layout tables
            unified += 1
            if apply:
                if b_el is not None:
                    tbl_pr.remove(b_el)
                new_b = OxmlElement("w:tblBorders")
                for bn in ("top", "left", "bottom", "right", "insideH", "insideV"):
                    be = OxmlElement(f"w:{bn}")
                    be.set(qn("w:val"), "single")
                    be.set(qn("w:sz"), "4")
                    be.set(qn("w:space"), "0")
                    be.set(qn("w:color"), "000000")
                    new_b.append(be)
                tbl_pr.append(new_b)
                old_mar = tbl_pr.find(qn("w:tblCellMar"))
                if old_mar is not None:
                    tbl_pr.remove(old_mar)
                new_mar = OxmlElement("w:tblCellMar")
                for mn, mv in (("top", "60"), ("bottom", "60"), ("left", "100"), ("right", "100")):
                    me = OxmlElement(f"w:{mn}")
                    me.set(qn("w:w"), mv)
                    me.set(qn("w:type"), "dxa")
                    new_mar.append(me)
                tbl_pr.append(new_mar)
        if unified:
            report.actions.append(FixAction("TBL-09", "tables", f"ปรับมาตรฐานเส้นขอบและระยะขอบเซลล์ให้สอดคล้องกันทั้งเล่ม ({unified} ตาราง)"))

    # 10. PAR-13 (--thai-wrap): Safe natural Thai clause spacing & NBSP after list numbers for Word en-us
    if "PAR-13" in enabled:
        CLAUSE_BREAK_RE = re.compile(
            r"(?<=[\u0E00-\u0E7F])(?=(?:และ|หรือ|เพื่อ|โดย|สำหรับ|รวมถึง|พร้อมทั้ง|ซึ่ง|ผ่าน|จากระบบ|ในระบบ|ของระบบ))"
        )
        LIST_NUM_RE = re.compile(r"^(\s*\d+(?:\.\d+)*\.)\s+(?=\S)")
        LONG_THAI_RE = re.compile(r"[\u0E00-\u0E7F]{45,}")
        wrap_cnt = 0
        for p_el in doc.element.body.iter(qn("w:p")):
            if p_el.find(f".//{qn('w:instrText')}") is not None:
                continue
            t_els = list(p_el.iter(qn("w:t")))
            for idx_t, t_el in enumerate(t_els):
                orig = t_el.text or ""
                if not orig:
                    continue
                new_txt = orig
                if idx_t == 0:
                    new_txt = LIST_NUM_RE.sub("\\1\u00A0", new_txt)
                if LONG_THAI_RE.search(new_txt):
                    def _space_chunk(m: re.Match) -> str:
                        chunk = m.group(0)
                        parts = CLAUSE_BREAK_RE.split(chunk)
                        if len(parts) <= 1:
                            return chunk
                        out_parts: list[str] = [parts[0]]
                        acc = len(parts[0])
                        for seg in parts[1:]:
                            if acc >= 18:
                                out_parts.append(" " + seg)
                                acc = len(seg)
                            else:
                                out_parts.append(seg)
                                acc += len(seg)
                        return "".join(out_parts)
                    new_txt = LONG_THAI_RE.sub(_space_chunk, new_txt)
                if new_txt != orig:
                    wrap_cnt += 1
                    if apply:
                        t_el.text = new_txt
                        t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        if wrap_cnt:
            report.actions.append(FixAction("PAR-13", "document", f"ปรับเว้นวรรคภาษาไทยและผูกเลขข้อ NBSP สำหรับ Word en-us ({wrap_cnt} จุด)"))

    # 11. LAY-02 (--appendix-dividers): Format standalone appendix divider titles cleanly (20pt bold centered black)
    if "LAY-02" in enabled:
        APPX_DIV_RE = re.compile(r"^ภาคผนวก(?:\s+[ก-ฮ])?$")
        div_cnt = 0
        for p_el in doc.element.body.findall(qn("w:p")):
            txt = _p_plain_text(p_el)
            if not APPX_DIV_RE.match(txt):
                continue
            div_cnt += 1
            if apply:
                ppr = p_el.find(qn("w:pPr"))
                if ppr is None:
                    ppr = OxmlElement("w:pPr")
                    p_el.insert(0, ppr)
                jc = ppr.find(qn("w:jc"))
                if jc is None:
                    jc = OxmlElement("w:jc")
                    ppr.append(jc)
                jc.set(qn("w:val"), "center")
                for r_el in p_el.findall(qn("w:r")):
                    rpr = r_el.find(qn("w:rPr"))
                    if rpr is None:
                        rpr = OxmlElement("w:rPr")
                        r_el.insert(0, rpr)
                    for tag in ("w:b", "w:bCs"):
                        if rpr.find(qn(tag)) is None:
                            rpr.append(OxmlElement(tag))
                    for tag in ("w:sz", "w:szCs"):
                        el = rpr.find(qn(tag))
                        if el is None:
                            el = OxmlElement(tag)
                            rpr.append(el)
                        el.set(qn("w:val"), "40")
                    col = rpr.find(qn("w:color"))
                    if col is None:
                        col = OxmlElement("w:color")
                        rpr.append(col)
                    col.set(qn("w:val"), "000000")
        if div_cnt:
            report.actions.append(FixAction("LAY-02", "appendices", f"จัดมาตรฐานหน้าคั่นภาคผนวก TH Sarabun 20pt หนา ดำ กึ่งกลาง ({div_cnt} หน้า)"))

    if apply and report.actions:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        bak = src.with_name(f"{src.stem}.{ts}.bak{src.suffix}")
        shutil.copy2(src, bak)
        report.backup_path = str(bak)
        dest = src
        try:
            doc.save(str(dest))
        except PermissionError:
            dest = _resolve_unlocked_out_path(src)
            doc.save(str(dest))
        # Post-Save OOXML Health Guard (v4.0): verify saved DOCX is never corrupted
        health = validate_docx_xml(dest)
        if not health.is_valid:
            shutil.copy2(bak, dest)
            raise RuntimeError(f"XML Guard aborted save (backup restored): {'; '.join(health.errors)}")
        report.saved_path = str(dest)
        log_path = dest.with_name(f"{dest.stem}.{ts}.fixlog.json")
        log_path.write_text(json.dumps(report.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8")
        report.log_path = str(log_path)

    return report


def format_fix_report(rep: FixReport) -> str:
    mode = "DRY-RUN (ยังไม่แก้ไฟล์)" if rep.dry_run else "APPLIED (แก้ไขและสำรองไฟล์แล้ว)"
    lines = [f"=== THAIKIT SAFE FIX [{mode}] ===", f"Target : {rep.target_path}", f"Changes: {len(rep.actions)}"]
    if rep.saved_path and rep.saved_path != rep.target_path:
        lines.append(f"SavedAs: {rep.saved_path} (ไฟล์ต้นฉบับถูกล็อกเปิดค้างอยู่ — บันทึกเป็นไฟล์ใหม่ให้อัตโนมัติ)")
    if rep.backup_path:
        lines.append(f"Backup : {rep.backup_path}")
    if rep.log_path:
        lines.append(f"Log    : {rep.log_path}")
    by_rule: dict[str, list[FixAction]] = {}
    for a in rep.actions:
        by_rule.setdefault(a.rule_id, []).append(a)
    for rid, items in sorted(by_rule.items()):
        lines.append(f"  - [{rid}] {len(items)} รายการ (ตัวอย่าง: {items[0].location} — {items[0].description})")
        if items[0].before or items[0].after:
            lines.append(f"      diff: '{items[0].before}' -> '{items[0].after}'")
    return "\n".join(lines)
