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

ALLOW_LIST = {
    "FNT-03",  # sync bCs/iCs with b/i on Thai runs
    "FNT-04",  # sync szCs with sz
    "FNT-06",  # add w:lang th-TH
    "FNT-11",  # replace thaiDistribute with left (when profile forbids it)
    "PAR-01",  # remove empty spacer paragraphs
    "PAR-05",  # add keepNext to headings
    "PAR-07",  # normalize decomposed Sara Am, ZWSP/BOM, double space, space before ๆ/ฯ
    "TBL-03",  # add tblHeader to data table first row
    "TBL-04",  # add cantSplit to table rows
    "PKG-01",  # clear default machine metadata creator/lastModifiedBy
}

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
    backup_path: str | None = None
    log_path: str | None = None
    actions: list[FixAction] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "target_path": self.target_path,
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


def run_safe_fix(
    docx_path: str | Path,
    profile: dict[str, Any],
    *,
    apply: bool = False,
    only_rules: set[str] | None = None,
) -> FixReport:
    """Plan or apply allow-listed safe XML/text fixes without ever modifying prose meaning or numbers."""
    src = Path(docx_path)
    enabled = ALLOW_LIST if not only_rules else (ALLOW_LIST & {r.upper() for r in only_rules})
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

    if apply and report.actions:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        bak = src.with_name(f"{src.stem}.{ts}.bak{src.suffix}")
        shutil.copy2(src, bak)
        report.backup_path = str(bak)
        doc.save(str(src))
        log_path = src.with_name(f"{src.stem}.{ts}.fixlog.json")
        log_path.write_text(json.dumps(report.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8")
        report.log_path = str(log_path)

    return report


def format_fix_report(rep: FixReport) -> str:
    mode = "DRY-RUN (ยังไม่แก้ไฟล์)" if rep.dry_run else "APPLIED (แก้ไขและสำรองไฟล์แล้ว)"
    lines = [f"=== THAIKIT SAFE FIX [{mode}] ===", f"Target : {rep.target_path}", f"Changes: {len(rep.actions)}"]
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
