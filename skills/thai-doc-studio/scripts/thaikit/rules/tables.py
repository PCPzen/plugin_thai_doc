"""Pillar 3 — Table Engine Rules (`TBL-01..09`, `TBL-12`) incl. Numeric Total Verification."""
from __future__ import annotations

import re
from collections import Counter
from typing import Any

from ..model import DocumentModel, TableModel
from .registry import Finding, register_rule

NUM_RE = re.compile(r"^[+-]?\d{1,3}(?:,\d{3})*(?:\.\d+)?%?$")
TOTAL_ROW_RE = re.compile(r"^(รวม|รวมทั้งสิ้น|ผลรวม|ยอดรวม|Total|Sum)\b", re.IGNORECASE)

register_rule("TBL-01", "TBL", "โครงสร้างกริดตารางสมบูรณ์ (gridSpan == gridCol)", "ERROR", False, "ตรวจว่าผลรวม gridSpan ของทุกแถวตรงกับจำนวน gridCol ไม่มีแถวขาด/เกิน")
register_rule("TBL-02", "TBL", "ความกว้างตารางและ fixed layout ไม่เกินขอบพิมพ์", "ERROR", False, "ตรวจ tblW/gridCol/tcW ไม่ขัดกัน ไม่เกินพื้นที่พิมพ์ และใช้ fixed layout")
register_rule("TBL-03", "TBL", "แถวหัวตารางตั้งซ้ำทุกหน้า (tblHeader)", "WARN", True, "ตารางข้อมูลที่มีหลายแถวควรตั้ง w:tblHeader ให้หัวตารางซ้ำเมื่อขึ้นหน้าใหม่")
register_rule("TBL-04", "TBL", "ป้องกันแถวตารางฉีกข้ามหน้า (cantSplit)", "WARN", True, "ทุกแถวของตารางควรตั้ง w:cantSplit ไม่ให้ข้อความครึ่งแถวฉีกข้ามหน้า")
register_rule("TBL-05", "TBL", "ข้อความล้นกรอบตาราง (Render Gate)", "WARN", False, "ตรวจจากพิกัด PDF จริงว่าข้อความหรือกรอบตารางไม่ล้นออกนอกระยะขอบ")
register_rule("TBL-07", "TBL", "ความถูกต้องของตัวเลขแถวรวม/ร้อยละ", "ERROR", False, "คำนวณผลรวมตัวเลขและร้อยละในแถวรวมเทียบกับตัวเลขในตารางจริง")
register_rule("TBL-08", "TBL", "ความสม่ำเสมอของช่องว่าง/ขีดในตาราง", "INFO", False, "ตรวจการใช้ '-', 'N/A', และช่องว่างปะปนกันในคอลัมน์เดียวกัน")
register_rule("TBL-09", "TBL", "ความสม่ำเสมอของสไตล์ตารางทั้งเล่ม", "WARN", False, "ตรวจลายนิ้วมือสไตล์ (เส้นขอบ/ระยะขอบเซลล์) ของตารางข้อมูลให้สม่ำเสมอ")
register_rule("TBL-10", "TBL", "หัวตารางต้องผูกกับแถวข้อมูลแรก (keepNext)", "INFO", True, "แถวหัวตาราง (Row 0) ควรตั้ง keepNext เพื่อไม่ให้หัวตารางค้างโดดเดี่ยวท้ายหน้าแยกจากแถวข้อมูล (แก้ได้ด้วย --prevent-orphans)")
register_rule("TBL-12", "TBL", "ตารางจัดเลย์เอาต์ (ไม่มีเส้น) แยกจากตารางข้อมูล", "INFO", False, "ตรวจพบตารางไร้เส้นขอบและไม่บังคับหัวตารางหรือคำอธิบายตาราง")


def _parse_number(s: str) -> tuple[float | None, bool]:
    t = s.strip().replace("บาท", "").replace("ล้านบาท", "").strip()
    is_pct = t.endswith("%")
    if is_pct:
        t = t[:-1].strip()
    if not NUM_RE.match(t):
        return None, is_pct
    try:
        return float(t.replace(",", "")), is_pct
    except ValueError:
        return None, is_pct


def _is_layout_table(tbl: TableModel) -> bool:
    if not tbl.has_borders and not any(r.is_header for r in tbl.rows):
        return True
    # Single-column flowchart/diagram table (alternating boxes and ▼ arrows)
    if len(tbl.grid_cols_twips) == 1 and any("▼" in c.text for r in tbl.rows for c in r.cells):
        return True
    return False


def _row_grid_map(row) -> dict[int, Any]:
    """Map physical grid column start index -> TableCellModel, respecting gridSpan."""
    out: dict[int, Any] = {}
    col = 0
    for cell in row.cells:
        out[col] = cell
        col += max(1, cell.grid_span)
    return out


def check(model: DocumentModel, profile: dict[str, Any]) -> list[Finding]:
    findings: list[Finding] = []
    t_cfg = profile.get("tables", {})
    struct_cfg = profile.get("structure", {})
    req_fixed = bool(t_cfg.get("require_fixed_layout", True))
    req_hdr = bool(t_cfg.get("require_header_repeat", True))
    req_cantsplit = bool(t_cfg.get("require_cant_split", True))
    chk_totals = bool(t_cfg.get("check_numeric_totals", True))
    req_style_cons = bool(t_cfg.get("require_style_consistency", True))
    req_captions = bool(struct_cfg.get("require_table_captions", False))

    data_fingerprints: Counter[str] = Counter()

    for tbl in model.tables:
        if model.sections:
            s_idx = min(max(0, tbl.section_index - 1), len(model.sections) - 1)
            printable_twips = model.sections[s_idx].printable_width_twips
        else:
            printable_twips = 9026
        if _is_layout_table(tbl):
            findings.append(
                Finding("TBL-12", "INFO", f"{tbl.location}: จัดเป็นตารางเลย์เอาต์/แผนภาพ (ยกเว้นกฎหัวตารางและคำอธิบายตาราง)", tbl.location, "TBL-12:layout_table", False)
            )
            continue

        # Caption check when required by profile
        if req_captions and tbl.depth == 0:
            if not re.match(r"^(ตารางที่|Table)\s*\d+", tbl.preceding_paragraph_text):
                findings.append(
                    Finding("TBL-03", "WARN", f"{tbl.location}: โปรไฟล์กำหนดให้มีคำอธิบายตาราง (ตารางที่ X) ด้านบนแต่ไม่พบ", tbl.location, "TBL-03:missing_caption", False)
                )

        # TBL-01: Grid integrity
        ncols = len(tbl.grid_cols_twips)
        if ncols > 0:
            ragged = [r.row_idx + 1 for r in tbl.rows if sum(c.grid_span for c in r.cells) != ncols]
            if ragged:
                findings.append(
                    Finding("TBL-01", "ERROR", f"{tbl.location}: จำนวนคอลัมน์ (gridSpan) ไม่เท่ากับ tblGrid ({ncols}) ในแถว {ragged[:5]}", tbl.location, "TBL-01:ragged_grid", False)
                )

        # TBL-02: Widths & fixed layout
        sum_grid = sum(tbl.grid_cols_twips)
        if tbl.depth == 0:
            if tbl.tbl_w_twips and tbl.tbl_w_twips > printable_twips + 180:
                findings.append(
                    Finding("TBL-02", "ERROR", f"{tbl.location}: ความกว้างตาราง ({round(tbl.tbl_w_twips/567,2)} ซม.) เกินพื้นที่พิมพ์ ({round(printable_twips/567,2)} ซม.)", tbl.location, "TBL-02:width_overflow", False)
                )
            elif sum_grid and sum_grid > printable_twips + 180:
                findings.append(
                    Finding("TBL-02", "ERROR", f"{tbl.location}: ผลรวม gridCol ({round(sum_grid/567,2)} ซม.) เกินพื้นที่พิมพ์ ({round(printable_twips/567,2)} ซม.)", tbl.location, "TBL-02:grid_overflow", False)
                )
            if tbl.tbl_w_twips and sum_grid and abs(tbl.tbl_w_twips - sum_grid) > 250:
                findings.append(
                    Finding("TBL-02", "WARN", f"{tbl.location}: tblW ({tbl.tbl_w_twips}) ขัดกับผลรวม gridCol ({sum_grid})", tbl.location, "TBL-02:width_conflict", False)
                )
            if req_fixed and tbl.layout_type != "fixed":
                findings.append(
                    Finding("TBL-02", "WARN", f"{tbl.location}: ไม่ได้ตั้ง w:tblLayout='fixed' (ผลจัดคอลัมน์ใน Word กับ LibreOffice อาจต่างกัน)", tbl.location, "TBL-02:not_fixed", False)
                )

        # TBL-03: Repeating table header
        if req_hdr and len(tbl.rows) >= 2 and not tbl.rows[0].is_header:
            findings.append(
                Finding("TBL-03", "WARN", f"{tbl.location}: แถวหัวตารางไม่ได้ตั้ง w:tblHeader (หัวตารางจะไม่ซ้ำเมื่อขึ้นหน้าใหม่)", tbl.location, "TBL-03:no_tblHeader", True)
            )

        # TBL-10: Header row keepNext (prevent orphaned header row at page bottom)
        if len(tbl.rows) >= 2 and tbl.depth == 0:
            row0_has_kn = any(p.keep_next for c in tbl.rows[0].cells for p in c.paragraphs)
            if not row0_has_kn:
                findings.append(
                    Finding(
                        "TBL-10",
                        "INFO",
                        f"{tbl.location}: แถวหัวตาราง (Row 0) ไม่ได้ตั้ง keepNext เสี่ยงหัวตารางค้างท้ายหน้าแยกจากแถวข้อมูล (แก้ได้ด้วย --prevent-orphans)",
                        tbl.location,
                        "TBL-10:header_no_keepnext",
                        True,
                    )
                )

        # TBL-04: Row cantSplit
        if req_cantsplit:
            missing_cs = [r.row_idx + 1 for r in tbl.rows if not r.cant_split]
            if missing_cs:
                findings.append(
                    Finding("TBL-04", "WARN", f"{tbl.location}: แถวที่ไม่ได้ตั้ง w:cantSplit จำนวน {len(missing_cs)}/{len(tbl.rows)} แถว (เสี่ยงแถวฉีกข้ามหน้า)", tbl.location, "TBL-04:no_cantSplit", True)
                )

        # TBL-07: Numeric sum verification on Total/รวม rows (gridSpan-aware)
        if chk_totals and len(tbl.rows) >= 3:
            last_row = tbl.rows[-1]
            if last_row.cells and TOTAL_ROW_RE.match(last_row.cells[0].text):
                last_map = _row_grid_map(last_row)
                data_rows = [
                    r for r in tbl.rows[1:-1]
                    if not r.is_header and not (r.cells and TOTAL_ROW_RE.match(r.cells[0].text))
                ]
                data_maps = [_row_grid_map(r) for r in data_rows]
                for phys_col, tot_cell in last_map.items():
                    if phys_col == 0:
                        continue
                    tot_val, is_pct = _parse_number(tot_cell.text)
                    if tot_val is None:
                        continue
                    col_vals: list[float] = []
                    for r_map in data_maps:
                        c_obj = r_map.get(phys_col)
                        if c_obj is None or c_obj.v_merge == "continue":
                            continue
                        v, _ = _parse_number(c_obj.text)
                        if v is not None:
                            col_vals.append(v)
                    if len(col_vals) >= 2:
                        calc = round(sum(col_vals), 2)
                        tol = 0.25 if is_pct else max(0.05, abs(calc) * 0.001)
                        if abs(calc - tot_val) > tol:
                            findings.append(
                                Finding(
                                    "TBL-07",
                                    "ERROR",
                                    f"{tbl.location} คอลัมน์ {phys_col+1}: แถวรวมระบุ {tot_val:g} แต่ผลบวกจริงเท่ากับ {calc:g}",
                                    f"{tbl.location}[r{len(tbl.rows)},c{phys_col+1}]",
                                    "TBL-07:sum_mismatch",
                                    False,
                                    {"reported": tot_val, "calculated": calc},
                                )
                            )

        # TBL-08: Mixed empty placeholders in same table
        placeholders_used = set()
        for r in tbl.rows[1:]:
            for c in r.cells:
                t = c.text.strip()
                if t in {"", "-", "–", "—", "N/A", "n/a"}:
                    placeholders_used.add(t or "<empty>")
        if len(placeholders_used) >= 3:
            findings.append(
                Finding("TBL-08", "INFO", f"{tbl.location}: ใช้สัญลักษณ์แทนค่าว่างปะปนกันหลายแบบ ({sorted(placeholders_used)})", tbl.location, "TBL-08:mixed_empty", False)
            )

        if tbl.depth == 0 and tbl.style_fingerprint:
            data_fingerprints[tbl.style_fingerprint] += 1

    # TBL-09: Style fingerprint consistency across top-level data tables
    if req_style_cons and len(data_fingerprints) > 1:
        findings.append(
            Finding(
                "TBL-09",
                "WARN",
                f"พบสไตล์ตารางข้อมูล (เส้นขอบ/ระยะขอบเซลล์) แตกต่างกัน {len(data_fingerprints)} แบบในเอกสารเดียว",
                "document",
                "TBL-09:style_drift",
                False,
            )
        )

    return findings
