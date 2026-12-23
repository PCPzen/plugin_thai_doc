"""Pillar 2 — Page Setup, Paragraph Structure & Thai Text Defect Rules (`PAR-01..10`)."""
from __future__ import annotations

import re
from collections import Counter
from typing import Any

from ..model import DocumentModel
from ..normalize import detect_thai_defects
from .registry import Finding, register_rule

LEADING_WS_RE = re.compile(r"^[ \t]+")
FAKE_HEADING_RE = re.compile(r"^(กิจกรรมที่|บทที่|หัวข้อ|กรณีศึกษา|ปัญหาที่ตรวจพบ|สรุปผล)")
NUM_PREFIX_RE = re.compile(r"^(\d+)[\.\)]\s+")

register_rule("PAR-00", "PAR", "ขนาดกระดาษและระยะขอบตรงโปรไฟล์", "ERROR", False, "ตรวจขนาดหน้า A4 และระยะขอบบน/ล่าง/ซ้าย/ขวาตามโปรไฟล์")
register_rule("PAR-01", "PAR", "ย่อหน้าว่างหรือขึ้นบรรทัดปลอม", "WARN", True, "ห้ามกด Enter ซ้อนเพื่อเว้นบรรทัด หรือใช้ช่องว่าง/Tab นำหน้าแทนการตั้งย่อหน้า")
register_rule("PAR-02", "PAR", "หัวข้อปลอม (ไม่มี Heading/Outline)", "WARN", False, "ตรวจข้อความที่ทำตัวหนา/ใหญ่เหมือนหัวข้อหลักแต่ไม่ได้ใช้สไตล์หัวข้อหรือ outlineLvl")
register_rule("PAR-03", "PAR", "ระยะเยื้องย่อหน้าสม่ำเสมอ", "INFO", False, "ตรวจค่าเยื้องบรรทัดแรกของย่อหน้าเนื้อหาที่เบี่ยงเบนจากค่าส่วนใหญ่ของเอกสาร")
register_rule("PAR-05", "PAR", "ป้องกันหัวข้อตกท้ายหน้า (keepNext)", "WARN", True, "หัวข้อควรตั้ง keepNext เพื่อไม่ให้หัวข้ออยู่โดดท้ายหน้าแยกจากเนื้อหา")
register_rule("PAR-07", "PAR", "ข้อบกพร่องอักขระและช่องว่างภาษาไทย", "WARN", True, "ตรวจสระอำแตก, วรรณยุกต์สลับตำแหน่ง, ZWSP/BOM, ช่องว่างซ้อน และช่องว่างก่อน ๆ/ฯ")
register_rule("PAR-09", "PAR", "ลำดับเลขรายการต่อเนื่อง", "WARN", False, "ตรวจรายการพิมพ์เลขเองที่กระโดดข้ามเลข (เช่น 1, 2, 4)")
register_rule("PAR-10", "PAR", "ย่อหน้ายาวเกินอ่านง่าย", "INFO", False, "แจ้งเตือนเมื่อย่อหน้าเดียวมีจำนวนอักขระเกินเกณฑ์ในโปรไฟล์")
register_rule("PAR-12", "PAR", "โครงสร้างเอกสารตามโปรไฟล์ (TOC/บรรณานุกรม/เลขหน้า)", "WARN", False, "ตรวจสารบัญ บรรณานุกรม และฟิลด์เลขหน้าเฉพาะเมื่อโปรไฟล์บังคับ")
register_rule("PAR-13", "PAR", "ข้อความไทยติดกันยาวเกินเกณฑ์สำหรับ Word en-us", "INFO", True, "ตรวจประโยคภาษาไทยที่ติดกันยาวไม่มีวรรค (>=55 อักขระ) หรือเลขข้อที่เสี่ยงหลุดบรรทัดบน Word en-us (แก้ได้ด้วย --thai-wrap)")


def check(model: DocumentModel, profile: dict[str, Any]) -> list[Finding]:
    findings: list[Finding] = []
    page_cfg = profile.get("page", {})
    struct_cfg = profile.get("structure", {})
    tol = float(page_cfg.get("tolerance_cm", 0.35))
    exp_w = float(page_cfg.get("width_cm", 21.0))
    exp_h = float(page_cfg.get("height_cm", 29.7))
    margins = page_cfg.get("margins_cm", {})
    allow_left = page_cfg.get("allow_left_margin_cm") or [float(margins.get("left", 2.54))]
    allow_maiyamok_sp = bool(struct_cfg.get("allow_space_before_maiyamok", False))
    max_chars = int(struct_cfg.get("max_paragraph_chars", 1400))

    # PAR-00: Page size & margins
    for sec in model.sections:
        w, h = (sec.width_cm, sec.height_cm) if sec.orientation == "portrait" else (sec.height_cm, sec.width_cm)
        if abs(w - exp_w) > 0.5 or abs(h - exp_h) > 0.5:
            findings.append(
                Finding("PAR-00", "ERROR", f"Section {sec.index}: ขนาดกระดาษ {sec.width_cm}×{sec.height_cm} ซม. ไม่ตรงกับ {exp_w}×{exp_h} ซม.", f"section#{sec.index}", "PAR-00:page_size")
            )
        if not any(abs(sec.margin_left_cm - al) <= tol for al in allow_left):
            findings.append(
                Finding("PAR-00", "WARN", f"Section {sec.index}: ขอบซ้าย {sec.margin_left_cm} ซม. (โปรไฟล์อนุญาต {allow_left} ±{tol} ซม.)", f"section#{sec.index}", "PAR-00:margin_left")
            )
        for side, actual in (("top", sec.margin_top_cm), ("bottom", sec.margin_bottom_cm), ("right", sec.margin_right_cm)):
            exp = float(margins.get(side, 2.54))
            if abs(actual - exp) > tol:
                findings.append(
                    Finding("PAR-00", "WARN", f"Section {sec.index}: ขอบ {side} = {actual} ซม. (โปรไฟล์กำหนด {exp} ±{tol} ซม.)", f"section#{sec.index}", f"PAR-00:margin_{side}")
                )

    empty_locs: list[str] = []
    leading_ws_locs: list[str] = []
    fake_heading_locs: list[str] = []
    no_keepnext_locs: list[str] = []
    defects_by_kind: Counter[str] = Counter()
    defect_samples: dict[str, list[str]] = {}
    long_para_locs: list[str] = []
    body_indents: Counter[float] = Counter()

    # Track numbered manual lists in body
    prev_num: int | None = None
    list_jumps: list[str] = []

    for p in model.paragraphs:
        raw = p.text
        stripped = raw.strip()
        if not stripped:
            # Skip paragraphs containing fields, breaks, sectPr, drawings, equations, etc.
            if not p.has_special_content and not p.has_field and not any(r.has_line_break for r in p.runs):
                empty_locs.append(p.location)
            prev_num = None
            continue

        if LEADING_WS_RE.match(raw):
            leading_ws_locs.append(p.location)

        sname = (p.style_name or "").lower()
        is_heading_style = "heading" in sname or "title" in sname or p.outline_lvl is not None

        if is_heading_style and not p.keep_next and "title" not in sname:
            no_keepnext_locs.append(f"{p.location}('{stripped[:25]}')")

        if not is_heading_style and len(stripped) <= 90 and FAKE_HEADING_RE.match(stripped):
            non_empty_runs = [r for r in p.runs if r.text.strip()]
            if non_empty_runs and all(r.bold for r in non_empty_runs) and any((r.size_pt or 16) >= 18 for r in non_empty_runs):
                fake_heading_locs.append(f"{p.location}('{stripped[:30]}')")

        if not is_heading_style and len(stripped) > 80:
            body_indents[round(p.first_line_cm, 2)] += 1

        if len(stripped) > max_chars:
            long_para_locs.append(f"{p.location}({len(stripped)} chars)")

        m = NUM_PREFIX_RE.match(stripped)
        if m:
            cur = int(m.group(1))
            if prev_num is not None and cur > prev_num + 1:
                list_jumps.append(f"{p.location}({prev_num}->{cur})")
            prev_num = cur
        elif not stripped.startswith(("•", "-", "–")):
            prev_num = None

    # Thai text defects across ALL paragraphs (body, tables, textboxes, headers/footers, footnotes)
    for p in model.all_paragraphs():
        if not p.text.strip():
            continue
        for kind, cnt in detect_thai_defects(p.text, allow_space_before_maiyamok=allow_maiyamok_sp):
            defects_by_kind[kind] += cnt
            defect_samples.setdefault(kind, [])
            if len(defect_samples[kind]) < 5:
                defect_samples[kind].append(p.location)

    if empty_locs:
        findings.append(
            Finding("PAR-01", "WARN", f"พบย่อหน้าว่าง {len(empty_locs)} จุด (ควรใช้ space_before/after แทนการกด Enter): {', '.join(empty_locs[:6])}", empty_locs[0], "PAR-01:empty_para", True)
        )
    if leading_ws_locs:
        findings.append(
            Finding("PAR-01", "WARN", f"พบการใช้ช่องว่าง/Tab นำหน้าย่อหน้า {len(leading_ws_locs)} จุด: {', '.join(leading_ws_locs[:6])}", leading_ws_locs[0], "PAR-01:leading_ws", False)
        )
    if fake_heading_locs:
        findings.append(
            Finding("PAR-02", "WARN", f"พบหัวข้อปลอม (ตัวหนาขนาดใหญ่แต่ไม่ได้ใช้ Heading style/outlineLvl) {len(fake_heading_locs)} แห่ง: {', '.join(fake_heading_locs[:4])}", fake_heading_locs[0], "PAR-02:fake_heading", False)
        )
    if len(body_indents) >= 3:
        top_ind, _ = body_indents.most_common(1)[0]
        outliers = {k: v for k, v in body_indents.items() if abs(k - top_ind) > 0.25 and k > 0}
        if outliers:
            findings.append(
                Finding("PAR-03", "INFO", f"ระยะเยื้องบรรทัดแรกของเนื้อหาไม่สม่ำเสมอ (ค่าหลัก {top_ind} ซม., ค่าอื่น {outliers})", "document", "PAR-03:indent_variance", False)
            )
    if no_keepnext_locs:
        findings.append(
            Finding("PAR-05", "WARN", f"พบหัวข้อที่ไม่ได้ตั้ง keepNext (เสี่ยงหัวข้อตกท้ายหน้า) {len(no_keepnext_locs)} จุด: {', '.join(no_keepnext_locs[:4])}", no_keepnext_locs[0], "PAR-05:heading_keepnext", True)
        )
    for kind, total in defects_by_kind.items():
        locs = ", ".join(defect_samples.get(kind, []))
        findings.append(
            Finding("PAR-07", "WARN", f"พบข้อบกพร่องข้อความไทย [{kind}] จำนวน {total} แห่ง (เช่น {locs})", locs.split(", ")[0] if locs else "document", f"PAR-07:{kind}", True)
        )
    if list_jumps:
        findings.append(
            Finding("PAR-09", "WARN", f"พบเลขรายการกระโดดข้ามลำดับ: {', '.join(list_jumps[:5])}", list_jumps[0], "PAR-09:list_jump", False)
        )
    if long_para_locs:
        findings.append(
            Finding("PAR-10", "INFO", f"พบย่อหน้ายาวเกิน {max_chars} อักขระจำนวน {len(long_para_locs)} แห่ง: {', '.join(long_para_locs[:4])}", long_para_locs[0], "PAR-10:long_para", False)
        )

    # PAR-13: Long unbroken Thai runs risky on Word en-us (no Thai proofing)
    long_thai_re = re.compile(r"[\u0E00-\u0E7F]{55,}")
    wrap_risk_locs: list[str] = []
    for p in model.all_paragraphs():
        if p.has_field or not p.text.strip():
            continue
        if long_thai_re.search(p.text):
            wrap_risk_locs.append(p.location)
    if wrap_risk_locs:
        findings.append(
            Finding(
                "PAR-13",
                "INFO",
                f"พบข้อความภาษาไทยติดกันยาว >=55 อักขระไม่มีวรรค {len(wrap_risk_locs)} จุด (เสี่ยงตัดคำขาดบน Word en-us — แก้ได้ด้วย --thai-wrap): {', '.join(wrap_risk_locs[:4])}",
                wrap_risk_locs[0],
                "PAR-13:thai_wrap_risk",
                True,
            )
        )

    # PAR-12: Profile-driven structure requirements (TOC, Bibliography, Page Numbers)
    all_fields = " ".join(instr for p in model.all_paragraphs() for instr in p.field_instrs).upper()
    if struct_cfg.get("require_toc", False) and "TOC" not in all_fields:
        findings.append(Finding("PAR-12", "WARN", "โปรไฟล์กำหนดให้มีสารบัญ (TOC field) แต่ไม่พบในเอกสาร", "document", "PAR-12:missing_toc", False))
    if struct_cfg.get("require_bibliography", False):
        has_bib = any(any(k in p.text for k in ("บรรณานุกรม", "เอกสารอ้างอิง", "References")) for p in model.paragraphs)
        if not has_bib:
            findings.append(Finding("PAR-12", "WARN", "โปรไฟล์กำหนดให้มีหัวข้อบรรณานุกรม/เอกสารอ้างอิง แต่ไม่พบในเอกสาร", "document", "PAR-12:missing_bib", False))
    if struct_cfg.get("require_page_numbers", False) and "PAGE" not in all_fields:
        findings.append(Finding("PAR-12", "WARN", "ไม่พบฟิลด์เลขหน้า (PAGE) ในหัว/ท้ายกระดาษ", "header/footer", "PAR-12:missing_page_num", False))

    return findings
