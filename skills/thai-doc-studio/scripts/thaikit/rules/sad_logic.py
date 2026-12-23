"""SAD & Academic Logic Rules (`SAD-01` .. `SAD-03`) — v4.0.

Checks common Thai Systems Analysis & Design (SAD/SRR) and academic report defects:
- SAD-01: In-Scope items written as human role behavior instead of system capabilities.
- SAD-02: Functional Requirements (FR) missing A/B/C (Acceptance Criteria) structure or In-Scope parity.
- SAD-03: Retired / forbidden terms still lingering anywhere in body, tables, or headers/footers.
"""
from __future__ import annotations

import re
from typing import Any

from ..model import DocumentModel
from .registry import Finding, register_rule

register_rule(
    "SAD-01",
    "SAD",
    "ขอบเขตระบบ (In-Scope) เขียนด้วยภาษาของคนแทนภาษาของระบบ",
    "INFO",
    False,
    "ตรวจรายการในหัวข้อขอบเขตของระบบ (In-Scope) ที่ขึ้นต้นด้วยบทบาทผู้ใช้แทนคำว่า 'ระบบสามารถ...' หรือ 'ระบบรองรับ...'",
)
register_rule(
    "SAD-02",
    "SAD",
    "ความต้องการเชิงหน้าที่ (FR) ขาดโครงสร้าง A/B/C หรือไม่สอดคล้องกับ In-Scope",
    "WARN",
    False,
    "ตรวจว่าตาราง/รายการความต้องการเชิงหน้าที่ (FR-xxx) มีส่วนตรวจสอบความสามารถ (C / เกณฑ์การยอมรับ) ครบถ้วน",
)
register_rule(
    "SAD-03",
    "SAD",
    "พบคำต้องห้ามหรือข้อมูลเก่าที่ตัดออกแล้วหลงเหลือในเอกสาร",
    "WARN",
    False,
    "ตรวจจับคำที่ระบุใน --forbidden-terms หรือ profile.forbidden_terms ข้ามทุกย่อหน้า ตาราง และหัว/ท้ายกระดาษ",
)

HUMAN_ACTOR_START_RE = re.compile(
    r"^(?:\d+[\.\)]\s*|[•\-–]\s*)?(?:เกษตรกร|ผู้ซื้อ|ผู้รับซื้อ|ลูกค้า|เจ้าหน้าที่|พนักงาน|แอดมิน|ผู้ดูแลระบบ|ผู้ใช้งาน|ผู้ใช้|นักศึกษา|อาจารย์)\s*(?:สามารถ|ทำหน้าที่|บันทึก|กรอก|ตรวจ|สั่งซื้อ|ส่ง|ดู|ลงทะเบียน)"
)
SYSTEM_VERB_RE = re.compile(r"(?:ระบบสามารถ|ระบบรองรับ|ระบบจัดเก็บ|ระบบคำนวณ|ระบบแสดง|ระบบแจ้งเตือน|รองรับการ)")
INSCOPE_HDR_RE = re.compile(r"(?:ขอบเขตของระบบ|ขอบเขตการทำงานของระบบ|In[\-\s]?Scope)", re.IGNORECASE)
OUTSCOPE_HDR_RE = re.compile(r"(?:ขอบเขตนอกเหนือระบบ|นอกเหนือขอบเขต|Out[\-\s]?of[\-\s]?Scope|บทที่\s*\d|^\d+\.\d+\s)", re.IGNORECASE)
FR_ID_RE = re.compile(r"\bFR-\d{3}\b")
ABC_C_RE = re.compile(r"(?:\bC\s*[:\.\)]|\(C\)|ส่วน\s*C|เกณฑ์การยอมรับ|Acceptance\s*Criteria|ตรวจสอบความสามารถ)", re.IGNORECASE)


def check(model: DocumentModel, profile: dict[str, Any]) -> list[Finding]:
    findings: list[Finding] = []
    sad_cfg = profile.get("sad_logic", {})
    if sad_cfg.get("disabled", False):
        return findings

    # --- SAD-01: In-Scope items written as human role behavior ---
    in_scope_mode = False
    human_phrased: list[str] = []
    for p in model.paragraphs:
        t = p.text.strip()
        if not t or p.has_field:
            continue
        if INSCOPE_HDR_RE.search(t) and len(t) <= 100 and not OUTSCOPE_HDR_RE.search(t.replace("In-Scope", "")):
            in_scope_mode = True
            continue
        if in_scope_mode:
            if OUTSCOPE_HDR_RE.search(t) and len(t) <= 100:
                in_scope_mode = False
                continue
            if HUMAN_ACTOR_START_RE.match(t) and not SYSTEM_VERB_RE.search(t[:40]):
                human_phrased.append(f"{p.location}('{t[:42]}')")

    if human_phrased:
        findings.append(
            Finding(
                "SAD-01",
                "INFO",
                f"พบรายการใน In-Scope ที่เขียนด้วยบทบาทผู้ใช้แทนภาษาของระบบ {len(human_phrased)} ข้อ (ควรใช้ 'ระบบสามารถ...'): {', '.join(human_phrased[:3])}",
                human_phrased[0].split("(")[0],
                "SAD-01:inscope_human_phrasing",
                False,
            )
        )

    # --- SAD-02: Functional Requirements (FR) missing C / Acceptance Criteria ---
    fr_rows_checked = 0
    fr_missing_c: list[str] = []
    for tbl in model.tables:
        if tbl.depth > 0 or len(tbl.rows) < 2:
            continue
        hdr = " ".join(c.text for c in tbl.rows[0].cells)
        if not ("ความต้องการเชิงหน้าที่" in hdr or "Functional" in hdr):
            continue
        has_c_col = bool(ABC_C_RE.search(hdr))
        for r in tbl.rows[1:]:
            row_txt = " ".join(c.text for c in r.cells)
            m = FR_ID_RE.search(row_txt)
            if not m:
                continue
            fr_rows_checked += 1
            if not has_c_col and not ABC_C_RE.search(row_txt):
                fr_missing_c.append(f"{m.group(0)}({tbl.location})")

    if fr_rows_checked >= 2 and fr_missing_c:
        findings.append(
            Finding(
                "SAD-02",
                "WARN",
                f"พบรายการ FR ที่ไม่พบส่วน C / เกณฑ์การตรวจสอบความสามารถ จำนวน {len(fr_missing_c)}/{fr_rows_checked} ข้อ: {', '.join(fr_missing_c[:5])}",
                fr_missing_c[0],
                "SAD-02:fr_missing_c",
                False,
            )
        )

    # --- SAD-03: Forbidden / Retired Terms Cross-Book Scan ---
    raw_terms = profile.get("forbidden_terms") or sad_cfg.get("forbidden_terms") or []
    terms = [str(x).strip() for x in raw_terms if str(x).strip()]
    if terms:
        hits_by_term: dict[str, list[str]] = {}
        for p in model.all_paragraphs():
            txt = p.text
            if not txt:
                continue
            low = txt.lower()
            for term in terms:
                if term.lower() in low:
                    hits_by_term.setdefault(term, []).append(p.location)
        for term, locs in hits_by_term.items():
            findings.append(
                Finding(
                    "SAD-03",
                    "WARN",
                    f"พบคำต้องห้าม/ข้อมูลเก่า '{term}' หลงเหลืออยู่ {len(locs)} จุด (เช่น {', '.join(locs[:4])})",
                    locs[0],
                    f"SAD-03:forbidden:{term}",
                    False,
                    {"term": term, "count": len(locs), "locations": locs[:10]},
                )
            )

    return findings
