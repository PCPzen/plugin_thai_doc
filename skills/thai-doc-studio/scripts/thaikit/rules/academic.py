"""Academic Logic & Requirements Traceability Rules (`ACA-01` .. `ACA-03`)."""
from __future__ import annotations

import re
from typing import Any

from ..model import DocumentModel
from .registry import Finding, register_rule

register_rule(
    "ACA-01",
    "ACA",
    "ความสอดคล้องของ Functional Requirements (In-Scope & โครงสร้าง A/B/C)",
    "WARN",
    False,
    "ตรวจจับฟังก์ชัน Won't / นอกขอบเขต ที่หลุดเข้ามาในตาราง Functional Requirements และตรวจความครบถ้วนของโครงสร้าง A / B / C",
)
register_rule(
    "ACA-02",
    "ACA",
    "ภาษาเขียนขอบเขตระบบ (In-Scope) ควรใช้ภาษาฟังก์ชันของระบบ",
    "INFO",
    False,
    "เตือนเมื่อหัวข้อ In-Scope เขียนแยกตามชื่อตำแหน่งผู้ใช้งานแทนที่จะเขียนด้วยคำกริยาที่เป็นฟังก์ชันการทำงานของระบบ",
)
register_rule(
    "ACA-03",
    "ACA",
    "ความสอดคล้องของผลรวมจำนวนกลุ่มตัวอย่าง",
    "WARN",
    False,
    "ตรวจสอบผลรวมจำนวนกลุ่มตัวอย่างที่จำแนกย่อย (เช่น 12 + 7 + 12) ว่าตรงกับยอดรวมที่ระบุไว้หรือไม่",
)

FR_ID_RE = re.compile(r"^FR-\d+", re.IGNORECASE)
OUT_OF_SCOPE_IN_FR_RE = re.compile(r"(won't|นอกขอบเขต|ไม่รวมในระยะแรก)", re.IGNORECASE)
ROLE_BULLET_RE = re.compile(
    r"^\d+\.\s*(เกษตรกร|เจ้าหน้าที่|พนักงาน|ผู้ซื้อ|ผู้รับซื้อ|แอดมิน|ผู้ดูแล|ลูกค้า|สมาชิก|นักเรียน|นักศึกษา|อาจารย์)"
)
TOTAL_N_RE = re.compile(r"รวม(?:ทั้งสิ้น)?\s*(\d+)\s*(?:ราย|ชุด|คน)")
GROUP_ITEM_RE = re.compile(r"(?:เกษตรกร|เจ้าหน้าที่|ผู้ซื้อ|ผู้รับซื้อ|แอดมิน|กลุ่มที่\s*\d+)[^\d\n]{0,25}?(\d+)\s*(?:ราย|ชุด|คน)")


def check(model: DocumentModel, profile: dict[str, Any]) -> list[Finding]:
    findings: list[Finding] = []
    aca_cfg = profile.get("academic", {})
    if aca_cfg.get("disabled", False):
        return findings

    # --- ACA-01: Check FR tables for Out-of-Scope leakage & A/B/C structure ---
    wont_fr_rows: list[str] = []
    missing_abc_rows: list[str] = []
    for tbl in model.tables:
        if tbl.depth > 0 or len(tbl.rows) < 2:
            continue
        hdr = " ".join(c.text for c in tbl.rows[0].cells)
        if "ความต้องการเชิงหน้าที่" not in hdr and "Functional" not in hdr:
            continue
        for row in tbl.rows[1:]:
            if len(row.cells) < 2:
                continue
            c0 = row.cells[0].text.strip()
            if not FR_ID_RE.match(c0):
                continue
            row_all = " ".join(c.text for c in row.cells)
            if OUT_OF_SCOPE_IN_FR_RE.search(row_all):
                wont_fr_rows.append(c0.splitlines()[0])
            desc = row.cells[1].text
            has_a = bool(re.search(r"\b[Aa]\.\s", desc))
            has_b = bool(re.search(r"\b[Bb]\.\s", desc))
            has_c = bool(re.search(r"\b[Cc]\.\s", desc))
            if not (has_a and has_b and has_c):
                missing_abc_rows.append(c0.splitlines()[0])

    if wont_fr_rows:
        findings.append(
            Finding(
                "ACA-01",
                "WARN",
                f"พบรายการนอกขอบเขต (Won't / Out of Scope) อยู่ในตาราง Functional Requirements: {', '.join(wont_fr_rows)} — ควรย้ายไปไว้ในหัวข้อ Out of Scope เพื่อให้ FR ล้อตรงกับ In-Scope 100%",
                wont_fr_rows[0],
                "ACA-01:fr_out_of_scope_leak",
                False,
            )
        )
    if missing_abc_rows:
        sev = "WARN" if aca_cfg.get("require_fr_abc", False) else "INFO"
        findings.append(
            Finding(
                "ACA-01",
                sev,
                f"รายการ Functional Requirements ยังไม่ครบโครงสร้าง A / B / C จำนวน {len(missing_abc_rows)} ข้อ: {', '.join(missing_abc_rows[:6])}",
                missing_abc_rows[0],
                "ACA-01:fr_missing_abc",
                False,
            )
        )

    # --- ACA-02: In-Scope system-language lint ---
    in_scope_active = False
    role_style_items: list[str] = []
    for p in model.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        if ("ขอบเขต" in t and ("ระบบ" in t or "In-Scope" in t)) and len(t) < 80:
            if "นอกเหนือ" in t or "Out of Scope" in t:
                in_scope_active = False
            else:
                in_scope_active = True
            continue
        if in_scope_active:
            if re.match(r"^(1\.\d|บทที่\s+\d|ขอบเขตนอกเหนือ)", t) or "Out of Scope" in t:
                in_scope_active = False
                continue
            if ROLE_BULLET_RE.match(t):
                role_style_items.append(f"{p.location} ('{t[:30]}')")

    if role_style_items:
        sev = "WARN" if aca_cfg.get("strict_system_scope", False) else "INFO"
        findings.append(
            Finding(
                "ACA-02",
                sev,
                f"หัวข้อ In-Scope เขียนขึ้นต้นด้วยตำแหน่งผู้ใช้งาน ({len(role_style_items)} ข้อ เช่น {', '.join(role_style_items[:3])}) — ควรใช้ภาษาฟังก์ชันของระบบ ('ระบบสามารถ...')",
                role_style_items[0].split(" ")[0],
                "ACA-02:in_scope_human_role",
                False,
            )
        )

    # --- ACA-03: Sample-size sum consistency check ---
    for p in model.paragraphs:
        t = p.text.strip()
        if len(t) < 20:
            continue
        m_tot = TOTAL_N_RE.search(t)
        if not m_tot:
            continue
        declared = int(m_tot.group(1))
        nums = [int(x) for x in GROUP_ITEM_RE.findall(t)]
        if len(nums) >= 2:
            s = sum(nums)
            if s != declared:
                findings.append(
                    Finding(
                        "ACA-03",
                        "WARN",
                        f"ผลรวมกลุ่มตัวอย่างไม่ตรงกันที่ {p.location}: แยกกลุ่มรวมได้ {s} ({'+'.join(map(str, nums))}) แต่ระบุยอดรวม {declared}",
                        p.location,
                        "ACA-03:sample_sum_mismatch",
                        False,
                    )
                )

    return findings
