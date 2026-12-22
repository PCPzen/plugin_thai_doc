"""Cross-Book Consistency & Entity Traceability Rules (`XREF-01` .. `XREF-03`)."""
from __future__ import annotations

import re
from collections import defaultdict
from typing import Any

from ..model import DocumentModel
from .registry import Finding, register_rule

register_rule(
    "XREF-01",
    "XREF",
    "รหัส FR/NFR ไม่สอดคล้องกันข้ามบท",
    "WARN",
    False,
    "ตรวจจับรหัส FR-xxx หรือ NFR-xxx ที่ถูกอ้างถึงในบทอื่น แต่ไม่มีนิยามอยู่ในตารางความต้องการหลัก (บทที่ 4)",
)
register_rule(
    "XREF-02",
    "XREF",
    "จำนวนบทบาทหรือจำนวนเอกสารขัดแย้งกันข้ามส่วน",
    "INFO",
    False,
    "ตรวจจับความขัดแย้งของจำนวนกลุ่มบทบาท (เช่น 4 บทบาท vs 5 บทบาท) หรือจำนวนเอกสารที่ศึกษาข้ามบทกับภาคผนวก/ใบงาน",
)
register_rule(
    "XREF-03",
    "XREF",
    "คำอ้างอิงเลขภาพ/ตารางไม่ตรงกับภาพหรือตารางที่อยู่ถัดไป",
    "WARN",
    False,
    "ตรวจจับข้อความ 'ดังแสดงในภาพที่ X.Y' หรือ 'ดังตารางที่ X.Y' ที่อ้างเลขไม่ตรงกับคำบรรยายภาพ/ตารางที่ปรากฏถัดลงมาทันที",
)

FR_RE = re.compile(r"\b(FR-\d{3})\b")
NFR_RE = re.compile(r"\b(NFR-\d{3})\b")
ROLE_CNT_RE = re.compile(r"\b([2-9])\s*(?:บทบาท|กลุ่มบทบาท|ฝ่าย)\b")
DOC_CNT_RE = re.compile(r"เอกสาร[^\d\n]{0,20}?([1-9])\s*(?:ฉบับ|รายการ)")
FIG_REF_RE = re.compile(r"(?:ดังแสดงใน|ดูใน|ตาม)(ภาพที่\s+[ก-ฮ0-9]+(?:[.\-][0-9]+)?)")
FIG_CAP_RE = re.compile(r"^(ภาพที่\s+[ก-ฮ0-9]+(?:[.\-][0-9]+)?)\b")


def check(model: DocumentModel, profile: dict[str, Any]) -> list[Finding]:
    findings: list[Finding] = []
    xref_cfg = profile.get("consistency", {})
    if xref_cfg.get("disabled", False):
        return findings

    # --- XREF-01: FR / NFR IDs defined in requirements tables vs mentioned elsewhere ---
    defined_fr: set[str] = set()
    defined_nfr: set[str] = set()
    for tbl in model.tables:
        if tbl.depth > 0 or len(tbl.rows) < 2:
            continue
        hdr = " ".join(c.text for c in tbl.rows[0].cells)
        if "ความต้องการเชิงหน้าที่" in hdr or "Functional" in hdr:
            for r in tbl.rows[1:]:
                if r.cells:
                    m = FR_RE.search(r.cells[0].text)
                    if m:
                        defined_fr.add(m.group(1))
        if "ความต้องการที่ไม่เชิงหน้าที่" in hdr or "Non-Functional" in hdr:
            for r in tbl.rows[1:]:
                if r.cells:
                    m = NFR_RE.search(r.cells[0].text)
                    if m:
                        defined_nfr.add(m.group(1))

    if defined_fr:
        phantom_fr: dict[str, list[str]] = defaultdict(list)
        for p in model.all_paragraphs():
            for m in FR_RE.finditer(p.text):
                fid = m.group(1)
                if fid not in defined_fr:
                    phantom_fr[fid].append(p.location)
        if phantom_fr:
            summary = ", ".join(f"{k} ({locs[0]})" for k, locs in sorted(phantom_fr.items())[:5])
            findings.append(
                Finding(
                    "XREF-01",
                    "WARN",
                    f"พบรหัส FR ที่ถูกอ้างถึงแต่ไม่มีในตารางความต้องการหลัก: {summary}",
                    next(iter(phantom_fr.values()))[0],
                    "XREF-01:phantom_fr",
                    False,
                    {"phantom_fr": dict(phantom_fr)},
                )
            )

    if defined_nfr:
        phantom_nfr: dict[str, list[str]] = defaultdict(list)
        for p in model.all_paragraphs():
            for m in NFR_RE.finditer(p.text):
                nid = m.group(1)
                if nid not in defined_nfr:
                    phantom_nfr[nid].append(p.location)
        if phantom_nfr:
            summary = ", ".join(f"{k} ({locs[0]})" for k, locs in sorted(phantom_nfr.items())[:5])
            findings.append(
                Finding(
                    "XREF-01",
                    "WARN",
                    f"พบรหัส NFR ที่ถูกอ้างถึงแต่ไม่มีในตารางความต้องการหลัก: {summary}",
                    next(iter(phantom_nfr.values()))[0],
                    "XREF-01:phantom_nfr",
                    False,
                )
            )

    # --- XREF-02: Role count & studied document count drift ---
    doc_counts: dict[str, list[str]] = defaultdict(list)
    for p in model.paragraphs:
        if p.has_field:
            continue
        for m in DOC_CNT_RE.finditer(p.text):
            doc_counts[m.group(1)].append(p.location)
    if len(doc_counts) > 1:
        detail = ", ".join(f"{k} ฉบับ/รายการ ({len(v)} จุด)" for k, v in sorted(doc_counts.items()))
        findings.append(
            Finding(
                "XREF-02",
                "INFO",
                f"พบจำนวนเอกสารที่ศึกษาระบุไม่ตรงกันข้ามส่วนของเอกสาร: {detail}",
                next(iter(doc_counts.values()))[0],
                "XREF-02:doc_count_drift",
                False,
            )
        )

    # --- XREF-03: In-text 'ดังแสดงในภาพที่ X.Y' vs immediately following caption ---
    paras = model.paragraphs
    bad_fig_refs: list[str] = []
    for i, p in enumerate(paras):
        if p.has_field:
            continue
        m_ref = FIG_REF_RE.search(p.text)
        if not m_ref:
            continue
        ref_id = re.sub(r"\s+", " ", m_ref.group(1)).strip()
        # Look ahead up to 3 paragraphs for the next figure caption
        for j in range(i + 1, min(i + 4, len(paras))):
            m_cap = FIG_CAP_RE.match(paras[j].text.strip())
            if m_cap:
                cap_id = re.sub(r"\s+", " ", m_cap.group(1)).strip()
                if cap_id != ref_id:
                    bad_fig_refs.append(f"{p.location} อ้าง '{ref_id}' แต่ภาพถัดไปคือ '{cap_id}'")
                break

    if bad_fig_refs:
        findings.append(
            Finding(
                "XREF-03",
                "WARN",
                f"พบคำอ้างอิงเลขภาพไม่ตรงกับคำบรรยายภาพถัดไป {len(bad_fig_refs)} จุด: {'; '.join(bad_fig_refs[:3])}",
                bad_fig_refs[0].split(" ")[0],
                "XREF-03:figure_ref_mismatch",
                False,
            )
        )

    return findings
