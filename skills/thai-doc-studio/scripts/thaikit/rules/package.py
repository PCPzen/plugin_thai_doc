"""Gate G5 — Package Hygiene & Fact-Placeholder Rules (`PKG-01..05`)."""
from __future__ import annotations

import re
from typing import Any

from ..model import DocumentModel
from .registry import Finding, register_rule

PLACEHOLDER_RE = re.compile(r"(\[ต้องการข้อมูล[^\]]*\]|\[TODO[^\]]*\]|\[TBD[^\]]*\]|TODO:|FIXME:)", re.IGNORECASE)

register_rule("PKG-01", "PKG", "ความสะอาด Metadata (ชื่อผู้แต่ง/ชื่อเครื่อง)", "WARN", True, "ตรวจ creator/lastModifiedBy ไม่ให้ติดชื่อผู้ใช้เริ่มต้นหรือชื่อคนอื่นจากเทมเพลต")
register_rule("PKG-02", "PKG", "ไม่มีคอมเมนต์ตกค้าง", "ERROR", False, "เอกสารที่จะส่งต้องไม่มีคอมเมนต์ตรวจสอบค้างอยู่ในไฟล์")
register_rule("PKG-03", "PKG", "ไม่มี Tracked Changes ค้าง", "ERROR", False, "ต้องยอมรับ/ปฏิเสธการแก้ไข (w:ins / w:del) ให้เรียบร้อยก่อนส่ง")
register_rule("PKG-04", "PKG", "ไม่มีข้อความซ่อน (w:vanish)", "ERROR", False, "ตรวจจับข้อความที่ถูกซ่อนด้วย w:vanish ซึ่งอาจมีข้อมูลหลงเหลือโดยไม่รู้ตัว")
register_rule("PKG-05", "PKG", "ไม่มี Placeholder ข้อมูลค้าง", "ERROR", False, "ตรวจจับ [ต้องการข้อมูล: ...] หรือ TODO/TBD ที่ยังไม่ได้เติมให้ครบก่อนส่ง")


def check(model: DocumentModel, profile: dict[str, Any]) -> list[Finding]:
    findings: list[Finding] = []
    pkg_cfg = profile.get("package", {})
    forbid_authors = {a.lower() for a in pkg_cfg.get("forbid_default_authors", ["user", "administrator", "owner", "windows 11", "admin"])}

    # PKG-01: Metadata check
    for key in ("creator", "lastModifiedBy"):
        val = (model.metadata.get(key) or "").strip()
        if val and val.lower() in forbid_authors:
            findings.append(
                Finding("PKG-01", "WARN", f"Metadata '{key}' มีค่าเริ่มต้นของเครื่อง ('{val}') ควรล้างหรือระบุชื่อผู้จัดทำ/กลุ่มให้ถูกต้อง", "docProps/core.xml", "PKG-01:default_metadata", True)
            )

    # PKG-02: Comments
    if pkg_cfg.get("forbid_comments", True) and model.comments:
        authors = sorted({c.get("author") or "unknown" for c in model.comments})
        findings.append(
            Finding("PKG-02", "ERROR", f"พบคอมเมนต์ค้างในเอกสารจำนวน {len(model.comments)} รายการ (ผู้เขียน: {', '.join(authors)})", "word/comments.xml", "PKG-02:comments", False)
        )

    # PKG-03: Tracked changes
    if pkg_cfg.get("forbid_tracked_changes", True) and model.tracked_changes:
        findings.append(
            Finding("PKG-03", "ERROR", f"พบ Tracked Changes ค้างอยู่จำนวน {len(model.tracked_changes)} รายการ (ins={model.coverage.tracked_insertions}, del={model.coverage.tracked_deletions})", "word/document.xml", "PKG-03:tracked_changes", False)
        )

    # PKG-04: Hidden text
    if pkg_cfg.get("forbid_hidden_text", True) and model.hidden_texts:
        sample = model.hidden_texts[0]["location"]
        findings.append(
            Finding("PKG-04", "ERROR", f"พบข้อความซ่อน (w:vanish) จำนวน {len(model.hidden_texts)} จุด (เช่น {sample})", sample, "PKG-04:hidden_text", False)
        )

    # PKG-05: Unresolved placeholders
    if pkg_cfg.get("forbid_placeholders", True):
        hits: list[str] = []
        for p in model.all_paragraphs():
            for m in PLACEHOLDER_RE.finditer(p.text):
                hits.append(f"{p.location}:{m.group(1)[:40]}")
        if hits:
            findings.append(
                Finding("PKG-05", "ERROR", f"พบข้อความรอเติมข้อมูล (Placeholder) ค้างอยู่ {len(hits)} จุด: {', '.join(hits[:5])}", hits[0].split(":")[0], "PKG-05:placeholders", False)
            )

    return findings
