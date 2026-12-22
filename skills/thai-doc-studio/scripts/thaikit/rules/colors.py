"""Pure Black & White Academic Print Rules (`CLR-01`)."""
from __future__ import annotations

from typing import Any

from ..model import DocumentModel
from .registry import Finding, register_rule

register_rule(
    "CLR-01",
    "CLR",
    "สีข้อความหรือสีพื้นหลังตารางไม่ใช่ขาว-ดำ",
    "INFO",
    True,
    "ตรวจจับข้อความที่ไม่ใช่สีดำ (#000000) และสีพื้นหลังเซลล์ตารางที่มีสี (ไม่เป็นโทนขาว-เทา) สำหรับเอกสารวิชาการขาว-ดำ — แก้ได้ด้วย thaikit fix --bw",
)


def is_grayscale_hex(val: str | None) -> bool:
    if not val:
        return True
    v = val.strip().upper().lstrip("#")
    if v in ("", "AUTO", "NONE", "TRANSPARENT"):
        return True
    if len(v) == 6 and all(c in "0123456789ABCDEF" for c in v):
        return v[0:2] == v[2:4] == v[4:6]
    return False


def check(model: DocumentModel, profile: dict[str, Any]) -> list[Finding]:
    findings: list[Finding] = []
    typo = profile.get("typography", {})
    require_bw = bool(typo.get("require_bw", False))

    colored_runs: list[str] = []
    for p in model.all_paragraphs():
        for r in p.runs:
            if not r.text.strip():
                continue
            if r.color and r.color.strip().upper() not in ("", "AUTO", "000000"):
                if not is_grayscale_hex(r.color):
                    colored_runs.append(f"{r.location}(#{r.color})")

    colored_cells: list[str] = []
    for tbl in model.tables:
        for row in tbl.rows:
            for cell in row.cells:
                if cell.shading and not is_grayscale_hex(cell.shading):
                    colored_cells.append(f"{tbl.location}.r{row.row_idx+1}c{cell.col_idx+1}(#{cell.shading})")

    if colored_runs or colored_cells:
        sev = "WARN" if require_bw else "INFO"
        parts = []
        if colored_runs:
            parts.append(f"ข้อความสี {len(colored_runs)} จุด (เช่น {', '.join(colored_runs[:3])})")
        if colored_cells:
            parts.append(f"พื้นหลังเซลล์สี {len(colored_cells)} เซลล์ (เช่น {', '.join(colored_cells[:3])})")
        findings.append(
            Finding(
                "CLR-01",
                sev,
                f"พบการใช้สีในเอกสาร: {' และ '.join(parts)} — แปลงเป็นขาว-ดำล้วนได้ด้วย thaikit fix --bw",
                colored_runs[0].split("(")[0] if colored_runs else colored_cells[0].split("(")[0],
                "CLR-01:non_bw_color",
                True,
                {"colored_runs": len(colored_runs), "colored_cells": len(colored_cells)},
            )
        )
    return findings
