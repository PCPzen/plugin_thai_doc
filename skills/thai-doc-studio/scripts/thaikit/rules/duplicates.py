"""Duplicate & Redundancy Detection Rules (`DUP-01` .. `DUP-04`)."""
from __future__ import annotations

import re
from collections import defaultdict
from typing import Any

from ..model import DocumentModel
from .registry import Finding, register_rule

register_rule(
    "DUP-01",
    "DUP",
    "หัวข้อหรือย่อหน้าซ้ำซ้อน / ตารางแตกคั่นด้วยหัวข้อซ้ำ",
    "WARN",
    True,
    "ตรวจจับหัวข้อหรือย่อหน้าที่ซ้ำติดกัน รวมถึงตารางที่ถูกแบ่งด้วยหัวข้อเดิมซ้ำโดยไม่มีคำว่า (ต่อ) — แก้ได้ด้วย thaikit fix --merge-split-tables",
)
register_rule(
    "DUP-02",
    "DUP",
    "เลขภาพหรือเลขตารางซ้ำกัน",
    "WARN",
    False,
    "ตรวจจับคำบรรยาย 'ภาพที่ X.Y' หรือ 'ตารางที่ X.Y' ที่มีหมายเลขซ้ำกันในเอกสาร",
)
register_rule(
    "DUP-03",
    "DUP",
    "แถวข้อมูลซ้ำภายในตารางเดียวกัน",
    "WARN",
    False,
    "ตรวจจับแถวข้อมูลที่มีเนื้อหาซ้ำกันทุกคอลัมน์ภายในตารางเดียวกัน",
)
register_rule(
    "DUP-04",
    "DUP",
    "ย่อหน้าเนื้อหาคล้ายกันมากผิดปกติ (Near-Duplicate / AI Boilerplate)",
    "INFO",
    False,
    "ตรวจจับย่อหน้าบรรยายที่มีความคล้ายคลึงของข้อความสูงมาก (≥ 82%) เพื่อป้องกันข้อความซ้ำซากข้ามหัวข้อ",
)

CAPTION_RE = re.compile(r"^(ภาพที่|ตารางที่|แผนภาพที่)\s+([ก-ฮ0-9]+(?:[.\-][0-9]+)?)\b")
WS_RE = re.compile(r"\s+")
# Standard worksheet header prefixes that legitimately repeat across merged worksheets
WORKSHEET_HEADER_PREFIXES = (
    "รายวิชา",
    "รหัสวิชา",
    "ชื่อ-นามสกุล",
    "ชื่อ - นามสกุล",
    "ผู้จัดทำ",
    "ใบงานที่",
    "หมายเหตุ",
    "ภาคผนวก",
)


def _norm(text: str) -> str:
    return WS_RE.sub(" ", text).strip()


def _shingles(text: str, k: int = 4) -> set[str]:
    compact = WS_RE.sub("", text.lower())
    if len(compact) < k:
        return {compact} if compact else set()
    return {compact[i : i + k] for i in range(len(compact) - k + 1)}


def check(model: DocumentModel, profile: dict[str, Any]) -> list[Finding]:
    findings: list[Finding] = []
    dup_cfg = profile.get("duplicates", {})
    if dup_cfg.get("disabled", False):
        return findings

    # --- DUP-01: Adjacent identical paragraphs & split-table repeated headings ---
    adj_dups: list[str] = []
    prev_norm = ""
    for p in model.paragraphs:
        if p.has_special_content or p.has_field:
            prev_norm = ""
            continue
        t = _norm(p.text)
        if not t or len(t) < 8:
            continue
        if "(ต่อ)" in t or any(t.startswith(pref) for pref in WORKSHEET_HEADER_PREFIXES):
            prev_norm = t
            continue
        if t == prev_norm:
            adj_dups.append(f"{p.location} ('{t[:40]}')")
        prev_norm = t

    # Check consecutive tables having the exact same preceding heading (without '(ต่อ)')
    split_tbl_dups: list[str] = []
    for i in range(1, len(model.tables)):
        t_prev = model.tables[i - 1]
        t_cur = model.tables[i]
        if t_prev.depth != 0 or t_cur.depth != 0:
            continue
        h1 = _norm(t_prev.preceding_paragraph_text)
        h2 = _norm(t_cur.preceding_paragraph_text)
        if (
            h1
            and h1 == h2
            and len(h1) >= 8
            and "(ต่อ)" not in h2
            and not any(h2.startswith(pref) for pref in WORKSHEET_HEADER_PREFIXES)
        ):
            split_tbl_dups.append(f"{t_cur.location} ('{h2[:40]}')")

    all_dup01 = adj_dups + split_tbl_dups
    if all_dup01:
        findings.append(
            Finding(
                "DUP-01",
                "WARN",
                f"พบหัวข้อ/ย่อหน้าซ้ำติดกันหรือตารางแตกคั่นด้วยหัวข้อซ้ำจำนวน {len(all_dup01)} จุด (เช่น {', '.join(all_dup01[:4])})",
                all_dup01[0].split(" ")[0],
                "DUP-01:duplicate_heading",
                True,
                {"samples": all_dup01[:10]},
            )
        )

    # --- DUP-02: Duplicate figure / table caption numbers ---
    seen_captions: dict[str, list[str]] = defaultdict(list)
    for p in model.paragraphs:
        # Skip TOC / LOF / LOT style entries
        sname = (p.style_name or "").lower()
        if "toc" in sname or "table of" in sname:
            continue
        t = _norm(p.text)
        if not t or "(ต่อ)" in t:
            continue
        m = CAPTION_RE.match(t)
        if m:
            # Skip TOC-like trailing page numbers (e.g. "ภาพที่ 2.1 ... 12")
            if re.search(r"\d+$", t) and p.has_field:
                continue
            key = f"{m.group(1)} {m.group(2)}"
            seen_captions[key].append(p.location)

    dup_caps = [f"{k} ({', '.join(locs)})" for k, locs in seen_captions.items() if len(locs) > 1]
    if dup_caps:
        findings.append(
            Finding(
                "DUP-02",
                "WARN",
                f"พบหมายเลขภาพ/ตารางซ้ำกันจำนวน {len(dup_caps)} รายการ: {', '.join(dup_caps[:5])}",
                dup_caps[0],
                "DUP-02:duplicate_caption",
                False,
                {"duplicates": dup_caps[:10]},
            )
        )

    # --- DUP-03: Duplicate non-empty data rows within the same table ---
    dup_rows_found: list[str] = []
    for tbl in model.tables:
        if tbl.depth > 0 or len(tbl.rows) < 3:
            continue
        seen_row_texts: set[str] = set()
        for r in tbl.rows[1:]:  # skip header row
            row_txt = _norm(" | ".join(c.text for c in r.cells))
            if len(row_txt) < 25:
                continue
            if row_txt in seen_row_texts:
                dup_rows_found.append(f"{tbl.location}.row{r.row_idx + 1} ('{row_txt[:35]}')")
            else:
                seen_row_texts.add(row_txt)

    if dup_rows_found:
        findings.append(
            Finding(
                "DUP-03",
                "WARN",
                f"พบแถวข้อมูลซ้ำภายในตารางเดียวกันจำนวน {len(dup_rows_found)} แถว (เช่น {', '.join(dup_rows_found[:4])})",
                dup_rows_found[0].split(" ")[0],
                "DUP-03:duplicate_table_row",
                False,
                {"samples": dup_rows_found[:10]},
            )
        )

    # --- DUP-04: Near-duplicate prose paragraphs (Jaccard >= 0.82 on 4-grams) ---
    min_len = int(dup_cfg.get("near_dup_min_chars", 140))
    threshold = float(dup_cfg.get("near_dup_threshold", 0.82))
    prose_items: list[tuple[str, str, set[str]]] = []
    for p in model.paragraphs:
        t = _norm(p.text)
        if len(t) >= min_len and not p.has_field:
            prose_items.append((p.location, t, _shingles(t, 4)))

    near_dups: list[str] = []
    # Cap pairwise check to first 250 long paragraphs for O(1) speed on huge books
    pool = prose_items[:250]
    for i in range(len(pool)):
        loc_a, txt_a, sh_a = pool[i]
        if not sh_a:
            continue
        for j in range(i + 1, len(pool)):
            loc_b, _, sh_b = pool[j]
            # Fast length-ratio pre-filter
            la, lb = len(sh_a), len(sh_b)
            if min(la, lb) / max(la, lb) < threshold:
                continue
            inter = len(sh_a & sh_b)
            union = la + lb - inter
            if union > 0 and (inter / union) >= threshold:
                near_dups.append(f"{loc_a}≈{loc_b} ({inter/union*100:.0f}%)")
                if len(near_dups) >= 5:
                    break
        if len(near_dups) >= 5:
            break

    if near_dups:
        findings.append(
            Finding(
                "DUP-04",
                "INFO",
                f"พบย่อหน้าที่มีเนื้อหาซ้ำคล้ายกันมากผิดปกติ ({len(near_dups)} คู่): {', '.join(near_dups[:4])}",
                near_dups[0].split("≈")[0],
                "DUP-04:near_duplicate_prose",
                False,
                {"pairs": near_dups},
            )
        )

    return findings
