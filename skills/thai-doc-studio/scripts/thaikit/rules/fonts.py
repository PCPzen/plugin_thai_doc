"""Pillar 1 — Typography & Font Rules (`FNT-01..11`)."""
from __future__ import annotations

import re
from collections import Counter
from typing import Any

from ..model import DocumentModel
from .registry import Finding, register_rule

THAI_CHAR_RE = re.compile(r"[\u0E00-\u0E7F]")
LATIN_CHAR_RE = re.compile(r"[A-Za-z0-9]")

register_rule("FNT-01", "FNT", "ฟอนต์ที่มีผลจริงครบทุกสคริปต์", "ERROR", True, "ตรวจฟอนต์ที่ผ่านการสืบทอด style ครบทั้ง ascii/hAnsi/cs ว่าตรงตามที่อนุญาตในโปรไฟล์")
register_rule("FNT-02", "FNT", "ชื่อฟอนต์ตรงตามโปรไฟล์หลัก", "WARN", True, "แยก TH Sarabun New กับ TH SarabunPSK ตามชื่อฟอนต์หลักของโปรไฟล์")
register_rule("FNT-03", "FNT", "ตัวหนา/ตัวเอียงไทยต้องมี bCs/iCs", "ERROR", True, "รันที่มีอักษรไทยและตั้ง w:b/w:i ต้องตั้ง w:bCs/w:iCs คู่กันไม่เช่นนั้นใน Word จะไม่หนาจริง")
register_rule("FNT-04", "FNT", "ขนาด sz/szCs ตรงกันและอยู่ในช่วงโปรไฟล์", "WARN", True, "ตรวจ w:sz == w:szCs และขนาดตัวอักษรอยู่ในชุดที่โปรไฟล์อนุญาต")
register_rule("FNT-05", "FNT", "ฟอนต์ฝังจริงใน PDF (Render Gate)", "ERROR", False, "ตรวจฟอนต์จริงใน PDF ที่เรนเดอร์ด้วย PyMuPDF ว่าไม่ถูกแทนด้วยฟอนต์สำรอง")
register_rule("FNT-06", "FNT", "ภาษาของข้อความไทย (w:lang)", "WARN", True, "รันภาษาไทยควรระบุ w:lang='th-TH' เพื่อการตัดคำและตรวจคำสะกดที่ถูกต้อง")
register_rule("FNT-08", "FNT", "รันแตกเป็นชิ้นเล็กผิดปกติ", "WARN", False, "ตรวจย่อหน้าที่มีรันจำนวนมากผิดปกติจากการคัดลอกวางจนรูปแบบกระจัดกระจาย")
register_rule("FNT-09", "FNT", "สี/ไฮไลต์ในโหมดขาว-ดำ", "WARN", False, "ตรวจสีตัวอักษรหรือไฮไลต์นอกสีดำ (#000000) เมื่อโปรไฟล์กำหนดโหมดขาว-ดำ")
register_rule("FNT-11", "FNT", "ป้องกันอักษรไทยแตกจาก thaiDistribute", "ERROR", True, "ในโปรไฟล์ใบงานห้ามใช้ thaiDistribute เพื่อป้องกันตัวอักษรถ่างบนเครื่องที่ไม่มีฟอนต์")


def check(model: DocumentModel, profile: dict[str, Any]) -> list[Finding]:
    findings: list[Finding] = []
    typo = profile.get("typography", {})
    main_font = typo.get("font_name", "TH Sarabun New")
    allowed_fonts = set(typo.get("allowed_fonts", [main_font]))
    allowed_sizes = set(typo.get("allowed_sizes_pt", [14, 15, 16, 18, 20]))
    monochrome = bool(typo.get("monochrome_only", False))
    allowed_colors = {c.upper() for c in typo.get("allowed_colors", ["000000", "AUTO", ""])}
    require_bcs = bool(typo.get("require_bcs_ics", True))
    require_lang = bool(typo.get("require_lang_th", True))
    forbid_td = bool(typo.get("forbid_thai_distribute", False))

    bad_fonts: Counter[str] = Counter()
    alt_fonts: Counter[str] = Counter()
    bcs_missing_locs: list[str] = []
    sz_mismatch_locs: list[str] = []
    bad_sizes: Counter[float] = Counter()
    missing_lang_cnt = 0
    bad_colors: Counter[str] = Counter()
    fragmented_locs: list[str] = []
    td_locs: list[str] = []

    for p in model.all_paragraphs():
        if not p.text.strip():
            continue
        if forbid_td and p.alignment == "thaiDistribute":
            td_locs.append(p.location)

        non_empty_runs = [r for r in p.runs if r.text.strip()]
        if len(non_empty_runs) >= 15 and len(p.text) < 350:
            fragmented_locs.append(f"{p.location}({len(non_empty_runs)} runs)")

        is_code_para = "code" in (p.style_name or "").lower() or "code" in (p.style_id or "").lower()
        code_fonts = set(typo.get("allowed_code_fonts", ["Courier New", "Consolas", "TH Sarabun New"]))

        for r in non_empty_runs:
            has_thai = bool(THAI_CHAR_RE.search(r.text))
            has_latin = bool(LATIN_CHAR_RE.search(r.text))
            run_allowed = (allowed_fonts | code_fonts) if is_code_para else allowed_fonts

            checked_fonts: list[str] = []
            if has_thai and r.font_cs:
                checked_fonts.append(r.font_cs)
            if has_latin or not has_thai:
                lat_font = r.font_ascii or r.font_hansi or r.font_cs
                if lat_font:
                    checked_fonts.append(lat_font)
            for eff_font in set(checked_fonts):
                if eff_font not in run_allowed:
                    bad_fonts[eff_font] += 1
                elif not is_code_para and eff_font != main_font:
                    alt_fonts[eff_font] += 1

            if require_bcs and has_thai:
                if (r.bold and not r.bold_cs) or (r.italic and not r.italic_cs):
                    if len(bcs_missing_locs) < 20:
                        bcs_missing_locs.append(r.location)

            if r.size_pt is not None and r.size_cs_pt is not None and abs(r.size_pt - r.size_cs_pt) > 0.1:
                if len(sz_mismatch_locs) < 20:
                    sz_mismatch_locs.append(f"{r.location}({r.size_pt}/{r.size_cs_pt})")
            eff_sz = r.size_cs_pt if (has_thai and r.size_cs_pt is not None) else r.size_pt
            if not is_code_para and eff_sz is not None and round(eff_sz) not in allowed_sizes and p.source in {"body", "table"}:
                bad_sizes[eff_sz] += 1

            if require_lang and has_thai:
                lv = (r.lang_val or "").lower()
                lb = (r.lang_bidi or "").lower()
                if "th" not in lv and "th" not in lb:
                    missing_lang_cnt += 1

            if monochrome:
                col = (r.color or "000000").upper()
                if col not in allowed_colors:
                    bad_colors[col] += 1
                if r.highlight:
                    bad_colors[f"highlight:{r.highlight}"] += 1

    if bad_fonts:
        summary = ", ".join(f"{k}({v})" for k, v in bad_fonts.most_common(5))
        findings.append(
            Finding("FNT-01", "ERROR", f"พบฟอนต์นอกเหนือจากที่โปรไฟล์อนุญาต: {summary}", "document", "FNT-01:disallowed_font", True)
        )
    if alt_fonts:
        summary = ", ".join(f"{k}({v})" for k, v in alt_fonts.most_common(3))
        findings.append(
            Finding("FNT-02", "WARN", f"พบฟอนต์ทางเลือกที่ไม่ตรงชื่อหลัก '{main_font}': {summary}", "document", "FNT-02:alt_font", True)
        )
    if bcs_missing_locs:
        findings.append(
            Finding(
                "FNT-03",
                "ERROR",
                f"พบรันภาษาไทยที่ตั้งตัวหนา/เอียงแต่ขาด w:bCs/w:iCs จำนวน {len(bcs_missing_locs)}+ จุด (เช่น {', '.join(bcs_missing_locs[:5])})",
                bcs_missing_locs[0],
                "FNT-03:missing_bcs",
                True,
            )
        )
    if sz_mismatch_locs:
        findings.append(
            Finding(
                "FNT-04",
                "WARN",
                f"พบขนาด w:sz ไม่ตรงกับ w:szCs จำนวน {len(sz_mismatch_locs)}+ จุด (เช่น {', '.join(sz_mismatch_locs[:5])})",
                sz_mismatch_locs[0],
                "FNT-04:sz_mismatch",
                True,
            )
        )
    if bad_sizes:
        summary = ", ".join(f"{k}pt({v})" for k, v in bad_sizes.most_common(5))
        findings.append(
            Finding("FNT-04", "WARN", f"พบขนาดตัวอักษรนอกช่วงที่โปรไฟล์กำหนด ({sorted(allowed_sizes)}): {summary}", "document", "FNT-04:size_range", False)
        )
    if missing_lang_cnt > 0:
        findings.append(
            Finding("FNT-06", "WARN", f"พบรันภาษาไทยที่ไม่ได้ระบุ w:lang='th-TH' จำนวน {missing_lang_cnt} รัน (แนะนำรัน fix เพื่อเติม)", "document", "FNT-06:missing_lang", True)
        )
    if fragmented_locs:
        findings.append(
            Finding("FNT-08", "WARN", f"พบย่อหน้าที่รันแตกเป็นชิ้นเล็กมากผิดปกติ {len(fragmented_locs)} แห่ง: {', '.join(fragmented_locs[:5])}", fragmented_locs[0], "FNT-08:fragmented_runs", False)
        )
    if bad_colors:
        summary = ", ".join(f"#{k}({v})" for k, v in bad_colors.most_common(5))
        findings.append(
            Finding("FNT-09", "WARN", f"โปรไฟล์กำหนดโหมดขาว-ดำ แต่พบสี/ไฮไลต์อื่น: {summary}", "document", "FNT-09:non_monochrome", False)
        )
    if td_locs:
        findings.append(
            Finding("FNT-11", "ERROR", f"โปรไฟล์ใบงานห้ามใช้ thaiDistribute (เสี่ยงอักษรไทยแตก) แต่พบ {len(td_locs)} ย่อหน้า (เช่น {', '.join(td_locs[:5])})", td_locs[0], "FNT-11:thai_distribute", True)
        )
    return findings
