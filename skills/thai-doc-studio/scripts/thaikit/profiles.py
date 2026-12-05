"""YAML profile loader and interactive Profile Learner (`thaikit profile`)."""
from __future__ import annotations

from collections import Counter
from pathlib import Path
from typing import Any

import yaml
from docx import Document
from docx.oxml.ns import qn

PROFILES_DIR = Path(__file__).resolve().parents[2] / "profiles"


def list_profiles() -> list[str]:
    if not PROFILES_DIR.exists():
        return []
    return sorted(p.stem for p in PROFILES_DIR.glob("*.yaml"))


def load_profile(name_or_path: str, strictness: str | None = None) -> dict[str, Any]:
    p = Path(name_or_path)
    if p.exists() and p.is_file():
        path = p
    else:
        cand = PROFILES_DIR / f"{name_or_path}.yaml"
        if not cand.exists():
            avail = ", ".join(list_profiles())
            raise FileNotFoundError(f"Profile '{name_or_path}' not found. Available: {avail}")
        path = cand
    with path.open("r", encoding="utf-8") as fh:
        data = yaml.safe_load(fh) or {}
    if strictness:
        data["strictness"] = strictness
    data.setdefault("name", path.stem)
    data.setdefault("strictness", "standard")
    data["_source_path"] = str(path)
    return data


def _twips_to_cm(val: str | int | None) -> float | None:
    if val is None:
        return None
    try:
        return round(int(val) / 567.0, 2)
    except (TypeError, ValueError):
        return None


def learn_profile_from_docx(docx_path: str | Path, profile_name: str = "custom-teacher") -> dict[str, Any]:
    """Extract margins, page size, fonts, sizes, alignment, and structure from a lecturer template."""
    doc = Document(str(docx_path))
    if doc.sections:
        sec = doc.sections[0]
        w_cm = round(sec.page_width.cm, 2) if sec.page_width else 21.0
        h_cm = round(sec.page_height.cm, 2) if sec.page_height else 29.7
        m_top = round(sec.top_margin.cm, 2) if sec.top_margin else 2.54
        m_bot = round(sec.bottom_margin.cm, 2) if sec.bottom_margin else 2.54
        m_left = round(sec.left_margin.cm, 2) if sec.left_margin else 2.54
        m_right = round(sec.right_margin.cm, 2) if sec.right_margin else 2.54
    else:
        w_cm, h_cm, m_top, m_bot, m_left, m_right = 21.0, 29.7, 2.54, 2.54, 2.54, 2.54

    fonts: Counter[str] = Counter()
    body_sizes: Counter[float] = Counter()
    heading_sizes: Counter[float] = Counter()
    table_sizes: Counter[float] = Counter()
    aligns: Counter[str] = Counter()
    colors: Counter[str] = Counter()

    def _read_rpr(el):
        rpr = el.find(qn("w:rPr"))
        if rpr is None:
            return None, None, None
        rf = rpr.find(qn("w:rFonts"))
        fname = None
        if rf is not None:
            fname = rf.get(qn("w:cs")) or rf.get(qn("w:ascii")) or rf.get(qn("w:hAnsi"))
        sz_el = rpr.find(qn("w:szCs"))
        if sz_el is None:
            sz_el = rpr.find(qn("w:sz"))
        sz = round(int(sz_el.get(qn("w:val"))) / 2.0, 1) if sz_el is not None and sz_el.get(qn("w:val")) else None
        col_el = rpr.find(qn("w:color"))
        col = col_el.get(qn("w:val")) if col_el is not None else None
        return fname, sz, col

    # Check docDefaults
    styles_el = doc.styles.element
    dd = styles_el.find(f".//{qn('w:rPrDefault')}")
    default_font, default_sz = None, None
    if dd is not None:
        df, ds, _ = _read_rpr(dd)
        default_font, default_sz = df, ds

    for p in doc.paragraphs:
        txt = p.text.strip()
        if not txt:
            continue
        sname = (p.style.name if p.style else "") or ""
        is_h = "heading" in sname.lower() or "title" in sname.lower()
        ppr = p._p.find(qn("w:pPr"))
        if ppr is not None:
            jc = ppr.find(qn("w:jc"))
            if jc is not None and jc.get(qn("w:val")) and not is_h:
                aligns[jc.get(qn("w:val"))] += 1
        for r in p.runs:
            if not r.text.strip():
                continue
            fn, sz, col = _read_rpr(r._r)
            if fn:
                fonts[fn] += len(r.text)
            if col:
                colors[col.upper()] += 1
            if sz:
                if is_h:
                    heading_sizes[sz] += 1
                else:
                    body_sizes[sz] += 1

    for tbl in doc.tables:
        for tc in tbl._tbl.findall(f".//{qn('w:tc')}"):
            for r in tc.findall(f".//{qn('w:r')}"):
                fn, sz, _ = _read_rpr(r)
                if fn:
                    fonts[fn] += 1
                if sz:
                    table_sizes[sz] += 1

    main_font = (fonts.most_common(1)[0][0] if fonts else default_font) or "TH Sarabun New"
    body_pt = (body_sizes.most_common(1)[0][0] if body_sizes else default_sz) or 16
    heading_pt = (heading_sizes.most_common(1)[0][0] if heading_sizes else body_pt + 2)
    table_pt = (table_sizes.most_common(1)[0][0] if table_sizes else max(14, body_pt - 1))
    body_align = aligns.most_common(1)[0][0] if aligns else "left"

    non_black = [c for c in colors if c not in {"000000", "AUTO", ""}]
    monochrome = len(non_black) == 0

    has_toc = any(
        "TOC" in (el.text or "").upper()
        for el in doc.element.findall(f".//{qn('w:instrText')}")
    ) or any(
        "TOC" in (el.get(qn("w:instr")) or "").upper()
        for el in doc.element.findall(f".//{qn('w:fldSimple')}")
    )
    has_bib = any(k in p.text for p in doc.paragraphs for k in ("บรรณานุกรม", "เอกสารอ้างอิง"))
    has_cap = any(p.text.strip().startswith("ตารางที่") for p in doc.paragraphs)

    return {
        "name": profile_name,
        "description": f"Profile learned automatically from {Path(docx_path).name}",
        "strictness": "standard",
        "page": {
            "size": "A4" if abs(w_cm - 21.0) < 0.5 and abs(h_cm - 29.7) < 0.5 else "Custom",
            "width_cm": w_cm,
            "height_cm": h_cm,
            "margins_cm": {"top": m_top, "bottom": m_bot, "left": m_left, "right": m_right},
            "allow_left_margin_cm": [m_left],
            "tolerance_cm": 0.35,
        },
        "typography": {
            "font_name": main_font,
            "allowed_fonts": sorted({main_font, "TH Sarabun New", "TH SarabunPSK"}),
            "roles": {
                "title_pt": int(heading_pt),
                "heading1_pt": int(heading_pt),
                "heading2_pt": int(heading_pt),
                "heading3_pt": int(body_pt),
                "body_pt": int(body_pt),
                "table_pt": int(table_pt),
                "caption_pt": int(table_pt),
            },
            "allowed_sizes_pt": sorted({int(x) for x in [14, 15, 16, 18, 20, body_pt, heading_pt, table_pt]}),
            "body_alignment": body_align,
            "forbid_thai_distribute": body_align != "thaiDistribute",
            "monochrome_only": monochrome,
            "allowed_colors": ["000000", "auto", ""] if monochrome else [],
            "require_lang_th": True,
            "require_bcs_ics": True,
        },
        "structure": {
            "require_toc": has_toc,
            "require_bibliography": has_bib,
            "require_table_captions": has_cap,
            "require_page_numbers": True,
            "allow_space_before_maiyamok": False,
            "max_paragraph_chars": 1400,
        },
        "tables": {
            "require_fixed_layout": True,
            "require_header_repeat": True,
            "require_cant_split": True,
            "check_numeric_totals": True,
            "require_style_consistency": True,
        },
        "package": {
            "forbid_comments": True,
            "forbid_tracked_changes": True,
            "forbid_hidden_text": True,
            "forbid_placeholders": True,
            "forbid_default_authors": ["User", "Administrator", "Owner", "WINDOWS 11", "Admin"],
        },
    }


def save_profile_yaml(profile: dict[str, Any], out_path: str | Path) -> Path:
    dest = Path(out_path)
    dest.parent.mkdir(parents=True, exist_ok=True)
    clean = {k: v for k, v in profile.items() if not k.startswith("_")}
    with dest.open("w", encoding="utf-8") as fh:
        yaml.safe_dump(clean, fh, allow_unicode=True, sort_keys=False)
    return dest
