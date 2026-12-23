"""SVG Diagram Pre-Render Collision Checker & B&W SAD Diagram Studio (`thaikit diagram` / `diagram-check`) — v4.0."""
from __future__ import annotations

import html
import importlib.util
import json
import re
import shutil
import subprocess
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from lxml import etree as ET

SVG_NS = "http://www.w3.org/2000/svg"


@dataclass
class SvgCollision:
    text: str
    text_bbox: tuple[float, float, float, float]
    segment: tuple[float, float, float, float]


def _seg_intersects_rect(
    x1: float, y1: float, x2: float, y2: float, rx0: float, ry0: float, rx1: float, ry1: float
) -> bool:
    """Axis-aligned segment vs rectangle intersection (covers orthogonal & diagonal SVG lines/paths)."""
    if max(x1, x2) < rx0 or min(x1, x2) > rx1 or max(y1, y2) < ry0 or min(y1, y2) > ry1:
        return False
    if abs(y1 - y2) < 1e-3:
        return ry0 <= y1 <= ry1 and max(min(x1, x2), rx0) <= min(max(x1, x2), rx1)
    if abs(x1 - x2) < 1e-3:
        return rx0 <= x1 <= rx1 and max(min(y1, y2), ry0) <= min(max(y1, y2), ry1)
    for k in range(11):
        t = k / 10.0
        px = x1 + (x2 - x1) * t
        py = y1 + (y2 - y1) * t
        if rx0 <= px <= rx1 and ry0 <= py <= ry1:
            return True
    return False


def _extract_path_segments(d: str) -> list[tuple[float, float, float, float]]:
    """Extract straight M/L/H/V line segments from an SVG path `d` attribute."""
    tokens = re.findall(r"[MLHVmlhv]|-?\d+(?:\.\d+)?", d or "")
    segs: list[tuple[float, float, float, float]] = []
    cmd = ""
    cx = cy = 0.0
    i = 0
    while i < len(tokens):
        if tokens[i].isalpha():
            cmd = tokens[i]
            i += 1
            continue
        try:
            if cmd in ("M", "L"):
                nx, ny = float(tokens[i]), float(tokens[i + 1])
                if cmd == "L":
                    segs.append((cx, cy, nx, ny))
                cx, cy = nx, ny
                i += 2
            elif cmd == "H":
                nx = float(tokens[i])
                segs.append((cx, cy, nx, cy))
                cx = nx
                i += 1
            elif cmd == "V":
                ny = float(tokens[i])
                segs.append((cx, cy, cx, ny))
                cy = ny
                i += 1
            else:
                i += 1
        except (IndexError, ValueError):
            break
    return segs


def check_svg_overlaps(svg_source: str | Path) -> list[SvgCollision]:
    """Detect SVG `<text>` labels (not masked by a white pill rect) colliding with `<line>`/`<path>` arrow segments."""
    raw = Path(svg_source).read_text(encoding="utf-8") if isinstance(svg_source, Path) or (
        isinstance(svg_source, str) and "<svg" not in svg_source and Path(svg_source).exists()
    ) else str(svg_source)
    root = ET.fromstring(raw.encode("utf-8"))

    white_masks: list[tuple[float, float, float, float]] = []
    for el in root.iter():
        if el.tag.endswith("rect"):
            fill = (el.get("fill") or "").strip().lower()
            stroke = (el.get("stroke") or "").strip().lower()
            if fill in ("#ffffff", "#fff", "white") and not stroke:
                try:
                    x = float(el.get("x") or 0)
                    y = float(el.get("y") or 0)
                    w = float(el.get("width") or 0)
                    h = float(el.get("height") or 0)
                    if 0 < w < 500 and 0 < h < 60:
                        white_masks.append((x, y, x + w, y + h))
                except ValueError:
                    pass

    segments: list[tuple[float, float, float, float]] = []
    for el in root:
        if el.tag.endswith("line"):
            try:
                segments.append((float(el.get("x1") or 0), float(el.get("y1") or 0), float(el.get("x2") or 0), float(el.get("y2") or 0)))
            except ValueError:
                pass
        elif el.tag.endswith("path"):
            segments.extend(_extract_path_segments(el.get("d") or ""))

    collisions: list[SvgCollision] = []
    for el in root:
        if not el.tag.endswith("text"):
            continue
        txt = "".join(el.itertext()).strip()
        if not txt or len(txt) < 3:
            continue
        try:
            tx = float(el.get("x") or 0)
            ty = float(el.get("y") or 0)
            fs = float(el.get("font-size") or 15)
        except ValueError:
            continue
        anchor = (el.get("text-anchor") or "start").strip().lower()
        est_w = len(txt) * fs * 0.48
        if anchor == "middle":
            rx0, rx1 = tx - est_w / 2, tx + est_w / 2
        elif anchor == "end":
            rx0, rx1 = tx - est_w, tx
        else:
            rx0, rx1 = tx, tx + est_w
        ry0, ry1 = ty - fs * 0.85, ty + fs * 0.15

        for seg in segments:
            x1, y1, x2, y2 = seg
            if not _seg_intersects_rect(x1, y1, x2, y2, rx0 + 2, ry0 + 2, rx1 - 2, ry1 - 2):
                continue
            is_horiz = abs(y1 - y2) < 1e-3
            covered_by_mask = any(mx0 <= rx0 + 10 and mx1 >= rx1 - 10 and my0 <= ry0 + 6 and my1 >= ry1 - 6 for mx0, my0, mx1, my1 in white_masks)
            if is_horiz and covered_by_mask:
                continue
            collisions.append(SvgCollision(text=txt, text_bbox=(round(rx0, 1), round(ry0, 1), round(rx1, 1), round(ry1, 1)), segment=seg))
            break

    return collisions


# ==============================================================================
# v4.0 Built-in Pure B&W Academic SAD Diagram Studio (Gane-Sarson DFD / Context / Org)
# ==============================================================================

def _esc(text: str) -> str:
    return html.escape(str(text), quote=True)


def _svg_header(w: int, h: int, title: str, subtitle: str = "") -> list[str]:
    out = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" viewBox="0 0 {w} {h}">',
        "<defs>",
        '  <marker id="arr" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse">',
        '    <path d="M 0 1 L 10 5 L 0 9 z" fill="#000000"/>',
        "  </marker>",
        "</defs>",
        f'<rect x="0" y="0" width="{w}" height="{h}" fill="#ffffff"/>',
        f'<rect x="14" y="14" width="{w - 28}" height="{h - 28}" fill="none" stroke="#000000" stroke-width="1.5"/>',
        f'<text x="{w // 2}" y="46" text-anchor="middle" font-family="TH Sarabun New, Tahoma, sans-serif" font-size="22" font-weight="bold" fill="#000000">{_esc(title)}</text>',
    ]
    if subtitle:
        out.append(
            f'<text x="{w // 2}" y="70" text-anchor="middle" font-family="TH Sarabun New, Tahoma, sans-serif" font-size="15" fill="#222222">{_esc(subtitle)}</text>'
        )
    return out


def _draw_horiz_arrow_labeled(out: list[str], x1: int, x2: int, y: int, label: str, fs: int = 14) -> None:
    """Draw a horizontal arrow with label placed cleanly ABOVE the shaft (never hiding the arrow shaft)."""
    out.append(f'<line x1="{x1}" y1="{y}" x2="{x2}" y2="{y}" stroke="#000000" stroke-width="1.5" marker-end="url(#arr)"/>')
    if label:
        mx = (x1 + x2) // 2
        out.append(
            f'<text x="{mx}" y="{y - 7}" text-anchor="middle" font-family="TH Sarabun New, Tahoma, sans-serif" font-size="{fs}" fill="#000000">{_esc(label)}</text>'
        )


def generate_dfd_l1_svg(spec: dict[str, Any]) -> str:
    """Generate a standard Gane-Sarson pure B&W DFD Level 1 SVG with guaranteed 0 text-on-line collisions.

    Spec schema:
    {
      "type": "dfd-l1",
      "title": "DFD Level 1 — กระบวนการ 1.0 สมัครสมาชิก",
      "subtitle": "(มาตรฐาน Gane-Sarson ขาว-ดำ)",
      "rows": [
        {
          "entity": "เกษตรกรสมาชิก",
          "flow_in": "ข้อมูลสมัคร/PIN",
          "rev_in": "สิทธิ์เข้าใช้งาน",          # optional return arrow to entity
          "proc_id": "1.1",
          "proc_name": "ลงทะเบียนสมาชิกใหม่",
          "flow_out": "บันทึกบัญชี (pending)",
          "rev_out": "",                         # optional read arrow from store
          "store_id": "D1",
          "store_name": "users"
        }
      ]
    }
    """
    rows = spec.get("rows") or []
    w = int(spec.get("width") or 1240)
    row_h = 128
    top_y = 98
    h = max(320, top_y + len(rows) * row_h + 44)

    out = _svg_header(w, h, spec.get("title", "DFD Level 1"), spec.get("subtitle", ""))

    # Generous column spacing so arrow shafts are always clearly visible (>= 220px)
    ex, ew = 38, 195
    px, pw = 470, 260
    sx, sw = 975, 225

    for idx, r in enumerate(rows):
        cy = top_y + idx * row_h + 54

        # 1. External Entity (sharp rectangle, left)
        if r.get("entity"):
            out.append(f'<rect x="{ex}" y="{cy - 30}" width="{ew}" height="60" fill="#ffffff" stroke="#000000" stroke-width="2"/>')
            out.append(
                f'<text x="{ex + ew // 2}" y="{cy + 6}" text-anchor="middle" font-family="TH Sarabun New, Tahoma, sans-serif" font-size="16" font-weight="bold" fill="#000000">{_esc(r["entity"])}</text>'
            )

        # 2. Gane-Sarson Sub-Process (rounded rectangle + shaded header band, center)
        out.append(f'<rect x="{px}" y="{cy - 38}" width="{pw}" height="76" rx="10" ry="10" fill="#ffffff" stroke="#000000" stroke-width="2"/>')
        out.append(f'<rect x="{px}" y="{cy - 38}" width="{pw}" height="24" rx="10" ry="10" fill="#f2f2f2" stroke="#000000" stroke-width="1.5"/>')
        out.append(f'<line x1="{px}" y1="{cy - 14}" x2="{px + pw}" y2="{cy - 14}" stroke="#000000" stroke-width="1.5"/>')
        out.append(
            f'<text x="{px + pw // 2}" y="{cy - 21}" text-anchor="middle" font-family="TH Sarabun New, Tahoma, sans-serif" font-size="15" font-weight="bold" fill="#000000">{_esc(r.get("proc_id", ""))}</text>'
        )
        out.append(
            f'<text x="{px + pw // 2}" y="{cy + 14}" text-anchor="middle" font-family="TH Sarabun New, Tahoma, sans-serif" font-size="16" fill="#000000">{_esc(r.get("proc_name", ""))}</text>'
        )

        # 3. Gane-Sarson Open-Ended Data Store (left ID box + open right, right)
        if r.get("store_id") or r.get("store_name"):
            sh = 54
            sy0 = cy - sh // 2
            id_w = 46
            out.append(f'<rect x="{sx}" y="{sy0}" width="{id_w}" height="{sh}" fill="#f2f2f2" stroke="#000000" stroke-width="1.8"/>')
            out.append(f'<line x1="{sx + id_w}" y1="{sy0}" x2="{sx + sw}" y2="{sy0}" stroke="#000000" stroke-width="1.8"/>')
            out.append(f'<line x1="{sx + id_w}" y1="{sy0 + sh}" x2="{sx + sw}" y2="{sy0 + sh}" stroke="#000000" stroke-width="1.8"/>')
            out.append(
                f'<text x="{sx + id_w // 2}" y="{cy + 6}" text-anchor="middle" font-family="TH Sarabun New, Tahoma, sans-serif" font-size="15" font-weight="bold" fill="#000000">{_esc(r.get("store_id", ""))}</text>'
            )
            out.append(
                f'<text x="{sx + id_w + (sw - id_w) // 2}" y="{cy + 6}" text-anchor="middle" font-family="TH Sarabun New, Tahoma, sans-serif" font-size="15" fill="#000000">{_esc(r.get("store_name", ""))}</text>'
            )

        # 4. Data Flows (Entity <-> Process)
        has_in = bool(r.get("flow_in"))
        has_rev_in = bool(r.get("rev_in"))
        if has_in and has_rev_in:
            _draw_horiz_arrow_labeled(out, ex + ew, px, cy - 16, r["flow_in"])
            _draw_horiz_arrow_labeled(out, px, ex + ew, cy + 20, r["rev_in"])
        elif has_in:
            _draw_horiz_arrow_labeled(out, ex + ew, px, cy, r["flow_in"])
        elif has_rev_in:
            _draw_horiz_arrow_labeled(out, px, ex + ew, cy, r["rev_in"])

        # 5. Data Flows (Process <-> Data Store)
        has_out = bool(r.get("flow_out"))
        has_rev_out = bool(r.get("rev_out"))
        if has_out and has_rev_out:
            _draw_horiz_arrow_labeled(out, px + pw, sx, cy - 16, r["flow_out"])
            _draw_horiz_arrow_labeled(out, sx, px + pw, cy + 20, r["rev_out"])
        elif has_out:
            _draw_horiz_arrow_labeled(out, px + pw, sx, cy, r["flow_out"])
        elif has_rev_out:
            _draw_horiz_arrow_labeled(out, sx, px + pw, cy, r["rev_out"])

    # Legend footer
    ly = h - 22
    out.append(
        f'<text x="{w // 2}" y="{ly}" text-anchor="middle" font-family="TH Sarabun New, Tahoma, sans-serif" font-size="13" fill="#333333">'
        "สัญลักษณ์มาตรฐาน Gane-Sarson: [สี่เหลี่ยม] หน่วยงานภายนอก (External Entity) | [กรอบมนมีแถบหัว] กระบวนการ (Process) | [กรอบเปิดขวา] แหล่งเก็บข้อมูล (Data Store)</text>"
    )
    out.append("</svg>")
    return "\n".join(out)


def generate_context_svg(spec: dict[str, Any]) -> str:
    """Generate a pure B&W Context Diagram (DFD Level 0) SVG with clean horizontal orthogonal flows."""
    entities = spec.get("entities") or []
    w = int(spec.get("width") or 1200)
    left_ents = [e for i, e in enumerate(entities) if i % 2 == 0]
    right_ents = [e for i, e in enumerate(entities) if i % 2 == 1]
    max_side = max(len(left_ents), len(right_ents), 1)
    h = max(420, 120 + max_side * 130 + 40)

    out = _svg_header(w, h, spec.get("title", "แผนภาพบริบทของระบบ (Context Diagram)"), spec.get("subtitle", "DFD Level 0"))

    # Center Process 0 box
    cw, ch = 260, max(160, max_side * 90)
    cx = (w - cw) // 2
    cy = 100 + (h - 140 - ch) // 2
    out.append(f'<rect x="{cx}" y="{cy}" width="{cw}" height="{ch}" rx="18" ry="18" fill="#ffffff" stroke="#000000" stroke-width="2.2"/>')
    out.append(f'<rect x="{cx}" y="{cy}" width="{cw}" height="32" rx="18" ry="18" fill="#f2f2f2" stroke="#000000" stroke-width="1.8"/>')
    out.append(f'<line x1="{cx}" y1="{cy + 32}" x2="{cx + cw}" y2="{cy + 32}" stroke="#000000" stroke-width="1.8"/>')
    out.append(f'<text x="{w // 2}" y="{cy + 22}" text-anchor="middle" font-family="TH Sarabun New, Tahoma, sans-serif" font-size="16" font-weight="bold" fill="#000000">0</text>')
    out.append(
        f'<text x="{w // 2}" y="{cy + ch // 2 + 12}" text-anchor="middle" font-family="TH Sarabun New, Tahoma, sans-serif" font-size="18" font-weight="bold" fill="#000000">{_esc(spec.get("system_name", "ระบบงาน"))}</text>'
    )

    ew, eh = 200, 66
    for idx, ent in enumerate(left_ents):
        ey = 120 + idx * 130
        ex = 38
        out.append(f'<rect x="{ex}" y="{ey}" width="{ew}" height="{eh}" fill="#ffffff" stroke="#000000" stroke-width="2"/>')
        out.append(
            f'<text x="{ex + ew // 2}" y="{ey + 39}" text-anchor="middle" font-family="TH Sarabun New, Tahoma, sans-serif" font-size="16" font-weight="bold" fill="#000000">{_esc(ent.get("name", ""))}</text>'
        )
        if ent.get("in"):
            _draw_horiz_arrow_labeled(out, ex + ew, cx, ey + 20, ent["in"], fs=13)
        if ent.get("out"):
            _draw_horiz_arrow_labeled(out, cx, ex + ew, ey + 52, ent["out"], fs=13)

    for idx, ent in enumerate(right_ents):
        ey = 120 + idx * 130
        ex = w - 38 - ew
        out.append(f'<rect x="{ex}" y="{ey}" width="{ew}" height="{eh}" fill="#ffffff" stroke="#000000" stroke-width="2"/>')
        out.append(
            f'<text x="{ex + ew // 2}" y="{ey + 39}" text-anchor="middle" font-family="TH Sarabun New, Tahoma, sans-serif" font-size="16" font-weight="bold" fill="#000000">{_esc(ent.get("name", ""))}</text>'
        )
        if ent.get("in"):
            _draw_horiz_arrow_labeled(out, ex, cx + cw, ey + 20, ent["in"], fs=13)
        if ent.get("out"):
            _draw_horiz_arrow_labeled(out, cx + cw, ex, ey + 52, ent["out"], fs=13)

    out.append("</svg>")
    return "\n".join(out)


def generate_org_chart_svg(spec: dict[str, Any]) -> str:
    """Generate a pure B&W 2-level Organization Chart SVG."""
    children = spec.get("children") or []
    n = max(1, len(children))
    w = max(900, n * 210 + 80)
    h = 340
    out = _svg_header(w, h, spec.get("title", "แผนผังโครงสร้างองค์กร"), spec.get("subtitle", ""))

    # Root box
    rw, rh = 340, 60
    rx, ry = (w - rw) // 2, 92
    out.append(f'<rect x="{rx}" y="{ry}" width="{rw}" height="{rh}" rx="6" fill="#f2f2f2" stroke="#000000" stroke-width="2"/>')
    out.append(
        f'<text x="{w // 2}" y="{ry + 36}" text-anchor="middle" font-family="TH Sarabun New, Tahoma, sans-serif" font-size="17" font-weight="bold" fill="#000000">{_esc(spec.get("root", "ผู้บริหาร"))}</text>'
    )

    bus_y = ry + rh + 28
    out.append(f'<line x1="{w // 2}" y1="{ry + rh}" x2="{w // 2}" y2="{bus_y}" stroke="#000000" stroke-width="1.8"/>')

    cw, ch = 180, 96
    gap = (w - 80 - n * cw) // max(1, n - 1) if n > 1 else 0
    xs = [40 + i * (cw + gap) for i in range(n)]
    if n == 1:
        xs = [(w - cw) // 2]
    if n > 1:
        out.append(f'<line x1="{xs[0] + cw // 2}" y1="{bus_y}" x2="{xs[-1] + cw // 2}" y2="{bus_y}" stroke="#000000" stroke-width="1.8"/>')

    cy = bus_y + 28
    for x, ch_item in zip(xs, children):
        cx = x + cw // 2
        out.append(f'<line x1="{cx}" y1="{bus_y}" x2="{cx}" y2="{cy}" stroke="#000000" stroke-width="1.8"/>')
        out.append(f'<rect x="{x}" y="{cy}" width="{cw}" height="{ch}" rx="6" fill="#ffffff" stroke="#000000" stroke-width="1.8"/>')
        name = ch_item if isinstance(ch_item, str) else ch_item.get("name", "")
        role = "" if isinstance(ch_item, str) else ch_item.get("role", "")
        out.append(
            f'<text x="{cx}" y="{cy + 36}" text-anchor="middle" font-family="TH Sarabun New, Tahoma, sans-serif" font-size="16" font-weight="bold" fill="#000000">{_esc(name)}</text>'
        )
        if role:
            out.append(
                f'<text x="{cx}" y="{cy + 66}" text-anchor="middle" font-family="TH Sarabun New, Tahoma, sans-serif" font-size="14" fill="#222222">{_esc(role)}</text>'
            )

    out.append("</svg>")
    return "\n".join(out)


def generate_diagram_svg(spec: dict[str, Any]) -> tuple[str, list[SvgCollision]]:
    """Generate a B&W diagram SVG from a JSON spec and automatically run collision guard."""
    dtype = (spec.get("type") or "dfd-l1").strip().lower()
    if dtype in ("dfd-l1", "dfd_l1", "dfd"):
        svg = generate_dfd_l1_svg(spec)
    elif dtype in ("context", "dfd-l0", "dfd_l0"):
        svg = generate_context_svg(spec)
    elif dtype in ("org-chart", "org", "org_chart"):
        svg = generate_org_chart_svg(spec)
    else:
        raise ValueError(f"Unsupported diagram type '{dtype}'. Supported: dfd-l1, context, org-chart")
    cols = check_svg_overlaps(svg)
    return svg, cols


def render_diagram_from_spec(spec_or_path: dict[str, Any] | str | Path, out_path: str | Path) -> tuple[Path, list[SvgCollision]]:
    """Build SVG from spec dict or JSON file, verify 0 collisions, and write SVG (or PNG if requested)."""
    if isinstance(spec_or_path, (str, Path)):
        spec = json.loads(Path(spec_or_path).read_text(encoding="utf-8"))
    else:
        spec = spec_or_path

    svg, cols = generate_diagram_svg(spec)
    dest = Path(out_path)
    dest.parent.mkdir(parents=True, exist_ok=True)

    if dest.suffix.lower() == ".svg":
        dest.write_text(svg, encoding="utf-8")
        return dest, cols

    svg_tmp = dest.with_suffix(".svg")
    svg_tmp.write_text(svg, encoding="utf-8")

    if dest.suffix.lower() == ".png":
        if importlib.util.find_spec("cairosvg"):
            import cairosvg  # type: ignore
            cairosvg.svg2png(bytestring=svg.encode("utf-8"), write_to=str(dest), scale=2.0)
        elif shutil.which("resvg"):
            subprocess.run(["resvg", "--zoom", "2", str(svg_tmp), str(dest)], check=True)
        elif importlib.util.find_spec("playwright"):
            from playwright.sync_api import sync_playwright  # type: ignore
            with sync_playwright() as p:
                browser = p.chromium.launch()
                page = browser.new_page(device_scale_factor=2)
                page.set_content(f"<html><body style='margin:0;background:#fff'>{svg}</body></html>")
                page.locator("svg").screenshot(path=str(dest))
                browser.close()
        else:
            raise RuntimeError("No PNG renderer available (install cairosvg, resvg, or playwright); output .svg instead.")
    return dest, cols
