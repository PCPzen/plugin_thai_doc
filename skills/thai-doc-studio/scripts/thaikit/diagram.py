"""SVG Diagram Pre-Render Collision Checker (`thaikit diagram-check`)."""
from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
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
    # Quick bounding-box reject
    if max(x1, x2) < rx0 or min(x1, x2) > rx1 or max(y1, y2) < ry0 or min(y1, y2) > ry1:
        return False
    # Horizontal segment
    if abs(y1 - y2) < 1e-3:
        return ry0 <= y1 <= ry1 and max(min(x1, x2), rx0) <= min(max(x1, x2), rx1)
    # Vertical segment
    if abs(x1 - x2) < 1e-3:
        return rx0 <= x1 <= rx1 and max(min(y1, y2), ry0) <= min(max(y1, y2), ry1)
    # Diagonal segment: sample 10 points along segment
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

    # Collect white background mask rects (used intentionally behind horizontal arrow labels)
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

    # Collect top-level arrow/connector segments (skip transformed group internal lines)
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

        # Skip labels that are intentionally centered on a horizontal segment inside a white pill mask
        # unless a *perpendicular* segment cuts right through the mask!
        for seg in segments:
            x1, y1, x2, y2 = seg
            if not _seg_intersects_rect(x1, y1, x2, y2, rx0 + 2, ry0 + 2, rx1 - 2, ry1 - 2):
                continue
            is_horiz = abs(y1 - y2) < 1e-3
            covered_by_mask = any(mx0 <= rx0 + 10 and mx1 >= rx1 - 10 and my0 <= ry0 + 6 and my1 >= ry1 - 6 for mx0, my0, mx1, my1 in white_masks)
            if is_horiz and covered_by_mask:
                continue  # intentional horizontal label with white pill mask
            collisions.append(SvgCollision(text=txt, text_bbox=(round(rx0, 1), round(ry0, 1), round(rx1, 1), round(ry1, 1)), segment=seg))
            break

    return collisions
