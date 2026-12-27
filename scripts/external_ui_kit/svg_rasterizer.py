"""
svg_rasterizer.py — Pure-Python 4x Supersampled Lucide SVG -> 96x96 RGBA PNG Rasterizer.

Supports 100% of Lucide 24x24 icon primitives (<path> with full SVG command grammar
M/m/L/l/H/h/V/v/C/c/S/s/Q/q/A/a/Z/z, <circle>, <rect>, <line>, <polyline>, <polygon>),
rendering smooth rounded linecaps & rounded linejoins at 4x (384x384) and downsampling via
Lanczos to razor-sharp 96x96 RGBA PNGs in any target stroke color. Zero native DLL dependencies.
"""
from __future__ import annotations

import math
import re
import xml.etree.ElementTree as ET
from pathlib import Path

from PIL import Image, ImageDraw

_TOKEN_RE = re.compile(r"[MmZzLlHhVvCcSsQqTtAa]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?")


def _hex_rgba(hex_str: str, alpha: int = 255) -> tuple[int, int, int, int]:
    h = hex_str.lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16), alpha


def _arc_points(x1: float, y1: float, rx: float, ry: float, phi_deg: float,
                large_arc: int, sweep: int, x2: float, y2: float, steps: int = 28) -> list[tuple[float, float]]:
    if rx == 0 or ry == 0 or (x1 == x2 and y1 == y2):
        return [(x2, y2)]
    rx, ry = abs(rx), abs(ry)
    phi = math.radians(phi_deg % 360.0)
    cosphi, sinphi = math.cos(phi), math.sin(phi)
    dx2, dy2 = (x1 - x2) / 2.0, (y1 - y2) / 2.0
    x1p = cosphi * dx2 + sinphi * dy2
    y1p = -sinphi * dx2 + cosphi * dy2
    lam = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry)
    if lam > 1.0:
        s = math.sqrt(lam)
        rx *= s
        ry *= s
    num = max(0.0, rx * rx * ry * ry - rx * rx * y1p * y1p - ry * ry * x1p * x1p)
    den = rx * rx * y1p * y1p + ry * ry * x1p * x1p
    coef = math.sqrt(num / den) if den > 1e-12 else 0.0
    if large_arc == sweep:
        coef = -coef
    cxp = coef * (rx * y1p / ry)
    cyp = coef * (-ry * x1p / rx)
    cx = cosphi * cxp - sinphi * cyp + (x1 + x2) / 2.0
    cy = sinphi * cxp + cosphi * cyp + (y1 + y2) / 2.0

    def _angle(ux: float, uy: float, vx: float, vy: float) -> float:
        dot = ux * vx + uy * vy
        mag = math.hypot(ux, uy) * math.hypot(vx, vy)
        ang = math.acos(max(-1.0, min(1.0, dot / mag))) if mag > 1e-12 else 0.0
        return -ang if (ux * vy - uy * vx) < 0 else ang

    vx1, vy1 = (x1p - cxp) / rx, (y1p - cyp) / ry
    vx2, vy2 = (-x1p - cxp) / rx, (-y1p - cyp) / ry
    theta1 = _angle(1.0, 0.0, vx1, vy1)
    dtheta = _angle(vx1, vy1, vx2, vy2)
    if sweep == 0 and dtheta > 0:
        dtheta -= 2.0 * math.pi
    elif sweep == 1 and dtheta < 0:
        dtheta += 2.0 * math.pi

    pts = []
    for i in range(1, steps + 1):
        t = theta1 + dtheta * (i / steps)
        px = cx + cosphi * rx * math.cos(t) - sinphi * ry * math.sin(t)
        py = cy + sinphi * rx * math.cos(t) + cosphi * ry * math.sin(t)
        pts.append((px, py))
    return pts


def _parse_path(d: str) -> list[list[tuple[float, float]]]:
    tokens = _TOKEN_RE.findall(d)
    polylines: list[list[tuple[float, float]]] = []
    cur_poly: list[tuple[float, float]] = []
    idx = 0
    cmd = ""
    cx = cy = sx = sy = 0.0
    last_ctrl: tuple[float, float] | None = None
    last_cmd = ""

    def _num() -> float:
        nonlocal idx
        v = float(tokens[idx])
        idx += 1
        return v

    while idx < len(tokens):
        if tokens[idx].isalpha():
            cmd = tokens[idx]
            idx += 1
        if cmd in ("M", "m"):
            if cur_poly:
                polylines.append(cur_poly)
            x, y = _num(), _num()
            if cmd == "m":
                x += cx
                y += cy
            cx = sx = x
            cy = sy = y
            cur_poly = [(cx, cy)]
            cmd = "L" if cmd == "M" else "l"
            last_ctrl = None
        elif cmd in ("L", "l"):
            x, y = _num(), _num()
            if cmd == "l":
                x += cx
                y += cy
            cx, cy = x, y
            cur_poly.append((cx, cy))
            last_ctrl = None
        elif cmd in ("H", "h"):
            x = _num() + (cx if cmd == "h" else 0.0)
            cx = x
            cur_poly.append((cx, cy))
            last_ctrl = None
        elif cmd in ("V", "v"):
            y = _num() + (cy if cmd == "v" else 0.0)
            cy = y
            cur_poly.append((cx, cy))
            last_ctrl = None
        elif cmd in ("C", "c"):
            x1, y1, x2, y2, x, y = _num(), _num(), _num(), _num(), _num(), _num()
            if cmd == "c":
                x1 += cx; y1 += cy; x2 += cx; y2 += cy; x += cx; y += cy
            for k in range(1, 21):
                t = k / 20.0
                mt = 1.0 - t
                px = mt**3 * cx + 3 * mt**2 * t * x1 + 3 * mt * t**2 * x2 + t**3 * x
                py = mt**3 * cy + 3 * mt**2 * t * y1 + 3 * mt * t**2 * y2 + t**3 * y
                cur_poly.append((px, py))
            last_ctrl = (x2, y2)
            cx, cy = x, y
        elif cmd in ("S", "s"):
            x2, y2, x, y = _num(), _num(), _num(), _num()
            if cmd == "s":
                x2 += cx; y2 += cy; x += cx; y += cy
            if last_cmd in ("C", "c", "S", "s") and last_ctrl is not None:
                x1, y1 = 2 * cx - last_ctrl[0], 2 * cy - last_ctrl[1]
            else:
                x1, y1 = cx, cy
            for k in range(1, 21):
                t = k / 20.0
                mt = 1.0 - t
                px = mt**3 * cx + 3 * mt**2 * t * x1 + 3 * mt * t**2 * x2 + t**3 * x
                py = mt**3 * cy + 3 * mt**2 * t * y1 + 3 * mt * t**2 * y2 + t**3 * y
                cur_poly.append((px, py))
            last_ctrl = (x2, y2)
            cx, cy = x, y
        elif cmd in ("Q", "q"):
            x1, y1, x, y = _num(), _num(), _num(), _num()
            if cmd == "q":
                x1 += cx; y1 += cy; x += cx; y += cy
            for k in range(1, 17):
                t = k / 16.0
                mt = 1.0 - t
                px = mt**2 * cx + 2 * mt * t * x1 + t**2 * x
                py = mt**2 * cy + 2 * mt * t * y1 + t**2 * y
                cur_poly.append((px, py))
            last_ctrl = (x1, y1)
            cx, cy = x, y
        elif cmd in ("T", "t"):
            x, y = _num(), _num()
            if cmd == "t":
                x += cx; y += cy
            if last_cmd in ("Q", "q", "T", "t") and last_ctrl is not None:
                x1, y1 = 2 * cx - last_ctrl[0], 2 * cy - last_ctrl[1]
            else:
                x1, y1 = cx, cy
            for k in range(1, 17):
                t = k / 16.0
                mt = 1.0 - t
                px = mt**2 * cx + 2 * mt * t * x1 + t**2 * x
                py = mt**2 * cy + 2 * mt * t * y1 + t**2 * y
                cur_poly.append((px, py))
            last_ctrl = (x1, y1)
            cx, cy = x, y
        elif cmd in ("A", "a"):
            rx, ry, rot = _num(), _num(), _num()
            la, sw = int(round(_num())), int(round(_num()))
            x, y = _num(), _num()
            if cmd == "a":
                x += cx; y += cy
            cur_poly.extend(_arc_points(cx, cy, rx, ry, rot, la, sw, x, y))
            cx, cy = x, y
            last_ctrl = None
        elif cmd in ("Z", "z"):
            if cur_poly:
                cur_poly.append((sx, sy))
                polylines.append(cur_poly)
                cur_poly = []
            cx, cy = sx, sy
            last_ctrl = None
        else:
            break
        last_cmd = cmd
    if cur_poly:
        polylines.append(cur_poly)
    return polylines


def _draw_thick_round_polyline(dr: ImageDraw.ImageDraw, pts: list[tuple[float, float]],
                               color: tuple[int, int, int, int], width_px: float):
    r = width_px / 2.0
    if len(pts) == 1:
        x, y = pts[0]
        dr.ellipse([x - r, y - r, x + r, y + r], fill=color)
        return
    # Draw smooth segments + round joints/caps via disks at each vertex
    w_int = max(1, int(round(width_px)))
    for i in range(len(pts) - 1):
        x1, y1 = pts[i]
        x2, y2 = pts[i + 1]
        dr.line([(x1, y1), (x2, y2)], fill=color, width=w_int)
    for (x, y) in pts:
        dr.ellipse([x - r, y - r, x + r, y + r], fill=color)


def render_lucide_svg(svg_path: Path, stroke_hex: str, size: int = 96, stroke_width: float = 2.15) -> Image.Image:
    """Render a 24x24 Lucide SVG to a crisp anti-aliased `size x size` RGBA PNG."""
    ss = 4
    S = size * ss
    scale = S / 24.0
    w_px = stroke_width * scale
    col = _hex_rgba(stroke_hex, 255)

    im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    dr = ImageDraw.Draw(im)

    root = ET.fromstring(svg_path.read_text(encoding="utf-8"))
    for elem in root.iter():
        tag = elem.tag.split("}")[-1]
        if tag == "path":
            d = elem.attrib.get("d", "")
            for poly in _parse_path(d):
                _draw_thick_round_polyline(dr, [(x * scale, y * scale) for x, y in poly], col, w_px)
        elif tag == "line":
            x1 = float(elem.attrib.get("x1", 0)) * scale
            y1 = float(elem.attrib.get("y1", 0)) * scale
            x2 = float(elem.attrib.get("x2", 0)) * scale
            y2 = float(elem.attrib.get("y2", 0)) * scale
            _draw_thick_round_polyline(dr, [(x1, y1), (x2, y2)], col, w_px)
        elif tag == "circle":
            cx = float(elem.attrib.get("cx", 0)) * scale
            cy = float(elem.attrib.get("cy", 0)) * scale
            rad = float(elem.attrib.get("r", 0)) * scale
            pts = [(cx + rad * math.cos(2 * math.pi * i / 48), cy + rad * math.sin(2 * math.pi * i / 48)) for i in range(49)]
            _draw_thick_round_polyline(dr, pts, col, w_px)
        elif tag == "rect":
            x = float(elem.attrib.get("x", 0)) * scale
            y = float(elem.attrib.get("y", 0)) * scale
            w = float(elem.attrib.get("width", 0)) * scale
            h = float(elem.attrib.get("height", 0)) * scale
            rx = float(elem.attrib.get("rx", elem.attrib.get("ry", 0))) * scale
            dr.rounded_rectangle([x, y, x + w, y + h], radius=rx, outline=col, width=max(1, int(round(w_px))))
        elif tag in ("polyline", "polygon"):
            nums = [float(v) for v in re.findall(r"[-+]?(?:\d+\.?\d*|\.\d+)", elem.attrib.get("points", ""))]
            pts = [(nums[i] * scale, nums[i + 1] * scale) for i in range(0, len(nums) - 1, 2)]
            if tag == "polygon" and pts:
                pts.append(pts[0])
            _draw_thick_round_polyline(dr, pts, col, w_px)

    return im.resize((size, size), Image.Resampling.LANCZOS)
