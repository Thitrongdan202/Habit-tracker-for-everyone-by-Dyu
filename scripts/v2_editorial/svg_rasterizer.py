"""
svg_rasterizer.py — Pure-Python 4x Supersampled Lucide SVG -> Crisp RGBA PNG Rasterizer.
Zero native binary dependencies (uses only Pillow + xml.etree + math).
"""
from __future__ import annotations

import math
import re
import xml.etree.ElementTree as ET
from pathlib import Path
from PIL import Image, ImageDraw

_TOKEN_RE = re.compile(r"[MmZzLlHhVvCcSsQqTtAa]|[-+]?(?:\d*\.\d+|\d+)(?:[eE][-+]?\d+)?")


def _hex_rgba(hex_str: str, alpha: int = 255) -> tuple[int, int, int, int]:
    s = hex_str.lstrip("#")
    return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16), alpha


def _draw_thick_polyline(draw: ImageDraw.ImageDraw, pts: list[tuple[float, float]],
                         color: tuple[int, int, int, int], width: float, closed: bool = False):
    if len(pts) < 2:
        return
    w = max(1, int(round(width)))
    r = width / 2.0
    if closed and pts[0] != pts[-1]:
        pts = pts + [pts[0]]
    draw.line(pts, fill=color, width=w, joint="curve")
    for x, y in pts:
        draw.ellipse([x - r, y - r, x + r, y + r], fill=color)


def _cubic(p0, p1, p2, p3, steps=20):
    out = []
    for i in range(1, steps + 1):
        t = i / steps
        mt = 1.0 - t
        x = mt**3 * p0[0] + 3 * mt**2 * t * p1[0] + 3 * mt * t**2 * p2[0] + t**3 * p3[0]
        y = mt**3 * p0[1] + 3 * mt**2 * t * p1[1] + 3 * mt * t**2 * p2[1] + t**3 * p3[1]
        out.append((x, y))
    return out


def _quad(p0, p1, p2, steps=16):
    out = []
    for i in range(1, steps + 1):
        t = i / steps
        mt = 1.0 - t
        x = mt**2 * p0[0] + 2 * mt * t * p1[0] + t**2 * p2[0]
        y = mt**2 * p0[1] + 2 * mt * t * p1[1] + t**2 * p2[1]
        out.append((x, y))
    return out


def _arc(p0, rx, ry, phi_deg, large_arc, sweep, p1, steps=24):
    x1, y1 = p0
    x2, y2 = p1
    if rx == 0 or ry == 0 or (abs(x1 - x2) < 1e-9 and abs(y1 - y2) < 1e-9):
        return [p1]
    rx, ry = abs(rx), abs(ry)
    phi = math.radians(phi_deg % 360.0)
    cp, sp = math.cos(phi), math.sin(phi)
    dx2, dy2 = (x1 - x2) / 2.0, (y1 - y2) / 2.0
    x1p = cp * dx2 + sp * dy2
    y1p = -sp * dx2 + cp * dy2
    lam = (x1p**2) / (rx**2) + (y1p**2) / (ry**2)
    if lam > 1.0:
        s = math.sqrt(lam)
        rx *= s
        ry *= s
    num = max(0.0, rx**2 * ry**2 - rx**2 * y1p**2 - ry**2 * x1p**2)
    den = rx**2 * y1p**2 + ry**2 * x1p**2
    coef = math.sqrt(num / den) if den > 1e-12 else 0.0
    if large_arc == sweep:
        coef = -coef
    cxp = coef * (rx * y1p / ry)
    cyp = coef * (-ry * x1p / rx)
    cx = cp * cxp - sp * cyp + (x1 + x2) / 2.0
    cy = sp * cxp + cp * cyp + (y1 + y2) / 2.0

    def _ang(u, v):
        dot = u[0] * v[0] + u[1] * v[1]
        mag = math.hypot(*u) * math.hypot(*v)
        a = math.acos(max(-1.0, min(1.0, dot / mag))) if mag > 1e-12 else 0.0
        return -a if (u[0] * v[1] - u[1] * v[0]) < 0 else a

    ux, uy = (x1p - cxp) / rx, (y1p - cyp) / ry
    vx, vy = (-x1p - cxp) / rx, (-y1p - cyp) / ry
    theta1 = _ang((1.0, 0.0), (ux, uy))
    dtheta = _ang((ux, uy), (vx, vy))
    if not sweep and dtheta > 0:
        dtheta -= 2.0 * math.pi
    elif sweep and dtheta < 0:
        dtheta += 2.0 * math.pi

    pts = []
    for i in range(1, steps + 1):
        th = theta1 + dtheta * (i / steps)
        ct, st = math.cos(th), math.sin(th)
        x = cp * (rx * ct) - sp * (ry * st) + cx
        y = sp * (rx * ct) + cp * (ry * st) + cy
        pts.append((x, y))
    return pts


def _parse_path(d: str) -> list[tuple[list[tuple[float, float]], bool]]:
    toks = _TOKEN_RE.findall(d)
    idx, n = 0, len(toks)
    subpaths = []
    cur: list[tuple[float, float]] = []
    cx, cy = 0.0, 0.0
    sx, sy = 0.0, 0.0
    last_ctrl = None
    cmd = ""

    def _is_cmd(t: str) -> bool:
        return len(t) == 1 and t.isalpha()

    def _f() -> float:
        nonlocal idx
        v = float(toks[idx])
        idx += 1
        return v

    while idx < n:
        if _is_cmd(toks[idx]):
            cmd = toks[idx]
            idx += 1
        elif cmd == "M":
            cmd = "L"
        elif cmd == "m":
            cmd = "l"

        if cmd in ("M", "m"):
            if cur:
                subpaths.append((cur, False))
            x, y = _f(), _f()
            if cmd == "m":
                x += cx; y += cy
            cx, cy = x, y
            sx, sy = x, y
            cur = [(cx, cy)]
            last_ctrl = None
        elif cmd in ("L", "l"):
            x, y = _f(), _f()
            if cmd == "l":
                x += cx; y += cy
            cx, cy = x, y
            cur.append((cx, cy))
            last_ctrl = None
        elif cmd in ("H", "h"):
            x = _f()
            cx = cx + x if cmd == "h" else x
            cur.append((cx, cy))
            last_ctrl = None
        elif cmd in ("V", "v"):
            y = _f()
            cy = cy + y if cmd == "v" else y
            cur.append((cx, cy))
            last_ctrl = None
        elif cmd in ("C", "c"):
            x1, y1, x2, y2, x, y = _f(), _f(), _f(), _f(), _f(), _f()
            if cmd == "c":
                x1 += cx; y1 += cy; x2 += cx; y2 += cy; x += cx; y += cy
            cur.extend(_cubic((cx, cy), (x1, y1), (x2, y2), (x, y)))
            last_ctrl = (x2, y2)
            cx, cy = x, y
        elif cmd in ("S", "s"):
            x2, y2, x, y = _f(), _f(), _f(), _f()
            if cmd == "s":
                x2 += cx; y2 += cy; x += cx; y += cy
            x1, y1 = (2 * cx - last_ctrl[0], 2 * cy - last_ctrl[1]) if last_ctrl else (cx, cy)
            cur.extend(_cubic((cx, cy), (x1, y1), (x2, y2), (x, y)))
            last_ctrl = (x2, y2)
            cx, cy = x, y
        elif cmd in ("Q", "q"):
            x1, y1, x, y = _f(), _f(), _f(), _f()
            if cmd == "q":
                x1 += cx; y1 += cy; x += cx; y += cy
            cur.extend(_quad((cx, cy), (x1, y1), (x, y)))
            last_ctrl = (x1, y1)
            cx, cy = x, y
        elif cmd in ("T", "t"):
            x, y = _f(), _f()
            if cmd == "t":
                x += cx; y += cy
            x1, y1 = (2 * cx - last_ctrl[0], 2 * cy - last_ctrl[1]) if last_ctrl else (cx, cy)
            cur.extend(_quad((cx, cy), (x1, y1), (x, y)))
            last_ctrl = (x1, y1)
            cx, cy = x, y
        elif cmd in ("A", "a"):
            rx, ry, rot, la, sw, x, y = _f(), _f(), _f(), int(_f()), int(_f()), _f(), _f()
            if cmd == "a":
                x += cx; y += cy
            cur.extend(_arc((cx, cy), rx, ry, rot, la, sw, (x, y)))
            cx, cy = x, y
            last_ctrl = None
        elif cmd in ("Z", "z"):
            if cur:
                subpaths.append((cur, True))
                cur = []
            cx, cy = sx, sy
            last_ctrl = None
        else:
            idx += 1

    if cur:
        subpaths.append((cur, False))
    return subpaths


def render_lucide_svg(svg_path: Path, stroke_hex: str, size: int = 72, stroke_width: float = 1.85) -> Image.Image:
    """Render a 24x24 Lucide SVG to a razor-sharp `size×size` RGBA PNG via 4x supersampling."""
    ss = size * 4
    scale = ss / 24.0
    sw = stroke_width * scale
    col = _hex_rgba(stroke_hex, 255)
    im = Image.new("RGBA", (ss, ss), (0, 0, 0, 0))
    dr = ImageDraw.Draw(im)

    root = ET.parse(svg_path).getroot()
    for elem in root.iter():
        tag = elem.tag.split("}")[-1]
        if tag == "path":
            for pts, closed in _parse_path(elem.attrib.get("d", "")):
                spts = [(x * scale, y * scale) for x, y in pts]
                _draw_thick_polyline(dr, spts, col, sw, closed=closed)
        elif tag == "circle":
            cx, cy, r = float(elem.attrib["cx"]), float(elem.attrib["cy"]), float(elem.attrib["r"])
            pts = [(cx + r * math.cos(2 * math.pi * i / 48), cy + r * math.sin(2 * math.pi * i / 48)) for i in range(48)]
            _draw_thick_polyline(dr, [(x * scale, y * scale) for x, y in pts], col, sw, closed=True)
        elif tag == "line":
            x1, y1 = float(elem.attrib["x1"]), float(elem.attrib["y1"])
            x2, y2 = float(elem.attrib["x2"]), float(elem.attrib["y2"])
            _draw_thick_polyline(dr, [(x1 * scale, y1 * scale), (x2 * scale, y2 * scale)], col, sw, closed=False)
        elif tag == "rect":
            x = float(elem.attrib.get("x", 0))
            y = float(elem.attrib.get("y", 0))
            w = float(elem.attrib["width"])
            h = float(elem.attrib["height"])
            rx = min(float(elem.attrib.get("rx", elem.attrib.get("ry", 0))), w / 2.0, h / 2.0)
            if rx > 0:
                d = (f"M {x+rx} {y} H {x+w-rx} A {rx} {rx} 0 0 1 {x+w} {y+rx} "
                     f"V {y+h-rx} A {rx} {rx} 0 0 1 {x+w-rx} {y+h} "
                     f"H {x+rx} A {rx} {rx} 0 0 1 {x} {y+h-rx} "
                     f"V {y+rx} A {rx} {rx} 0 0 1 {x+rx} {y} Z")
                for pts, closed in _parse_path(d):
                    _draw_thick_polyline(dr, [(px * scale, py * scale) for px, py in pts], col, sw, closed=closed)
            else:
                pts = [(x, y), (x + w, y), (x + w, y + h), (x, y + h)]
                _draw_thick_polyline(dr, [(px * scale, py * scale) for px, py in pts], col, sw, closed=True)
        elif tag in ("polyline", "polygon"):
            nums = [float(v) for v in re.findall(r"[-+]?(?:\d*\.\d+|\d+)", elem.attrib.get("points", ""))]
            pts = [(nums[i] * scale, nums[i + 1] * scale) for i in range(0, len(nums) - 1, 2)]
            _draw_thick_polyline(dr, pts, col, sw, closed=(tag == "polygon"))

    return im.resize((size, size), Image.Resampling.LANCZOS)
