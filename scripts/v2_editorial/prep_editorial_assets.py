"""
prep_editorial_assets.py — Prepare Version 2 Editorial Assets:
  1. Generate gentle harmonic chime `templates_v2/audio/soft_chime.wav` (~40 KB, Python wave/math).
  2. Fetch 15 curated thin-stroke SVG icons from `lucide-icons/lucide` (ISC License) & render
     crisp 3x (72x72) monochrome PNGs per animal (`primary`, `ink`, `white`).
  3. Render serene Serif editorial masthead typography (`Georgia`) onto clean copies of
     `assets/editorial_animals_121_130/<folder>/hero_card_banner.png` (preserving Astra's raw
     artwork untouched!) + generate wide showcase GIF strip `assets/previews/editorial_animals_121_130_strip.gif`.
"""
from __future__ import annotations

import math
import struct
import urllib.request
import wave
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

from editorial_tokens import EDITORIAL_ANIMALS, EditorialAnimal, verify_editorial_contrast
from svg_rasterizer import render_lucide_svg

V2_DIR = Path(__file__).resolve().parent
ROOT = V2_DIR.parent.parent
AUDIO_OUT = ROOT / "templates_v2" / "audio" / "soft_chime.wav"
LUCIDE_DIR = V2_DIR / "lucide_svg"
ICONS_OUT = V2_DIR / "rendered_icons"
BANNERS_OUT = V2_DIR / "rendered_banners"
ASSETS_ED_DIR = ROOT / "assets" / "editorial_animals_121_130"
PREV_DIR = ROOT / "assets" / "previews"

UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) HabitFocusStudio-v2"}

LUCIDE_15 = [
    "play", "pause", "rotate-ccw", "music", "volume-2",
    "calendar", "check", "flame", "target", "book-open",
    "layout-grid", "maximize-2", "clock", "folder-open", "sparkles",
]


def _hex_rgb(h: str) -> tuple[int, int, int]:
    s = h.lstrip("#")
    return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)


def generate_soft_chime_wav():
    """Synthesize a warm, gentle ~40 KB piano-bell chime (`templates_v2/audio/soft_chime.wav`)
    using pure Python `wave` & `math` (C5 -> E5 -> G5 -> C6 soft arpeggio + exponential decay)."""
    AUDIO_OUT.parent.mkdir(parents=True, exist_ok=True)
    sr = 22050
    dur = 0.92  # ~40.5 KB 16-bit mono PCM!
    n_samples = int(sr * dur)
    # Soft major-9th editorial chime chord: C5, E5, G5, C6 with gentle staggered onset
    notes = [
        (523.25, 0.00, 0.34, 4.2),   # C5
        (659.25, 0.07, 0.28, 4.5),   # E5
        (783.99, 0.14, 0.25, 4.8),   # G5
        (1046.50, 0.21, 0.22, 5.2),  # C6
    ]
    buf = bytearray()
    for i in range(n_samples):
        t = i / sr
        val = 0.0
        for freq, t0, amp, decay in notes:
            if t < t0:
                continue
            dt = t - t0
            attack = min(1.0, dt / 0.012)
            env = attack * math.exp(-decay * dt)
            # Fundamental + gentle 2nd harmonic warmth (soft Rhodes/celesta character)
            tone = math.sin(2.0 * math.pi * freq * dt) + 0.18 * math.sin(4.0 * math.pi * freq * dt)
            val += amp * env * tone
        # Smooth tail fade-out last 40ms to guarantee zero click
        tail = min(1.0, (dur - t) / 0.04)
        sample = max(-0.92, min(0.92, val * tail * 0.72))
        buf.extend(struct.pack("<h", int(sample * 32767)))

    with wave.open(str(AUDIO_OUT), "wb") as wf:
        wf.setnchannels(1)
        wf.setsampwidth(2)
        wf.setframerate(sr)
        wf.writeframes(bytes(buf))
    print(f"  ✓ Audio chime ready: {AUDIO_OUT} ({AUDIO_OUT.stat().st_size:,} B, {dur:.2f}s @ {sr}Hz)", flush=True)


LUCIDE_ALIASES = {
    "music": ["music", "music-2", "music-3", "music-4", "headphones"],
    "volume-2": ["volume-2", "volume-1", "volume"],
    "layout-grid": ["layout-grid", "grid-2x2", "layout-dashboard"],
    "folder-open": ["folder-open", "folder"],
    "rotate-ccw": ["rotate-ccw", "refresh-ccw"],
}


def fetch_and_render_lucide_15():
    LUCIDE_DIR.mkdir(parents=True, exist_ok=True)
    print(f"\n=== FETCHING 15 LUCIDE THIN-STROKE ICONS (lucide-icons/lucide) ===", flush=True)
    for name in LUCIDE_15:
        dst = LUCIDE_DIR / f"{name}.svg"
        if not (dst.exists() and dst.stat().st_size > 80):
            cands = LUCIDE_ALIASES.get(name, [name])
            raw = None
            used = name
            for cand in cands:
                url = f"https://raw.githubusercontent.com/lucide-icons/lucide/main/icons/{cand}.svg"
                try:
                    req = urllib.request.Request(url, headers=UA)
                    with urllib.request.urlopen(req, timeout=25) as r:
                        raw = r.read()
                        used = cand
                        break
                except Exception:
                    continue
            if raw is None:
                raise RuntimeError(f"Could not fetch Lucide SVG {name} (tried {cands})")
            dst.write_bytes(raw)
            note = f" (via {used})" if used != name else ""
            print(f"  ✓ lucide/{name}.svg{note} ({dst.stat().st_size} B)", flush=True)

    print(f"\n=== RENDERING 3X (72x72) MONOCHROME LUCIDE PNGs FOR #121-#130 ===", flush=True)
    for a in EDITORIAL_ANIMALS:
        adir = ICONS_OUT / a.folder
        adir.mkdir(parents=True, exist_ok=True)
        for name in LUCIDE_15:
            svg_p = LUCIDE_DIR / f"{name}.svg"
            render_lucide_svg(svg_p, a.primary, size=72, stroke_width=1.8).save(adir / f"{name}_primary.png", optimize=True)
            render_lucide_svg(svg_p, a.ink, size=72, stroke_width=1.8).save(adir / f"{name}_ink.png", optimize=True)
            render_lucide_svg(svg_p, "#FFFFFF", size=72, stroke_width=1.85).save(adir / f"{name}_white.png", optimize=True)
        print(f"  ✓ #{a.num} {a.stem:28s} | {len(LUCIDE_15)*3} icons (72x72)", flush=True)


def _load_editorial_font(local_name: str, win_fallback: str, size: int, wght: int | None = None) -> ImageFont.FreeTypeFont:
    p = V2_DIR / "fonts" / local_name
    f = ImageFont.truetype(str(p if p.exists() else win_fallback), size)
    if wght is not None:
        try:
            f.set_variation_by_axes([wght])
        except Exception:
            pass
    return f


def render_editorial_banners():
    """Render airy, refined Editorial Serif title onto copies of `hero_card_banner.png` (1400x360)
    using Lora Regular/Italic + Be Vietnam Pro Regular (ZERO heavy Bold!), keeping Astra's original
    clean artwork intact in `assets/editorial_animals_121_130/`."""
    BANNERS_OUT.mkdir(parents=True, exist_ok=True)
    print("\n=== RENDERING AIRY EDITORIAL BANNERS (1400x360, Lora Regular/Italic + Be Vietnam Pro) ===", flush=True)
    f_kicker = _load_editorial_font("BeVietnamPro-Regular.ttf", r"C:\Windows\Fonts\segoeui.ttf", 16)
    f_title = _load_editorial_font("Lora-Regular.ttf", r"C:\Windows\Fonts\pala.ttf", 52, wght=400)
    f_sub = _load_editorial_font("Lora-Italic.ttf", r"C:\Windows\Fonts\palai.ttf", 25, wght=400)

    for a in EDITORIAL_ANIMALS:
        src = ASSETS_ED_DIR / a.folder / "hero_card_banner.png"
        im = Image.open(src).convert("RGBA")
        W, H = im.size
        dr = ImageDraw.Draw(im)
        pri = _hex_rgb(a.primary)
        pri_dk = _hex_rgb(a.primary_dark)
        ink = _hex_rgb(a.soft_ink)
        mut = _hex_rgb(a.muted)

        # Whisper-thin 1px pastel hairline top & bottom border
        dr.rectangle([0, 0, W - 1, 1], fill=(*pri, 140))
        dr.rectangle([0, H - 2, W - 1, H - 1], fill=(*pri, 140))

        # Airy editorial typography locked in clean left breathing zone (x = 60)
        x0 = 60
        dr.text((x0, 68), f"HABIT & FOCUS STUDIO  ·  EDITION 02  ·  NO. {a.num}", fill=(*mut, 255), font=f_kicker)
        dr.text((x0, 108), a.en_title, fill=(*ink, 255), font=f_title)
        dr.text((x0, 180), a.en_sub, fill=(*pri_dk, 255), font=f_sub)
        # Delicate 1.5px editorial accent rule
        dr.rectangle([x0, 232, x0 + 82, 233], fill=(*pri, 200))

        out_p = BANNERS_OUT / f"{a.folder}_banner.png"
        im.convert("RGB").save(out_p, format="PNG", optimize=True)
        print(f"  ✓ #{a.num} {a.en_title:12s} | {out_p.name} ({W}x{H})", flush=True)


def build_editorial_strip_gif():
    """Build clean wide horizontal editorial showcase GIF strip for #121-#130."""
    PREV_DIR.mkdir(parents=True, exist_ok=True)
    TILE, GAP, PAD = 116, 10, 16
    LBL_H = 30
    W = PAD * 2 + 10 * TILE + 9 * GAP
    H = PAD * 2 + TILE + LBL_H

    stage_tiles = []
    for a in EDITORIAL_ANIMALS:
        sdir = ASSETS_ED_DIR / a.folder / "sprites"
        tbg = _hex_rgb(a.tint)
        row = []
        for s in range(6):
            sp = Image.open(sdir / f"stage_{s}.png").convert("RGBA")
            sp.thumbnail((TILE - 12, TILE - 12), Image.Resampling.LANCZOS)
            cell = Image.new("RGBA", (TILE, TILE), (*tbg, 255))
            cell.alpha_composite(sp, ((TILE - sp.width) // 2, (TILE - sp.height) // 2))
            row.append(cell.convert("RGB"))
        stage_tiles.append(row)

    mask = Image.new("L", (TILE, TILE), 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, TILE - 1, TILE - 1], radius=14, fill=255)
    base = Image.new("RGB", (W, H), (255, 255, 255))
    bdr = ImageDraw.Draw(base)
    bdr.rounded_rectangle([1, 1, W - 2, H - 2], radius=18, fill=(255, 255, 255), outline=(226, 232, 240), width=2)
    f_lbl = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 11)

    for i, a in enumerate(EDITORIAL_ANIMALS):
        x = PAD + i * (TILE + GAP)
        pri = _hex_rgb(a.primary)
        ink = _hex_rgb(a.ink)
        bdr.rounded_rectangle([x - 1, PAD - 1, x + TILE, PAD + TILE], radius=15, outline=pri, width=2)
        txt = f"{a.num} {a.en_title}"
        tw = bdr.textbbox((0, 0), txt, font=f_lbl)[2]
        bdr.text((x + (TILE - tw) // 2, PAD + TILE + 8), txt, fill=ink, font=f_lbl)

    seq = [0, 1, 2, 3, 4, 5, 5, 5, 4, 3, 2, 1]
    durs = [520, 480, 480, 480, 520, 600, 600, 720, 340, 300, 300, 340]
    frames = []
    for stg in seq:
        fr = base.copy()
        for i in range(10):
            fr.paste(stage_tiles[i][stg], (PAD + i * (TILE + GAP), PAD), mask)
        frames.append(fr.quantize(colors=256, method=Image.Quantize.MEDIANCUT, dither=Image.Dither.FLOYDSTEINBERG))

    out_gif = PREV_DIR / "editorial_animals_121_130_strip.gif"
    frames[0].save(out_gif, save_all=True, append_images=frames[1:], duration=durs, loop=0, optimize=True)
    print(f"  ✓ Strip GIF ready: {out_gif} ({out_gif.stat().st_size:,} B, {W}x{H})", flush=True)


def main():
    rep = verify_editorial_contrast()
    print(f"=== MONOCHROME CONTRAST VERIFIED: 10/10 PASS (min ink/tint={min(r['ink_tint'] for r in rep)}:1) ===", flush=True)
    generate_soft_chime_wav()
    fetch_and_render_lucide_15()
    render_editorial_banners()
    build_editorial_strip_gif()
    print("\n✓ VERSION 2 EDITORIAL ASSETS READY!", flush=True)


if __name__ == "__main__":
    main()
