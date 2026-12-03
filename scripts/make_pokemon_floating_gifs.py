"""
make_pokemon_floating_gifs.py — Create 10 crisp floating animated Pokémon GIFs
(`assets/previews/pokemon/floating_111.gif` .. `floating_120.gif`, each <= 1.2 MB)
for Google Sheets `scripts/inject_pokemon_floating_gifs.gs`.

Priority 1: Local user files in `assets/custom_pokemon_media/{num}.gif` (or `.mp4`/`.webm` loop clip)
Priority 2: Ultra-smooth 16-frame floating badge GIF (220x220) rendered from our 800x800 Official
            PokéAPI Artwork + AI Specialty Poké Ball + animated elemental sparkle orbit!
"""
from __future__ import annotations

import math
import shutil
from pathlib import Path

from PIL import Image, ImageDraw

ROOT = Path(__file__).resolve().parent.parent
CUSTOM_DIR = ROOT / "assets" / "custom_pokemon_media"
ASSETS_DIR = ROOT / "assets"
GIF_DIR = ASSETS_DIR / "previews" / "pokemon"

SPECS = [
    (111, "pkm_pikachu",    (255, 251, 235), (220, 38, 38),  (250, 204, 21),  False),
    (112, "pkm_charmander", (255, 247, 237), (234, 88, 12),  (251, 146, 60),  False),
    (113, "pkm_bulbasaur",  (243, 250, 245), (21, 128, 61),  (236, 72, 153),  False),
    (114, "pkm_squirtle",   (240, 249, 255), (3, 105, 161),  (56, 189, 248),  False),
    (115, "pkm_gengar",     (21, 18, 38),    (168, 85, 247), (244, 63, 94),   True),
    (116, "pkm_azumarill",  (240, 249, 255), (2, 132, 199),  (244, 114, 182), False),
    (117, "pkm_blissey",    (255, 249, 251), (219, 39, 119), (250, 204, 21),  False),
    (118, "pkm_aggron",     (241, 245, 249), (51, 65, 85),   (56, 189, 248),  False),
    (119, "pkm_swampert",   (240, 249, 255), (2, 132, 199),  (249, 115, 22),  False),
    (120, "pkm_serperior",  (255, 253, 245), (4, 120, 87),   (217, 119, 6),   False),
]


def _draw_star(dr: ImageDraw.ImageDraw, cx: float, cy: float, r: float, fill: tuple):
    pts = []
    for k in range(8):
        a = k * math.pi / 4.0
        rad = r if k % 2 == 0 else r * 0.30
        pts.append((cx + math.cos(a) * rad, cy + math.sin(a) * rad))
    dr.polygon(pts, fill=fill)


def build_floating_gif(num: int, slug: str, bg_rgb: tuple, pri: tuple, sec: tuple, is_dark: bool) -> Path:
    GIF_DIR.mkdir(parents=True, exist_ok=True)
    out_p = GIF_DIR / f"floating_{num}.gif"

    # Priority 1: Local user custom GIF if present
    if CUSTOM_DIR.exists():
        cand = CUSTOM_DIR / f"{num}.gif"
        if cand.exists() and cand.stat().st_size <= 1_200_000:
            shutil.copy2(cand, out_p)
            return out_p

    # Priority 2: Smooth 16-frame 220x220 floating circular emblem GIF cycling S2 -> S4 -> S5 + Poké Ball wink!
    S = 220
    # Use signature iconic stages: S2 (Starter/Iconic), S5 (Ultimate MAX + Aura), S0 (AI Poké Ball)
    sp_a = Image.open(ASSETS_DIR / slug / "stage_2.png").convert("RGBA").resize((156, 156), Image.Resampling.LANCZOS)
    sp_b = Image.open(ASSETS_DIR / slug / "stage_4.png").convert("RGBA").resize((156, 156), Image.Resampling.LANCZOS)
    sp_c = Image.open(ASSETS_DIR / slug / "stage_5.png").convert("RGBA").resize((162, 162), Image.Resampling.LANCZOS)
    sp_0 = Image.open(ASSETS_DIR / slug / "stage_0.png").convert("RGBA").resize((136, 136), Image.Resampling.LANCZOS)
    seq = [sp_0] * 3 + [sp_a] * 4 + [sp_b] * 4 + [sp_c] * 5  # 16 smooth frames (~2.8s loop)

    frames = []
    durations = []
    for idx, sp in enumerate(seq):
        im = Image.new("RGBA", (S, S), (*bg_rgb, 255))
        dr = ImageDraw.Draw(im)
        # Sleek circular collector medallion badge
        card_c = (34, 28, 61, 255) if is_dark else (255, 255, 255, 255)
        dr.ellipse([8, 8, S - 9, S - 9], fill=card_c, outline=(*pri, 255), width=5)
        dr.ellipse([15, 15, S - 16, S - 16], outline=(*sec, 195), width=2)

        # Gentle sinusoidal bobbing float
        dy = int(round(math.sin(idx * math.pi / 4.0) * 6.0))
        ox = (S - sp.width) // 2
        oy = (S - sp.height) // 2 + dy
        im.alpha_composite(sp, (ox, oy))

        # Orbiting 4 elemental sparkles around the medallion perimeter
        for k in range(4):
            ang = idx * 0.42 + k * (math.pi / 2.0)
            px = S / 2.0 + math.cos(ang) * 86.0
            py = S / 2.0 + math.sin(ang) * 86.0
            col = (*sec, 245) if k % 2 == 0 else (*pri, 235)
            _draw_star(dr, px, py, 7.5 if (idx + k) % 2 == 0 else 5.0, col)

        frames.append(im.convert("RGB").quantize(colors=128, method=Image.Quantize.MEDIANCUT, dither=Image.Dither.NONE))
        durations.append(160 if idx < 11 else 210)

    frames[0].save(out_p, save_all=True, append_images=frames[1:], duration=durations, loop=0, optimize=True)
    assert out_p.stat().st_size <= 1_200_000, f"{out_p.name} exceeded 1.2 MB!"
    return out_p


def main():
    print("=== GENERATING 10 FLOATING POKÉMON GIFs (#111-#120, <= 1.2 MB) ===", flush=True)
    for num, slug, bg_rgb, pri, sec, is_dark in SPECS:
        p = build_floating_gif(num, slug, bg_rgb, pri, sec, is_dark)
        print(f"  ✓ {p.name:18s} ({p.stat().st_size / 1024.0:6.1f} KB)", flush=True)


if __name__ == "__main__":
    main()
