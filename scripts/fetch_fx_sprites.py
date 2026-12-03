"""
fetch_fx_sprites.py — Download crisp open-API transparent PNG FX sprites (96x96 RGBA)
for the v5.0 Rich VBA FX Engine across all 19 templates (#102-#120).

Primary source: Google Noto Emoji official high-res PNGs (128x128 RGBA, Apache-2.0,
https://github.com/googlefonts/noto-emoji) + Twemoji / Fluent fallback, normalized to
96x96 crisp RGBA with optional bright luminous outer glow for Dark Mode (#103, #115).
"""
from __future__ import annotations

import urllib.request
from pathlib import Path

import numpy as np
from PIL import Image, ImageFilter

ROOT = Path(__file__).resolve().parent.parent
FX_DIR = ROOT / "assets" / "fx_sprites"
UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) HabitTracker-v5.0"}

# Curated open-API emoji PNGs (name -> Unicode hex codepoint for Noto Emoji PNG 128x128)
FX_SPRITES: dict[str, tuple[str, bool]] = {
    # (noto_codepoint, add_darkmode_glow)
    "high_voltage":    ("26a1", False),
    "fire":            ("1f525", False),
    "sparkles":        ("2728", False),
    "sparkles_glow":   ("2728", True),
    "shooting_star":   ("1f320", True),
    "glowing_star":    ("1f31f", True),
    "musical_notes":   ("1f3b6", True),
    "bubbles":         ("1fae7", False),
    "cherry_blossom":  ("1f338", False),
    "four_leaf_clover":("1f340", False),
    "herb":            ("1f33f", False),
    "sun":             ("2600", False),
    "droplet":         ("1f4a7", False),
    "water_wave":      ("1f30a", False),
    "purple_heart":    ("1f49c", True),
    "sparkling_heart": ("1f496", False),
    "ghost":           ("1f47b", True),
    "crescent_moon":   ("1f319", True),
    "crossed_swords":  ("2694", False),
    "crown":           ("1f451", False),
    "hibiscus":        ("1f33a", False),
    "ribbon":          ("1f380", False),
    "maple_leaf":      ("1f341", False),
    "lantern":         ("1f3ee", False),
    "party_popper":    ("1f389", False),
    "confetti_ball":   ("1f38a", False),
    "shield":          ("1f6e1", False),
    "gem_stone":       ("1f48e", False),
    "cloud":           ("2601", False),
    "comet":           ("2604", True),
    "collision":       ("1f4a5", False),
    "butterfly":       ("1f98b", False),
    "shell":           ("1f41a", False),
    "compass":         ("1f9ed", False),
}

# Mapping of each #102-#120 theme slug -> 4 signature FX PNG names
THEME_FX_POOL: dict[str, list[str]] = {
    "chii_cloud_dreamland":  ["cloud", "bubbles", "sparkles", "glowing_star"],
    "hachi_starry_midnight": ["shooting_star", "musical_notes", "glowing_star", "comet"],
    "usagi_yaha_popart":     ["party_popper", "collision", "sparkles", "glowing_star"],
    "momo_velvet_y2k":       ["purple_heart", "butterfly", "sparkles_glow", "gem_stone"],
    "kuri_golden_sunset":    ["maple_leaf", "lantern", "sparkles", "glowing_star"],
    "rakko_royal_chronicle": ["crossed_swords", "crown", "shield", "sparkles"],
    "shisa_okinawa_beach":   ["water_wave", "hibiscus", "shell", "sparkles"],
    "kani_vintage_manga":    ["ribbon", "sparkling_heart", "cherry_blossom", "sparkles"],
    "chii_allstars_finale":  ["confetti_ball", "party_popper", "crown", "glowing_star"],
    "pkm_pikachu":         ["high_voltage", "sparkles", "glowing_star", "collision"],
    "pkm_charmander":      ["fire", "comet", "sparkles", "glowing_star"],
    "pkm_bulbasaur":       ["cherry_blossom", "four_leaf_clover", "herb", "sun"],
    "pkm_squirtle":        ["water_wave", "droplet", "bubbles", "sparkles"],
    "pkm_gengar":          ["ghost", "purple_heart", "sparkles_glow", "crescent_moon"],
    "pkm_azumarill":       ["bubbles", "sparkling_heart", "droplet", "sparkles"],
    "pkm_blissey":         ["sparkling_heart", "ribbon", "sparkles", "glowing_star"],
    "pkm_aggron":          ["shield", "gem_stone", "high_voltage", "sparkles"],
    "pkm_swampert":        ["water_wave", "droplet", "compass", "sparkles"],
    "pkm_serperior":       ["crown", "four_leaf_clover", "gem_stone", "sparkles"],
}


def _download_emoji_png(cp: str) -> Image.Image:
    urls = [
        f"https://raw.githubusercontent.com/googlefonts/noto-emoji/main/png/128/emoji_u{cp}.png",
        f"https://cdn.jsdelivr.net/gh/twitter/twemoji@14.0.2/assets/72x72/{cp}.png",
    ]
    last_err = None
    for u in urls:
        try:
            req = urllib.request.Request(u, headers=UA)
            with urllib.request.urlopen(req, timeout=15) as r:
                from io import BytesIO
                return Image.open(BytesIO(r.read())).convert("RGBA")
        except Exception as e:
            last_err = e
    raise RuntimeError(f"Failed to download emoji PNG {cp}: {last_err}")


def _normalize_fx_png(im: Image.Image, add_glow: bool) -> Image.Image:
    arr = np.array(im.convert("RGBA"))
    ys, xs = np.where(arr[:, :, 3] > 12)
    if len(xs):
        im = im.crop((max(0, int(xs.min()) - 2), max(0, int(ys.min()) - 2),
                      min(im.width, int(xs.max()) + 3), min(im.height, int(ys.max()) + 3)))
    sz = 82 if add_glow else 88
    sc = min(sz / max(1, im.width), sz / max(1, im.height))
    nw, nh = max(1, int(round(im.width * sc))), max(1, int(round(im.height * sc)))
    r = im.resize((nw, nh), Image.Resampling.LANCZOS)
    canvas = Image.new("RGBA", (96, 96), (0, 0, 0, 0))
    ox, oy = (96 - nw) // 2, (96 - nh) // 2

    if add_glow:
        # Soft luminous lavender-gold outer halo so Dark Mode (#103, #115) particles pop vividly!
        ga = Image.new("L", (96, 96), 0)
        ga.paste(r.split()[3], (ox, oy))
        ga = ga.filter(ImageFilter.MaxFilter(5)).filter(ImageFilter.GaussianBlur(radius=4))
        g_arr = np.zeros((96, 96, 4), dtype=np.uint8)
        g_arr[:, :, 0] = 248
        g_arr[:, :, 1] = 232
        g_arr[:, :, 2] = 255
        g_arr[:, :, 3] = np.clip(np.array(ga, dtype=np.float32) * 0.72, 0, 255).astype(np.uint8)
        canvas = Image.alpha_composite(canvas, Image.fromarray(g_arr, mode="RGBA"))

    canvas.alpha_composite(r, (ox, oy))
    return canvas


def main():
    FX_DIR.mkdir(parents=True, exist_ok=True)
    ok = 0
    for name, (cp, glow) in FX_SPRITES.items():
        out_p = FX_DIR / f"{name}.png"
        im = _download_emoji_png(cp)
        norm = _normalize_fx_png(im, add_glow=glow)
        norm.save(out_p, optimize=True)
        ok += 1
        print(f"  ✓ {name:18s} (u{cp:5s}) -> {out_p.stat().st_size:5,d} B {'[DarkGlow]' if glow else ''}", flush=True)
    print(f"\nDownloaded & normalized {ok}/{len(FX_SPRITES)} open-API FX PNG sprites in {FX_DIR}!", flush=True)


if __name__ == "__main__":
    main()
