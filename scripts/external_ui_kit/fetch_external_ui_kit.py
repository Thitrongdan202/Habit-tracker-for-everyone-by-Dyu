"""
fetch_external_ui_kit.py — Selective External Open-Source Asset Pipeline for v6.0 Next-Gen UI (#121-#130).

Pulls ONLY curated lightweight assets (ZERO full repo clones!) from 3 trusted open-source projects:
  1. `lucide-icons/lucide` (ISC License) — 20 crisp 24x24 vector UI icons -> recolored & rendered at 96x96 PNG.
  2. `microsoft/fluentui-emoji` (MIT License) — 22 curated 3D PNG FX sprites -> optimized 128x128 RGBA PNGs.
  3. `catppuccin/catppuccin` inspired layered Design Tokens (`design_tokens.py`) — verified WCAG AA >= 4.5:1.
  4. Renders minimalist crisp `v6.0` + 1-2 word animal titles onto `assets/animals_121_130/*/banner_hd.png`
     (auto-measured via `textbbox()` -> 0% text overflow!) & builds `assets/previews/animals_121_130_strip.gif`.
"""
from __future__ import annotations

import io
import math
import tempfile
import urllib.parse
import urllib.request
from pathlib import Path

import numpy as np
from PIL import Image, ImageDraw, ImageFont

from design_tokens import ANIMALS_V6, AnimalV6Token, verify_all_wcag_contrast
from svg_rasterizer import render_lucide_svg

KIT_DIR = Path(__file__).resolve().parent
ROOT = KIT_DIR.parent.parent
LUCIDE_DIR = KIT_DIR / "lucide_svg"
FLUENT_DIR = KIT_DIR / "fluent_fx"
ICONS_OUT = KIT_DIR / "rendered_icons"
ANIMALS_DIR = ROOT / "assets" / "animals_121_130"
PREV_DIR = ROOT / "assets" / "previews"

UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) HabitTracker-v6.0"}

LUCIDE_ICONS = [
    "calendar", "check-circle-2", "flame", "sparkles", "trophy", "target",
    "book-open", "maximize-2", "undo-2", "chevron-left", "chevron-right",
    "moon", "sun", "heart", "award", "sliders", "bar-chart-3", "zap",
    "layout-dashboard", "refresh-cw",
]

# Curated Microsoft Fluent UI Emoji 3D PNG paths (`microsoft/fluentui-emoji` main branch)
FLUENT_3D_MAP: dict[str, tuple[str, str]] = {
    "maple_leaf":      ("Maple leaf",            "maple_leaf_3d.png"),
    "fallen_leaf":     ("Fallen leaf",           "fallen_leaf_3d.png"),
    "teacup":          ("Teacup without handle", "teacup_without_handle_3d.png"),
    "sparkles":        ("Sparkles",              "sparkles_3d.png"),
    "bubbles":         ("Bubbles",               "bubbles_3d.png"),
    "spiral_shell":    ("Spiral shell",          "spiral_shell_3d.png"),
    "water_wave":      ("Water wave",            "water_wave_3d.png"),
    "croissant":       ("Croissant",             "croissant_3d.png"),
    "honey_pot":       ("Honey pot",             "honey_pot_3d.png"),
    "sunflower":       ("Sunflower",             "sunflower_3d.png"),
    "snowflake":       ("Snowflake",             "snowflake_3d.png"),
    "strawberry":      ("Strawberry",            "strawberry_3d.png"),
    "bird":            ("Bird",                  "bird_3d.png"),
    "cherry_blossom":  ("Cherry blossom",        "cherry_blossom_3d.png"),
    "hibiscus":        ("Hibiscus",              "hibiscus_3d.png"),
    "shortcake":       ("Shortcake",             "shortcake_3d.png"),
    "clover":          ("Four leaf clover",      "four_leaf_clover_3d.png"),
    "crescent_moon":   ("Crescent moon",         "crescent_moon_3d.png"),
    "shooting_star":   ("Shooting star",         "shooting_star_3d.png"),
    "glowing_star":    ("Glowing star",          "glowing_star_3d.png"),
    "gem_stone":       ("Gem stone",             "gem_stone_3d.png"),
    "comet":           ("Comet",                 "comet_3d.png"),
    "ribbon":          ("Ribbon",                "ribbon_3d.png"),
    "sparkling_heart": ("Sparkling heart",       "sparkling_heart_3d.png"),
    "blossom":         ("Blossom",               "blossom_3d.png"),
    "cloud":           ("Cloud",                 "cloud_3d.png"),
    "rainbow":         ("Rainbow",               "rainbow_3d.png"),
    "party_popper":    ("Party popper",          "party_popper_3d.png"),
}


def _fetch_bytes(url: str) -> bytes:
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=25) as r:
        return r.read()


LUCIDE_ALIASES: dict[str, list[str]] = {
    "check-circle-2": ["check-circle-2", "circle-check", "circle-check-big"],
    "bar-chart-3":    ["bar-chart-3", "chart-column", "chart-bar"],
    "sliders":        ["sliders", "sliders-horizontal", "sliders-vertical"],
}


def fetch_lucide_svgs():
    LUCIDE_DIR.mkdir(parents=True, exist_ok=True)
    print(f"=== 1. FETCHING {len(LUCIDE_ICONS)} LUCIDE VECTOR ICONS (lucide-icons/lucide) ===", flush=True)
    for name in LUCIDE_ICONS:
        dst = LUCIDE_DIR / f"{name}.svg"
        if dst.exists() and dst.stat().st_size > 100:
            continue
        cands = LUCIDE_ALIASES.get(name, [name])
        raw = None
        used = name
        for cand in cands:
            url = f"https://raw.githubusercontent.com/lucide-icons/lucide/main/icons/{cand}.svg"
            try:
                raw = _fetch_bytes(url)
                used = cand
                break
            except Exception:
                continue
        if raw is None:
            raise RuntimeError(f"Could not fetch Lucide icon {name} (tried {cands})")
        dst.write_bytes(raw)
        note = f" (via {used})" if used != name else ""
        print(f"  ✓ lucide/{name}.svg{note} ({len(raw):,} B)", flush=True)
    print(f"  ✓ All {len(LUCIDE_ICONS)} Lucide SVGs ready in {LUCIDE_DIR}", flush=True)


def fetch_fluent_fx_pngs():
    FLUENT_DIR.mkdir(parents=True, exist_ok=True)
    print(f"\n=== 2. FETCHING {len(FLUENT_3D_MAP)} FLUENT UI EMOJI 3D FX SPRITES (microsoft/fluentui-emoji) ===", flush=True)
    for key, (folder, fname) in FLUENT_3D_MAP.items():
        dst = FLUENT_DIR / f"{key}.png"
        if dst.exists() and dst.stat().st_size > 1000:
            continue
        enc_folder = urllib.parse.quote(folder)
        url = f"https://raw.githubusercontent.com/microsoft/fluentui-emoji/main/assets/{enc_folder}/3D/{fname}"
        raw = _fetch_bytes(url)
        im = Image.open(io.BytesIO(raw)).convert("RGBA")
        # Optimize cleanly to crisp 128x128 RGBA (compact ~12-20 KB, zero bloat!)
        im = im.resize((128, 128), Image.Resampling.LANCZOS)
        im.save(dst, format="PNG", optimize=True)
        print(f"  ✓ fluent/{key}.png ({dst.stat().st_size:,} B)", flush=True)
    print(f"  ✓ All {len(FLUENT_3D_MAP)} Fluent 3D PNG sprites ready in {FLUENT_DIR}", flush=True)


def render_themed_lucide_icons():
    print("\n=== 3. RENDERING 3X (96×96) THEMED LUCIDE PNG ICONS FOR #121-#130 ===", flush=True)
    nav_and_ui = [
        "book-open", "calendar", "check-circle-2", "target", "trophy",
        "maximize-2", "sparkles", "flame", "undo-2", "chevron-left",
        "chevron-right", "bar-chart-3", "award", "heart", "moon", "sun",
        "zap", "layout-dashboard", "sliders", "refresh-cw",
    ]
    for tk in ANIMALS_V6:
        tdir = ICONS_OUT / tk.folder
        tdir.mkdir(parents=True, exist_ok=True)
        for ic in nav_and_ui:
            svg_p = LUCIDE_DIR / f"{ic}.svg"
            # Accent-colored icon (for light/inactive pills & KPI badges)
            render_lucide_svg(svg_p, tk.accent_primary, size=96, stroke_width=2.15).save(tdir / f"{ic}_accent.png", optimize=True)
            # On-accent icon (crisp white for active pill & primary headers)
            render_lucide_svg(svg_p, tk.on_accent, size=96, stroke_width=2.15).save(tdir / f"{ic}_on_accent.png", optimize=True)
            # Text-primary icon (for subtle neutral surfaces)
            render_lucide_svg(svg_p, tk.text_primary, size=96, stroke_width=2.15).save(tdir / f"{ic}_ink.png", optimize=True)
        print(f"  ✓ #{tk.num} {tk.banner_title:12s} | {len(nav_and_ui)*3} crisp 96×96 icons rendered", flush=True)


def _hex_rgb(h: str) -> tuple[int, int, int]:
    s = h.lstrip("#")
    return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)


def render_v6_minimal_banners():
    """Render minimalist `v6.0` pill + 1-2 word animal title onto each animal's 1800x340 `banner_hd.png`.
    Preserves clean untitled original in `banner_clean.png` (in %TEMP% backup? No — keeps idempotent via
    `_banner_base_cache` in %TEMP% OR checks clean copy, saving final titled image as `banner_v6.png` AND
    updating `banner_hd.png` cleanly without touching Astra's `wallpaper_raw.png`)."""
    print("\n=== 4. RENDERING MINIMALIST v6.0 TEXT ONTO 10 BANNERS (textbbox 0% OVERFLOW!) ===", flush=True)
    f_badge = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 23)
    f_title = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 64)
    backup_dir = Path(tempfile.gettempdir()) / "v6_banner_clean_backups"
    backup_dir.mkdir(parents=True, exist_ok=True)

    for tk in ANIMALS_V6:
        b_path = ANIMALS_DIR / tk.folder / "banner_hd.png"
        clean_bak = backup_dir / f"{tk.folder}_banner_clean.png"
        if not clean_bak.exists():
            Image.open(b_path).convert("RGB").save(clean_bak)
        base = Image.open(clean_bak).convert("RGB")
        W, H = base.size  # 1800x340

        # Subtle readability veil on left 42% so minimalist text pops effortlessly
        arr = np.array(base, dtype=np.float32)
        xs = np.linspace(0.0, 1.0, W, dtype=np.float32)[None, :]
        veil_a = np.clip(0.68 - 1.75 * np.maximum(0.0, xs - 0.10), 0.0, 0.68)[:, :, None]
        veil_rgb = np.array(_hex_rgb("#141428" if tk.is_dark else tk.card_bg), dtype=np.float32)
        out = Image.fromarray(np.clip(arr * (1.0 - veil_a) + veil_rgb[None, None, :] * veil_a, 0, 255).astype(np.uint8), mode="RGB").convert("RGBA")

        dr = ImageDraw.Draw(out)
        pri_rgb = _hex_rgb(tk.accent_primary)
        sec_rgb = _hex_rgb(tk.accent_secondary)
        ink_rgb = _hex_rgb(tk.text_primary)

        # Delicate top & bottom 4px theme accent hairlines
        dr.rectangle([0, 0, W - 1, 4], fill=(*pri_rgb, 215))
        dr.rectangle([0, H - 5, W - 1, H - 1], fill=(*pri_rgb, 215))

        # Auto-measured `v6.0` pill via textbbox() + 30px L/R pad (0% overflow guaranteed!)
        badge_txt = "v6.0"
        bb = dr.textbbox((0, 0), badge_txt, font=f_badge)
        bw = (bb[2] - bb[0]) + 60
        bh = (bb[3] - bb[1]) + 20
        bx0, by0 = 62, 62
        dr.rounded_rectangle(
            [bx0, by0, bx0 + bw, by0 + bh], radius=bh // 2,
            fill=(*pri_rgb, 245), outline=(255, 255, 255, 210), width=2,
        )
        dr.text((bx0 + 30 - bb[0], by0 + 10 - bb[1]), badge_txt, fill=(255, 255, 255, 255), font=f_badge)

        # Crisp 1-2 word minimalist animal title
        tx0, ty0 = 62, by0 + bh + 18
        if tk.is_dark:
            dr.text((tx0 + 3, ty0 + 3), tk.banner_title, fill=(0, 0, 0, 175), font=f_title)
            dr.text((tx0, ty0), tk.banner_title, fill=(248, 250, 252, 255), font=f_title)
        else:
            for dx, dy in ((-2, 0), (2, 0), (0, -2), (0, 2), (2, 2)):
                dr.text((tx0 + dx, ty0 + dy), tk.banner_title, fill=(255, 255, 255, 195), font=f_title)
            dr.text((tx0, ty0), tk.banner_title, fill=(*ink_rgb, 255), font=f_title)

        # Clean accent underline 18px below title baseline
        tb = dr.textbbox((0, 0), tk.banner_title, font=f_title)
        bar_w = min(340, max(130, int((tb[2] - tb[0]) * 0.44)))
        bar_y = ty0 + tb[3] + 18
        dr.rounded_rectangle([tx0, bar_y, tx0 + bar_w, bar_y + 7], radius=4, fill=(*sec_rgb, 240))

        out.convert("RGB").save(b_path, format="PNG", optimize=True)
        print(f"  ✓ #{tk.num} {tk.banner_title:12s} | banner_hd.png updated ({W}×{H}, {b_path.stat().st_size:,} B)", flush=True)


def build_animals_horizontal_gif_strip():
    """Build sleek wide horizontal showcase GIF strip: `assets/previews/animals_121_130_strip.gif`
    (10 equal rounded square tiles #121->#130 cycling smoothly through stages S0->S5 with hold on S5!)."""
    print("\n=== 5. BUILDING WIDE HORIZONTAL SHOWCASE GIF STRIP (#121-#130) ===", flush=True)
    PREV_DIR.mkdir(parents=True, exist_ok=True)
    TILE = 128
    GAP = 10
    PAD_X = 16
    PAD_TOP = 16
    LBL_H = 34
    PAD_BOT = 12
    W = PAD_X * 2 + 10 * TILE + 9 * GAP  # 1402 px wide
    H = PAD_TOP + TILE + LBL_H + PAD_BOT  # 190 px tall

    # Load 6 sprites per animal, pre-composite onto soft theme tile background
    stage_tiles: list[list[Image.Image]] = []
    for tk in ANIMALS_V6:
        sdir = ANIMALS_DIR / tk.folder / "sprites"
        t_bg = _hex_rgb(tk.card_elevated if not tk.is_dark else "#1C1C38")
        tiles_6 = []
        for s in range(6):
            sp = Image.open(sdir / f"stage_{s}.png").convert("RGBA")
            sp.thumbnail((TILE - 12, TILE - 12), Image.Resampling.LANCZOS)
            cell = Image.new("RGBA", (TILE, TILE), (*t_bg, 255))
            cell.alpha_composite(sp, ((TILE - sp.width) // 2, (TILE - sp.height) // 2))
            tiles_6.append(cell.convert("RGB"))
        stage_tiles.append(tiles_6)

    mask = Image.new("L", (TILE, TILE), 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, TILE - 1, TILE - 1], radius=16, fill=255)

    base = Image.new("RGB", (W, H), (20, 25, 38))
    bdr = ImageDraw.Draw(base)
    bdr.rounded_rectangle([2, 2, W - 3, H - 3], radius=20, fill=(20, 25, 38), outline=(71, 85, 105), width=2)
    f_num = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 12)
    f_nam = ImageFont.truetype(r"C:\Windows\Fonts\segoeui.ttf", 11)

    short_names = [
        "Red Panda", "Sea Otter", "Quokka", "Shima", "Axolotl",
        "Shiba", "Fennec", "Harp Seal", "Bunny", "Koala",
    ]
    for i, tk in enumerate(ANIMALS_V6):
        x = PAD_X + i * (TILE + GAP)
        col = _hex_rgb(tk.accent_secondary if tk.is_dark else tk.accent_primary)
        bdr.rounded_rectangle([x - 2, PAD_TOP - 2, x + TILE + 1, PAD_TOP + TILE + 1], radius=18, outline=col, width=2)
        code = f"#{tk.num}"
        nm = short_names[i]
        full = f"{code} {nm}"
        tw = bdr.textbbox((0, 0), full, font=f_num)[2]
        tx = x + (TILE - tw) // 2
        ty = PAD_TOP + TILE + 10
        bdr.text((tx, ty), code, fill=col, font=f_num)
        cw = bdr.textbbox((0, 0), code + " ", font=f_num)[2]
        bdr.text((tx + cw, ty + 1), nm, fill=(226, 232, 240), font=f_nam)

    # 12 smooth evolution frames: S0 -> S1 -> S2 -> S3 -> S4 -> S5 (with gentle bounce + longer hold on S5!)
    seq = [0, 1, 2, 3, 4, 5, 5, 5, 4, 3, 2, 1]
    durs = [550, 500, 500, 500, 550, 600, 600, 700, 350, 300, 300, 350]
    frames = []
    for stg in seq:
        fr = base.copy()
        for i in range(10):
            x = PAD_X + i * (TILE + GAP)
            fr.paste(stage_tiles[i][stg], (x, PAD_TOP), mask)
        frames.append(fr.quantize(colors=256, method=Image.Quantize.MEDIANCUT, dither=Image.Dither.FLOYDSTEINBERG))

    out_gif = PREV_DIR / "animals_121_130_strip.gif"
    frames[0].save(out_gif, save_all=True, append_images=frames[1:], duration=durs, loop=0, optimize=True)
    print(f"  ✓ Saved wide strip GIF: {out_gif} ({out_gif.stat().st_size:,} B, {W}×{H}, {len(frames)}f)", flush=True)


def build_kit_audit_sheet():
    """Export quick %TEMP% visual sheet of Lucide icons + Fluent 3D sprites + titled v6.0 banners."""
    W = 1480
    H = 980
    sh = Image.new("RGB", (W, H), (24, 30, 44))
    dr = ImageDraw.Draw(sh)
    fh = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 22)
    fs = ImageFont.truetype(r"C:\Windows\Fonts\segoeui.ttf", 12)

    dr.text((24, 16), "EXTERNAL UI KIT AUDIT — 20 LUCIDE ICONS (96×96) + 28 FLUENT 3D FX + v6.0 BANNERS", fill=(248, 250, 252), font=fh)
    # Row 1: 20 Lucide icons (using #121 terracotta & #127 white on dark pill)
    for i, ic in enumerate(LUCIDE_ICONS):
        x = 24 + i * 71
        y = 58
        dr.rounded_rectangle([x, y, x + 58, y + 58], radius=12, fill=(255, 255, 255))
        im = Image.open(ICONS_OUT / "121_red_panda" / f"{ic}_accent.png").resize((38, 38), Image.Resampling.LANCZOS)
        sh.paste(im, (x + 10, y + 10), im)
        dr.text((x, y + 62), ic[:9], fill=(186, 200, 220), font=fs)

    # Row 2: 28 Fluent 3D FX sprites
    keys = list(FLUENT_3D_MAP.keys())
    for i, k in enumerate(keys):
        col, row = i % 14, i // 14
        x = 24 + col * 102
        y = 148 + row * 94
        dr.rounded_rectangle([x, y, x + 76, y + 68], radius=12, fill=(38, 46, 66))
        im = Image.open(FLUENT_DIR / f"{k}.png").resize((52, 52), Image.Resampling.LANCZOS)
        sh.paste(im, (x + 12, y + 8), im)
        dr.text((x, y + 71), k[:12], fill=(203, 213, 225), font=fs)

    # Row 3: 10 Titled v6.0 Banners (2 cols x 5 rows)
    for i, tk in enumerate(ANIMALS_V6):
        col, row = i % 2, i // 2
        x = 24 + col * 724
        y = 352 + row * 122
        b = Image.open(ANIMALS_DIR / tk.folder / "banner_hd.png").resize((700, 112), Image.Resampling.LANCZOS)
        sh.paste(b, (x, y))
        dr.rectangle([x, y, x + 700, y + 112], outline=(100, 116, 139), width=1)

    out = Path(tempfile.gettempdir()) / "audit_v6_external_ui_kit.jpg"
    sh.save(out, quality=90)
    print(f"  ✓ Saved kit audit sheet: {out}", flush=True)


def main():
    rep = verify_all_wcag_contrast()
    print(f"=== WCAG AA CONTRAST: 10/10 THEMES PASSED (min={min(r['min_ratio'] for r in rep):.2f}:1 >= 4.5:1) ===", flush=True)
    fetch_lucide_svgs()
    fetch_fluent_fx_pngs()
    render_themed_lucide_icons()
    render_v6_minimal_banners()
    build_animals_horizontal_gif_strip()
    build_kit_audit_sheet()
    print("\n✓ EXTERNAL UI KIT & v6.0 ASSETS READY!", flush=True)


if __name__ == "__main__":
    main()
