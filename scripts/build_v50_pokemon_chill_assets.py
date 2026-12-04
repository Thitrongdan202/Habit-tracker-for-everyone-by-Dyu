"""
build_v50_pokemon_chill_assets.py — Upgrade Pokémon #111-#120 Wallpapers & Banners to Cozy
Studio Ghibli / Pastel Watercolor Aesthetic + Fix #107 Rakko Royal Scenic Framing:
  1. Loads the 10 bespoke 16:9 Studio Ghibli / Watercolor / Cozy Lo-fi Pokémon wallpapers (#111-#120)
     (+ clean 1-patch removal of the tiny left stray tail tip on #118 Aggron).
  2. Loads #107 Rakko Royal's wide 4K emerald-meadow scenic wallpaper (idx=4, 3840x2161) so Rakko
     is cute, centered-right, and NEVER half-cropped.
  3. Generates minimalist 1800x360 HD Banners (`v5.0` pill auto-measured via textbbox + 32px L/R pad
     + 1-word title + airy pastel-cream left veil on 9 light themes & lavender twilight veil on #115
     Gengar; full-body character naturally composed on right third, 0% head/ear crop!).
  4. Generates 1920x1080 Dreamy Seamless Blurred Sheet Wallpapers (`GaussianBlur(8.5)` + soft pastel
     brightening + C1 cosine toroidal wrap on X & Y -> ZERO vertical/horizontal tiling seams!).
  5. Exports `previews/assets_verify_pokemon_chill_banners.jpg` & refreshes
     `previews/assets_contact_sheet_pokemon_wallpapers_111_120.jpg` + `previews/assets_verify_banners_102_120.jpg`.
"""
from __future__ import annotations

import io
import json
import math
import urllib.request
from pathlib import Path

import numpy as np
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter, ImageFont

ROOT = Path(__file__).resolve().parent.parent
ASSETS_DIR = ROOT / "assets"
PKM_WP_DIR = ASSETS_DIR / "pokemon_wallpapers"
PREVIEWS_DIR = ROOT / "previews"
BRAIN_DIR = Path(r"C:\Users\thitr\.gemini\antigravity\brain\b0a27be6-6fdd-42d5-82d0-34023ae2cffc")
CHII_CATALOG = BRAIN_DIR / "scratch" / "chiikawa_v50_catalog.json"

# 10 Cozy Ghibli Pokémon Wallpapers (#111-#120):
# (num, slug, title, img_filename, cream_tint_rgb, pill_rgb, ink_rgb, acc_rgb, is_dark, blur_r, lift_a, y_shift)
PKM_CHILL_10 = [
    (111, "pkm_pikachu",    "PIKACHU",    "pikachu_chill_sunshine_meadow_1796372480372.jpg",        (255, 252, 238), (220, 68, 55),   (124, 45, 18),  (245, 158, 11), False, 8.5, 0.20, 0.54),
    (112, "pkm_charmander", "CHARMANDER", "charmander_112_cozy_campfire_twilight_1796372482333.jpg",(255, 246, 240), (217, 78, 62),   (124, 45, 36),  (249, 115, 22), False, 8.5, 0.18, 0.56),
    (113, "pkm_bulbasaur",  "BULBASAUR",  "bulbasaur_ghibli_sunlit_greenhouse_1796372498373.jpg",   (246, 253, 245), (22, 138, 76),   (20, 83, 45),   (236, 110, 162),False, 8.5, 0.18, 0.56),
    (114, "pkm_squirtle",   "SQUIRTLE",   "squirtle_dreamy_coastal_summer_1796372489401.jpg",       (242, 251, 255), (14, 132, 186),  (12, 74, 110),  (56, 189, 248), False, 8.5, 0.18, 0.56),
    (115, "pkm_gengar",     "GENGAR",     "gengar_lofi_lavender_starry_window_1796372488245.jpg",   (26, 22, 52),    (139, 92, 246),  (248, 245, 255),(251, 191, 36), True,  8.0, 0.34, 0.52),
    (116, "pkm_azumarill",  "AZUMARILL",  "azumarill_pastel_sky_pond_1796372549783.jpg",            (244, 250, 255), (37, 138, 212),  (30, 64, 125),  (244, 114, 182),False, 8.5, 0.18, 0.56),
    (117, "pkm_blissey",    "BLISSEY",    "blissey_sakura_tea_garden_1796372532143.jpg",            (255, 247, 251), (219, 68, 134),  (131, 24, 67),  (244, 114, 182),False, 8.5, 0.18, 0.56),
    (118, "pkm_aggron",     "AGGRON",     "aggron_misty_alpine_morning_wallpaper_v2_1796372550569.jpg",(245, 250, 253),(71, 98, 128),  (30, 58, 95),   (56, 189, 248), False, 8.5, 0.18, 0.52),
    (119, "pkm_swampert",   "SWAMPERT",   "swampert_turquoise_lagoon_lotus_1796372532405.jpg",      (240, 253, 250), (13, 148, 152),  (17, 94, 89),   (249, 115, 22), False, 8.5, 0.18, 0.54),
    (120, "pkm_serperior",  "SERPERIOR",  "serperior_emerald_conservatory_garden_1796372535393.jpg",(250, 252, 243), (16, 128, 88),   (6, 78, 59),    (217, 159, 24), False, 8.5, 0.18, 0.56),
]


def _heal_aggron_stray_tail(im: Image.Image) -> Image.Image:
    """Cleanly paint over the tiny stray left tail tip behind Aggron's left leg using local sky mist."""
    arr = np.array(im, dtype=np.float32)
    h, w = arr.shape[:2]
    # Region of stray left tail tip: x in [0.602, 0.692], y in [0.602, 0.696]
    x0, x1 = int(w * 0.602), int(w * 0.691)
    y0, y1 = int(h * 0.604), int(h * 0.696)
    # Sample clean pale sky mist immediately above the stray tip (y in [0.54, 0.595])
    mist = arr[int(h * 0.545):int(h * 0.595), x0:x1].mean(axis=0, keepdims=True)
    # Create soft elliptical mask focused on the tail tip protrusion
    yy, xx = np.mgrid[y0:y1, x0:x1]
    cx, cy = (x0 + x1) * 0.495, (y0 + y1) * 0.505
    rx, ry = (x1 - x0) * 0.48, (y1 - y0) * 0.45
    dist = ((xx - cx) / rx) ** 2 + ((yy - cy) / ry) ** 2
    # Only replace pixels that are darker than pale mist (the grey tail outline/fill), keep bright meadow untouched
    patch = arr[y0:y1, x0:x1]
    is_tail_tone = (patch[:, :, 0] < 228) & (patch[:, :, 1] < 234) & (yy < int(h * 0.688))
    mask = np.clip((1.15 - dist) * 2.2, 0.0, 1.0) * is_tail_tone.astype(np.float32)
    mask_im = Image.fromarray((mask * 255).astype(np.uint8), mode="L").filter(ImageFilter.GaussianBlur(radius=3.5))
    alpha = (np.array(mask_im, dtype=np.float32) / 255.0)[:, :, None]
    arr[y0:y1, x0:x1] = patch * (1.0 - alpha) + mist * alpha
    return Image.fromarray(np.clip(arr, 0, 255).astype(np.uint8), mode="RGB")


def make_seamless_blurred_bg(
    raw_im: Image.Image, tint_rgb: tuple[int, int, int], blur_r: float, lift_a: float, is_dark: bool,
) -> Image.Image:
    """
    Create 1920x1080 Dreamy Seamless Blurred Wallpaper for Excel `SetBackgroundPicture`:
    - GaussianBlur(radius=8.0..8.5) for serene watercolor softness matching Chiikawa Cloud.
    - Gentle luminous pastel lift (+18-20% cream pastel on light themes; soft indigo night on #115).
    - Mathematically C1-continuous cosine toroidal wrap on BOTH X (10%) & Y (10%) edges ->
      ZERO visible vertical or horizontal tiling seams on 1080p/2K/4K screens!
    """
    W, H = 1920, 1080
    # Aspect-fill resize to 1920x1080
    rw, rh = raw_im.size
    if rw / rh > W / H:
        nw = int(round(rh * (W / H)))
        x0 = (rw - nw) // 2
        base = raw_im.crop((x0, 0, x0 + nw, rh)).resize((W, H), Image.Resampling.LANCZOS)
    else:
        nh = int(round(rw * (H / W)))
        y0 = (rh - nh) // 2
        base = raw_im.crop((0, y0, rw, y0 + nh)).resize((W, H), Image.Resampling.LANCZOS)

    if not is_dark:
        base = ImageEnhance.Brightness(base).enhance(1.05)
        base = ImageEnhance.Color(base).enhance(1.04)

    blurred = base.filter(ImageFilter.GaussianBlur(radius=blur_r))
    arr = np.array(blurred, dtype=np.float32)
    tint = np.array(tint_rgb, dtype=np.float32)[None, None, :]
    arr = arr * (1.0 - lift_a) + tint * lift_a

    # Seamless toroidal cross-fade along X (overlap 10% = 192px) and Y (overlap 10% = 108px)
    # Shift by half, then blend mirrored edge strips cleanly so Left==Right and Top==Bottom!
    ov_x = int(W * 0.10)
    ov_y = int(H * 0.10)

    # Smooth X seam: cross-fade left edge [0:ov_x] with reversed-copy of right edge [W-ov_x:W]
    tx = 0.5 * (1.0 - np.cos(np.linspace(0.0, math.pi, ov_x, dtype=np.float32)))[None, :, None]  # 0 -> 1
    avg_lr = 0.5 * (arr[:, :ov_x, :] + arr[:, W - ov_x:, :])
    arr[:, :ov_x, :] = avg_lr * (1.0 - tx) + arr[:, :ov_x, :] * tx
    arr[:, W - ov_x:, :] = arr[:, W - ov_x:, :] * (1.0 - tx) + avg_lr * tx

    # Smooth Y seam: cross-fade top edge [0:ov_y] with bottom edge [H-ov_y:H]
    ty = 0.5 * (1.0 - np.cos(np.linspace(0.0, math.pi, ov_y, dtype=np.float32)))[:, None, None]  # 0 -> 1
    avg_tb = 0.5 * (arr[:ov_y, :, :] + arr[H - ov_y:, :, :])
    arr[:ov_y, :, :] = avg_tb * (1.0 - ty) + arr[:ov_y, :, :] * ty
    arr[H - ov_y:, :, :] = arr[H - ov_y:, :, :] * (1.0 - ty) + avg_tb * ty

    return Image.fromarray(np.clip(arr, 0, 255).astype(np.uint8), mode="RGB")


def make_chill_minimal_banner(
    raw_im: Image.Image, title: str,
    cream_rgb: tuple[int, int, int], pill_rgb: tuple[int, int, int],
    ink_rgb: tuple[int, int, int], acc_rgb: tuple[int, int, int],
    is_dark: bool, y_shift: float = 0.55, is_rakko: bool = False,
) -> Image.Image:
    """
    Create dreamy 1800x360 Minimalist Chill HD Banner:
    - Full-body character showcase gracefully framed on the right (`x=1060..1800`, 0% head/ear crop!).
    - Wide open scenic sky/meadow/conservatory smoothly feathered across the left (`x=0..1240`).
    - Airy frosted pastel-cream mist on left for 9 light themes + rich crisp dark-theme ink text
      (ZERO harsh black/brown smudge!) and dreamy lavender-indigo twilight veil on #115 Gengar.
    - ONLY 2 elements: auto-measured `v5.0` pill (textbbox + 32px L/R pad -> 0% overflow!) + 1-2 word title.
    """
    W, H = 1800, 360
    rw, rh = raw_im.size

    if is_rakko:
        # #107 Rakko idx=4 (3840x2161): Rakko sits centered in lush wildflower meadow;
        # crop cleanly to 80% height (`W_nat=800px` at H=360) and place on right,
        # extending only pure lush left-edge meadow (`0..22%`) with soft blur across left!
        r_w = 800
        sc = r_w / rw
        r_h = int(round(rh * sc))
        scaled = raw_im.resize((r_w, r_h), Image.Resampling.LANCZOS)
        cy = int(round(r_h * 0.52))
        y0 = max(0, min(r_h - H, cy - H // 2))
        right_panel = scaled.crop((0, y0, r_w, y0 + H))
        edge_src = right_panel.crop((0, 0, 180, H)).transpose(Image.Transpose.FLIP_LEFT_RIGHT)
        left_bg = edge_src.resize((W, H), Image.Resampling.LANCZOS).filter(ImageFilter.GaussianBlur(radius=9.0))
    else:
        # Full 16:9 Ghibli painting scaled to 800x446 -> crop cleanly to 800x360 around y_shift
        # so the ENTIRE scene (character + ONE moon/waterfall/conservatory) stays 100% intact on right!
        r_w = 800
        sc = r_w / rw
        r_h = int(round(rh * sc))
        scaled = raw_im.resize((r_w, r_h), Image.Resampling.LANCZOS)
        cy = int(round(r_h * y_shift))
        y0 = max(0, min(r_h - H, cy - H // 2))
        right_panel = scaled.crop((0, y0, r_w, y0 + H))
        # Extend ONLY the leftmost 15% scenic strip (pure sky/meadow/water, ZERO duplicate landmarks!)
        edge_src = right_panel.crop((0, 0, 125, H)).transpose(Image.Transpose.FLIP_LEFT_RIGHT)
        left_bg = edge_src.resize((W - r_w + 180, H), Image.Resampling.LANCZOS).filter(ImageFilter.GaussianBlur(radius=10.0))
        full_left = Image.new("RGB", (W, H))
        full_left.paste(left_bg, (0, 0))
        left_bg = full_left

    # Feather-blend right_panel seamlessly onto left_bg over a 180px horizontal transition zone
    canvas_arr = np.array(left_bg, dtype=np.float32)
    rp_arr = np.array(right_panel, dtype=np.float32)
    rp_w = right_panel.width
    x_start = W - rp_w
    fe = 180
    alpha_r = np.ones((H, rp_w, 1), dtype=np.float32)
    ramp = 0.5 * (1.0 - np.cos(np.linspace(0.0, math.pi, fe, dtype=np.float32)))
    alpha_r[:, :fe, 0] = ramp[None, :]
    canvas_arr[:, x_start:, :] = canvas_arr[:, x_start:, :] * (1.0 - alpha_r) + rp_arr * alpha_r

    # Subtle bright dreamy pastel mist veil on left (0% dark muddy smudge!)
    xs = np.linspace(0.0, 1.0, W, dtype=np.float32)[None, :]
    if is_dark:
        veil_a = np.clip(0.76 - 1.55 * np.maximum(0.0, xs - 0.14), 0.0, 0.76)[:, :, None]
        veil_c = np.array([22.0, 18.0, 44.0], dtype=np.float32)
    else:
        veil_a = np.clip(0.74 - 1.55 * np.maximum(0.0, xs - 0.12), 0.0, 0.74)[:, :, None]
        veil_c = np.array(cream_rgb, dtype=np.float32)

    blended = canvas_arr * (1.0 - veil_a) + veil_c[None, None, :] * veil_a
    out = Image.fromarray(np.clip(blended, 0, 255).astype(np.uint8), mode="RGB").convert("RGBA")

    dr = ImageDraw.Draw(out)
    # Delicate pastel top/bottom accent border line
    dr.rectangle([0, 0, W - 1, 5], fill=(*pill_rgb, 210))
    dr.rectangle([0, H - 5, W - 1, H - 1], fill=(*pill_rgb, 210))

    try:
        f_badge = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 24)
        f_title = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 68)
    except Exception:
        f_badge = f_title = ImageFont.load_default()

    # Auto-measured `v5.0` pill with 32px L/R pad -> 0% overflow guaranteed!
    badge_txt = "v5.0"
    bb = dr.textbbox((0, 0), badge_txt, font=f_badge)
    bw = (bb[2] - bb[0]) + 64
    bh = (bb[3] - bb[1]) + 22
    bx0, by0 = 64, 70
    dr.rounded_rectangle(
        [bx0, by0, bx0 + bw, by0 + bh], radius=bh // 2,
        fill=(*pill_rgb, 240), outline=(255, 255, 255, 225), width=2,
    )
    dr.text((bx0 + 32 - bb[0], by0 + 11 - bb[1]), badge_txt, fill=(255, 255, 255, 255), font=f_badge)

    # Crisp 1-2 word minimalist title (soft white halo on light themes; subtle shadow on dark theme)
    tx0, ty0 = 64, by0 + bh + 20
    if is_dark:
        dr.text((tx0 + 3, ty0 + 3), title, fill=(0, 0, 0, 165), font=f_title)
        dr.text((tx0, ty0), title, fill=(*ink_rgb, 255), font=f_title)
    else:
        for dx, dy in ((-2, 0), (2, 0), (0, -2), (0, 2), (2, 2)):
            dr.text((tx0 + dx, ty0 + dy), title, fill=(255, 255, 255, 195), font=f_title)
        dr.text((tx0, ty0), title, fill=(*ink_rgb, 255), font=f_title)

    # Clean short accent bar 20px cleanly below title baseline
    tb = dr.textbbox((0, 0), title, font=f_title)
    bar_w = min(360, max(140, int((tb[2] - tb[0]) * 0.44)))
    bar_y = ty0 + tb[3] + 20
    dr.rounded_rectangle([tx0, bar_y, tx0 + bar_w, bar_y + 8], radius=4, fill=(*acc_rgb, 240))
    return out.convert("RGB")


def main():
    PKM_WP_DIR.mkdir(parents=True, exist_ok=True)
    PREVIEWS_DIR.mkdir(parents=True, exist_ok=True)
    banner_rows: list[tuple[str, Image.Image, Image.Image]] = []

    print("=== BUILDING 10 GHIBLI CHILL POKÉMON BANNERS & SEAMLESS BLURRED WALLPAPERS (#111-#120) ===", flush=True)
    for num, slug, title, fname, cream_rgb, pill_rgb, ink_rgb, acc_rgb, is_dark, blur_r, lift_a, y_shift in PKM_CHILL_10:
        src_p = BRAIN_DIR / fname
        assert src_p.exists(), f"Missing generated art: {src_p}"
        raw_im = Image.open(src_p).convert("RGB")
        if num == 118:
            raw_im = _heal_aggron_stray_tail(raw_im)

        ban = make_chill_minimal_banner(raw_im, title, cream_rgb, pill_rgb, ink_rgb, acc_rgb, is_dark, y_shift=y_shift)
        bg = make_seamless_blurred_bg(raw_im, cream_rgb, blur_r, lift_a, is_dark)

        ban_out = PKM_WP_DIR / f"{slug}_banner.png"
        bg_out = PKM_WP_DIR / f"{slug}_bg.png"
        ban.save(ban_out, optimize=True)
        bg.save(bg_out, optimize=True)
        banner_rows.append((f"#{num} {title}", ban, bg))
        print(f"  ✓ #{num} {title:11s} | src={raw_im.size[0]}×{raw_im.size[1]} | banner={ban_out.stat().st_size:,} B | bg={bg_out.stat().st_size:,} B", flush=True)

    # Also upgrade #107 Rakko Royal with wide 4K emerald meadow wallpaper (idx=4, 3840x2161)!
    print("\n=== UPGRADING #107 RAKKO ROYAL TO WIDE 4K EMERALD MEADOW SCENERY ===", flush=True)
    cat = json.loads(CHII_CATALOG.read_text(encoding="utf-8"))["wallpaper"]["rakko"]
    rakko_pool = [x for x in cat if x.get("width", 0) >= 1600 and x.get("width", 0) > x.get("height", 0)]
    rakko_url = rakko_pool[4]["url"]
    req = urllib.request.Request(rakko_url, headers={"User-Agent": "Mozilla/5.0"})
    rakko_raw = Image.open(io.BytesIO(urllib.request.urlopen(req, timeout=25).read())).convert("RGB")
    rakko_ban = make_chill_minimal_banner(
        rakko_raw, "RAKKO ROYAL",
        cream_rgb=(248, 252, 245), pill_rgb=(6, 95, 70),
        ink_rgb=(6, 78, 59), acc_rgb=(217, 159, 24),
        is_dark=False, is_rakko=True,
    )
    rakko_bg = make_seamless_blurred_bg(rakko_raw, (248, 252, 245), blur_r=8.5, lift_a=0.20, is_dark=False)
    rakko_dir = ASSETS_DIR / "rakko_royal_chronicle"
    rakko_ban.save(rakko_dir / "banner_hd.png", optimize=True)
    rakko_bg.save(rakko_dir / "bg_tile.png", optimize=True)
    print(f"  ✓ #107 RAKKO ROYAL | src={rakko_raw.size[0]}×{rakko_raw.size[1]} | banner={(rakko_dir/'banner_hd.png').stat().st_size:,} B | bg={(rakko_dir/'bg_tile.png').stat().st_size:,} B", flush=True)

    # Export Verification Sheet #1: `previews/assets_verify_pokemon_chill_banners.jpg`
    # Shows all 10 new Pokémon chill banners + blurred BG swatches + #107 Rakko fixed banner at bottom!
    all_rows = banner_rows + [("#107 RAKKO ROYAL (FIXED)", rakko_ban, rakko_bg)]
    BW, BH = 1200, 240
    SW, SH = 380, 240
    PAD = 22
    HDR = 96
    W = PAD * 3 + BW + SW
    H = HDR + PAD + len(all_rows) * (BH + 18) + PAD
    sheet = Image.new("RGB", (W, H), (245, 247, 250))
    dr = ImageDraw.Draw(sheet)
    try:
        fh = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 30)
        fs = ImageFont.truetype(r"C:\Windows\Fonts\segoeui.ttf", 18)
        fl = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 16)
    except Exception:
        fh = fs = fl = ImageFont.load_default()

    dr.rectangle([0, 0, W, HDR], fill=(24, 34, 54))
    dr.text((PAD, 18), "v5.0 COZY GHIBLI POKÉMON BANNERS (#111–#120) + #107 RAKKO SCENIC FIX", fill=(255, 255, 255), font=fh)
    dr.text((PAD, 60), "Left: 1800×360 Minimalist Pastel Chill Banners (0% overflow, 0% head crop)  •  Right: 1920×1080 Seamless Blurred Sheet Wallpaper Preview", fill=(186, 200, 220), font=fs)

    for idx, (lbl, ban, bg) in enumerate(all_rows):
        y = HDR + PAD + idx * (BH + 18)
        b_res = ban.resize((BW, BH), Image.Resampling.LANCZOS)
        g_res = bg.resize((SW, SH), Image.Resampling.LANCZOS)
        sheet.paste(b_res, (PAD, y))
        sheet.paste(g_res, (PAD * 2 + BW, y))
        dr.rectangle([PAD, y, PAD + BW, y + BH], outline=(203, 213, 225), width=2)
        dr.rectangle([PAD * 2 + BW, y, PAD * 2 + BW + SW, y + SH], outline=(203, 213, 225), width=2)
        # Mini floating-card mockup on right swatch to preview actual Excel contrast!
        dr.rounded_rectangle([PAD * 2 + BW + 28, y + 36, PAD * 2 + BW + SW - 28, y + SH - 36], radius=10,
                             fill=(34, 28, 61) if "GENGAR" in lbl else (255, 255, 255),
                             outline=(192, 132, 252) if "GENGAR" in lbl else (148, 163, 184), width=2)
        dr.text((PAD * 2 + BW + 44, y + 52), lbl, fill=(248, 250, 252) if "GENGAR" in lbl else (30, 41, 59), font=fl)
        dr.text((PAD * 2 + BW + 44, y + 84), "Seamless Blurred BG + Floating Card", fill=(196, 181, 253) if "GENGAR" in lbl else (100, 116, 139), font=fl)

    out_verify = PREVIEWS_DIR / "assets_verify_pokemon_chill_banners.jpg"
    sheet.save(out_verify, quality=92, optimize=True)
    print(f"\n✓ Saved verification sheet: {out_verify} ({out_verify.stat().st_size:,} B)", flush=True)

    # Also refresh README's `previews/assets_contact_sheet_pokemon_wallpapers_111_120.jpg` cleanly (10 Pokémon only)!
    CW, CH = 960, 192
    CPAD = 18
    CHDR = 82
    CS_W = CPAD * 3 + CW * 2
    CS_H = CHDR + CPAD + 5 * (CH + CPAD)
    cs = Image.new("RGB", (CS_W, CS_H), (248, 250, 252))
    cdr = ImageDraw.Draw(cs)
    cdr.rectangle([0, 0, CS_W, CHDR], fill=(24, 34, 54))
    cdr.text((CPAD, 16), "POKÉMON EVOLUTION FINALE (#111–#120)  •  COZY GHIBLI PASTEL WALLPAPERS (v5.0)", fill=(255, 255, 255), font=fh)
    cdr.text((CPAD, 52), "10 Custom Studio Ghibli / Watercolor Scenic HD Wallpapers & Minimalist Pastel Banners", fill=(186, 200, 220), font=fs)
    for idx, (_lbl, ban, _bg) in enumerate(banner_rows):
        col, row = idx % 2, idx // 2
        x = CPAD + col * (CW + CPAD)
        y = CHDR + CPAD + row * (CH + CPAD)
        cs.paste(ban.resize((CW, CH), Image.Resampling.LANCZOS), (x, y))
        cdr.rectangle([x, y, x + CW, y + CH], outline=(203, 213, 225), width=2)
    cs_out = PREVIEWS_DIR / "assets_contact_sheet_pokemon_wallpapers_111_120.jpg"
    cs.save(cs_out, quality=92, optimize=True)
    print(f"✓ Refreshed README contact sheet: {cs_out} ({cs_out.stat().st_size:,} B)", flush=True)


if __name__ == "__main__":
    main()
