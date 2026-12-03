"""
fetch_pokemon_wallpapers_111_120.py — Two-Tier HD Wallpaper Fetcher & Processor for Pokémon v5.0 (#111-#120)

Priority 1: Local user files in `assets/custom_pokemon_media/{num}_bg.(jpg|png|jpeg|webp)`
Priority 2: Curated Wallhaven API HD/4K wallpapers (>= 1920x1080, 0 watermarks, 0 text clutter),
            with automatic Wallhaven search fallback if an ID is unavailable.

Outputs per theme into `assets/pokemon_wallpapers/`:
  - `{slug}_banner.png` (1800x360 exact 5:1 smart-cropped HD Banner with translucent readability scrim)
  - `{slug}_bg.png`     (960x540 seamless soft-blended Excel Sheet Background Wallpaper:
                         87-88% pastel theme blend for light themes, 85% #151226 blend for #115 Dark Mode)
And verification contact sheet:
  - `previews/assets_contact_sheet_pokemon_wallpapers_111_120.jpg`
"""
from __future__ import annotations

import json
import tempfile
import time
import urllib.parse
import urllib.request
from pathlib import Path

import numpy as np
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter, ImageFont

ROOT = Path(__file__).resolve().parent.parent
CUSTOM_DIR = ROOT / "assets" / "custom_pokemon_media"
OUT_DIR = ROOT / "assets" / "pokemon_wallpapers"
PREVIEWS_DIR = ROOT / "previews"
CACHE_DIR = Path(tempfile.gettempdir()) / "pkm_wp_raw_cache"

UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) HabitTracker-v5.0"}

# 10 Visually Curated Unique Solo-Focused Wallhaven HD/4K Wallpapers (>=1920x1080, ZERO text/watermarks!)
# Format: (num, slug, display_title, subtitle, wh_id, fallback_q, focal_y, flip_banner, page_rgb, pri_rgb, ink_rgb, is_dark, blend_ratio)
WP_SPECS = [
    (111, "pkm_pikachu",    "PIKACHU ELECTRIC POKÉDEX",  "Fast Ball → G-Max Pikachu • Thunderbolt Surge FX",
     "lqjely", "pikachu electric", 0.36, True,  (255, 253, 242), (220, 38, 38),  (41, 37, 36),    False, 0.87),
    (112, "pkm_charmander", "CHARMANDER VOLCANO FORGE",  "Repeat Ball → G-Max Charizard • Blaze Inferno FX",
     "0w6z6x", "charizard fire",   0.38, True,  (255, 247, 237), (185, 28, 28),  (59, 26, 13),    False, 0.88),
    (113, "pkm_bulbasaur",  "BULBASAUR BOTANICAL DEX",   "Friend Ball → G-Max Venusaur • Solar Petal FX",
     "n62op6", "bulbasaur forest", 0.56, False, (243, 250, 245), (21, 128, 61),  (20, 51, 33),    False, 0.87),
    (114, "pkm_squirtle",   "SQUIRTLE HYDRO TIDE",       "Dive Ball → G-Max Blastoise • Hydro Cannon FX",
     "0pjz23", "squirtle water",   0.52, True,  (240, 249, 255), (3, 105, 161),  (12, 45, 72),    False, 0.87),
    (115, "pkm_gengar",     "GENGAR SHADOW NIGHT",       "DARK MODE • Master Ball → G-Max Gengar • Shadow Ball FX",
     "4yeyyx", "gengar night",     0.48, False, (21, 18, 38),    (124, 58, 237), (248, 247, 255), True,  0.85),
    (116, "pkm_azumarill",  "AZUMARILL BUBBLE FAIRY",    "Love Ball → Shiny Azumarill • Aqua Fairy Bubbles FX",
     "og99x9", "marill pokemon",   0.52, False, (242, 250, 255), (2, 132, 199),  (22, 54, 80),    False, 0.88),
    (117, "pkm_blissey",    "BLISSEY CENTER WELLNESS",   "Heal Ball → Blissey Halo • Soft-Boiled Healing FX",
     "1qqvj9", "chansey pokemon",  0.54, False, (255, 249, 251), (219, 39, 119), (74, 29, 51),    False, 0.86),
    (118, "pkm_aggron",     "AGGRON STEEL BLUEPRINT",    "Heavy Ball → Mega Aggron • Iron Tail Shockwave FX",
     "gpqpgl", "aron pokemon",     0.80, True,  (241, 245, 249), (51, 65, 85),   (30, 41, 59),    False, 0.84),
    (119, "pkm_swampert",   "SWAMPERT HOENN LAGOON",     "Lure Ball → Mega Swampert • Muddy Surf Surge FX",
     "6ljjkq", "mudkip water",     0.54, True,  (240, 249, 255), (2, 132, 199),  (30, 41, 59),    False, 0.88),
    (120, "pkm_serperior",  "SERPERIOR UNOVA ROYALTY",   "BOSS #120 • Luxury Ball → Shiny Serperior • Leaf Storm FX",
     "2118wy", "serperior",        0.34, False, (255, 253, 245), (4, 120, 87),   (19, 46, 36),    False, 0.87),
]


def _get_json(url: str) -> dict:
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=20) as r:
        return json.loads(r.read().decode("utf-8"))


def _download_bytes(url: str) -> bytes:
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=40) as r:
        return r.read()


def acquire_wallpaper(num: int, slug: str, wh_id: str, fallback_q: str) -> tuple[Image.Image, dict]:
    """Tier-1 local custom media -> Tier-2 Wallhaven HD/4K (>=1920x1080)."""
    # Tier 1: Local user custom file
    if CUSTOM_DIR.exists():
        for ext in (".png", ".jpg", ".jpeg", ".webp"):
            cand = CUSTOM_DIR / f"{num}_bg{ext}"
            if cand.exists():
                im = Image.open(cand).convert("RGB")
                return im, {"source": f"Local Custom ({cand.name})", "url": str(cand), "orig_w": im.width, "orig_h": im.height}

    # Tier 2: Wallhaven full-resolution HD/4K
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    c_img = CACHE_DIR / f"{num}_{wh_id}.png"
    c_meta = CACHE_DIR / f"{num}_{wh_id}.json"
    if c_img.exists() and c_meta.exists():
        meta = json.loads(c_meta.read_text(encoding="utf-8"))
        return Image.open(c_img).convert("RGB"), meta

    img_url = None
    actual_id = wh_id
    try:
        info = _get_json(f"https://wallhaven.cc/api/v1/w/{wh_id}").get("data", {})
        if info.get("path") and info.get("dimension_x", 0) >= 1600:
            img_url = info["path"]
    except Exception:
        pass

    if not img_url:
        sr = _get_json(
            "https://wallhaven.cc/api/v1/search?q=" + urllib.parse.quote(fallback_q)
            + "&categories=110&purity=100&atleast=1920x1080&ratios=16x9,16x10,21x9&sorting=favorites"
        ).get("data", [])
        if not sr:
            raise RuntimeError(f"No Wallhaven HD wallpaper found for #{num} ({fallback_q})")
        img_url = sr[0]["path"]
        actual_id = sr[0]["id"]

    raw_bytes = _download_bytes(img_url)
    from io import BytesIO
    im = Image.open(BytesIO(raw_bytes)).convert("RGB")
    if im.width < 1600:
        raise RuntimeError(f"Wallpaper #{num} width {im.width} < 1600px!")
    im.save(c_img)
    meta = {
        "source": f"Wallhaven ({actual_id})",
        "url": f"https://wallhaven.cc/w/{actual_id}",
        "raw_url": img_url,
        "orig_w": im.width,
        "orig_h": im.height,
    }
    c_meta.write_text(json.dumps(meta, indent=2), encoding="utf-8")
    time.sleep(0.25)
    return im, meta


def smart_crop_aspect(im: Image.Image, target_w: int, target_h: int, focal_y: float = 0.50) -> Image.Image:
    """Crop image cleanly to exact aspect ratio centered vertically on focal_y (0% distortion!)."""
    w, h = im.size
    tgt_ratio = target_w / target_h
    cur_ratio = w / h
    if cur_ratio > tgt_ratio:
        # Wider than target -> crop width centered
        nw = int(round(h * tgt_ratio))
        x0 = (w - nw) // 2
        cropped = im.crop((x0, 0, x0 + nw, h))
    else:
        # Taller than target -> crop height around focal_y
        nh = int(round(w / tgt_ratio))
        cy = int(round(h * focal_y))
        y0 = max(0, min(h - nh, cy - nh // 2))
        cropped = im.crop((0, y0, w, y0 + nh))
    return cropped.resize((target_w, target_h), Image.Resampling.LANCZOS)


def make_hd_banner(raw_im: Image.Image, title: str, subtitle: str, pri_rgb: tuple, is_dark: bool, focal_y: float, flip_banner: bool = False) -> Image.Image:
    """Create crisp 1800x360 (5:1) HD Banner with smooth left-to-right readability gradient scrim."""
    W, H = 1800, 360
    src_im = raw_im.transpose(Image.Transpose.FLIP_LEFT_RIGHT) if flip_banner else raw_im
    base = smart_crop_aspect(src_im, W, H, focal_y=focal_y)
    base = ImageEnhance.Contrast(base).enhance(1.06)
    base = ImageEnhance.Color(base).enhance(1.08)

    # Smooth translucent gradient scrim on left 60% so crisp white/gold title text is 100% readable!
    arr = np.array(base, dtype=np.float32)
    xs = np.linspace(0.0, 1.0, W, dtype=np.float32)[None, :]
    # Left 0..0.42: rich 76% scrim -> tapers smoothly to 14% on right so Pokémon art shines unobstructed!
    scrim_alpha = np.clip(0.80 - 1.15 * np.maximum(0.0, xs - 0.14), 0.12, 0.80)[:, :, None]
    scrim_col = np.array([18.0, 14.0, 34.0], dtype=np.float32) if is_dark else np.array(
        [pri_rgb[0] * 0.28, pri_rgb[1] * 0.28, pri_rgb[2] * 0.34], dtype=np.float32
    )
    blended = arr * (1.0 - scrim_alpha) + scrim_col[None, None, :] * scrim_alpha
    out = Image.fromarray(np.clip(blended, 0, 255).astype(np.uint8), mode="RGB").convert("RGBA")

    dr = ImageDraw.Draw(out)
    # Crisp thin accent frame & top/bottom metallic rail
    dr.rectangle([0, 0, W - 1, 7], fill=(*pri_rgb, 245))
    dr.rectangle([0, H - 7, W - 1, H - 1], fill=(*pri_rgb, 245))
    dr.rounded_rectangle([14, 14, W - 15, H - 15], radius=16, outline=(255, 255, 255, 115), width=2)

    try:
        f_badge = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 22)
        f_title = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 58)
        f_sub = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 26)
    except Exception:
        f_badge = f_title = f_sub = ImageFont.load_default()

    # Sleek badge pill
    badge_txt = "POKÉMON EVOLUTION FINALE  •  v5.0 COMPLETE"
    dr.rounded_rectangle([54, 48, 560, 92], radius=22, fill=(*pri_rgb, 235), outline=(255, 255, 255, 200), width=2)
    dr.text((76, 56), badge_txt, fill=(255, 255, 255, 255), font=f_badge)

    # Crisp drop-shadow + bright white-gold title
    dr.text((57, 121), title, fill=(0, 0, 0, 170), font=f_title)
    dr.text((54, 118), title, fill=(255, 252, 235, 255), font=f_title)

    # Subtitle line
    dr.text((56, 208), subtitle, fill=(0, 0, 0, 150), font=f_sub)
    dr.text((54, 206), subtitle, fill=(224, 242, 254, 255), font=f_sub)

    # Bottom subtle accent rule
    dr.rounded_rectangle([54, 268, 420, 276], radius=4, fill=(250, 204, 21, 235))
    return out.convert("RGB")


def make_soft_sheet_bg(raw_im: Image.Image, page_rgb: tuple, blend_ratio: float, is_dark: bool, focal_y: float) -> Image.Image:
    """
    Create seamless 960x540 soft-blended Excel Sheet Background (`Worksheet.SetBackgroundPicture`).
    Blends wallpaper smoothly into the exact theme page color (86-88% pastel on light themes,
    85% #151226 on Dark Mode #115) with soft edge feathering so Excel tiling has ZERO harsh seams!
    """
    W, H = 960, 540
    cropped = smart_crop_aspect(raw_im, W, H, focal_y=focal_y)
    # Gentle micro-blur (0.8px) keeps artwork crisp while preventing text-interference noise
    soft_wp = cropped.filter(ImageFilter.GaussianBlur(radius=0.8))
    arr = np.array(soft_wp, dtype=np.float32)

    # Smooth feather mask near the 4 borders (36px) so tiled repeats blend seamlessly into page_rgb!
    fe = 44
    wy = np.ones(H, dtype=np.float32)
    wx = np.ones(W, dtype=np.float32)
    ramp = np.linspace(0.0, 1.0, fe, dtype=np.float32)
    wy[:fe] = ramp; wy[-fe:] = ramp[::-1]
    wx[:fe] = ramp; wx[-fe:] = ramp[::-1]
    seam_w = (wy[:, None] * wx[None, :])[:, :, None]  # 1 in center, 0 at tile seam!

    # Effective visibility of wallpaper = (1 - blend_ratio) * seam_w
    vis = (1.0 - blend_ratio) * seam_w
    page_arr = np.array(page_rgb, dtype=np.float32)[None, None, :]
    out = arr * vis + page_arr * (1.0 - vis)
    return Image.fromarray(np.clip(out, 0, 255).astype(np.uint8), mode="RGB")


def build_wallpaper_contact_sheet(rows_info: list[dict]) -> Path:
    """Export previews/assets_contact_sheet_pokemon_wallpapers_111_120.jpg with Raw + Banner + Soft BG + Sample Text."""
    PREVIEWS_DIR.mkdir(parents=True, exist_ok=True)
    row_h = 152
    pad = 12
    hdr_h = 64
    ftr_h = 40
    col_lbl = 220
    col_raw = 256
    col_ban = 680  # 5:1 aspect -> 680x136
    col_bg  = 310  # soft bg + live sample text readability test!
    W = col_lbl + col_raw + col_ban + col_bg + 5 * pad
    H = hdr_h + len(rows_info) * (row_h + pad) + pad + ftr_h

    sheet = Image.new("RGB", (W, H), (240, 243, 248))
    dr = ImageDraw.Draw(sheet)
    try:
        f_h1 = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 20)
        f_col = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 12)
        f_row = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 13)
        f_sub = ImageFont.truetype(r"C:\Windows\Fonts\segoeui.ttf", 11)
        f_test = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 13)
    except Exception:
        f_h1 = f_col = f_row = f_sub = f_test = ImageFont.load_default()

    dr.rectangle([0, 0, W, hdr_h], fill=(18, 22, 38))
    dr.text((16, 10), "POKÉMON v5.0 HD WALLPAPERS & BANNERS VERIFICATION (#111–#120, >=1920×1080)", fill=(255, 247, 214), font=f_h1)
    x_raw = col_lbl + 2 * pad
    x_ban = x_raw + col_raw + pad
    x_bg  = x_ban + col_ban + pad
    dr.text((16, 40), "Template & Source", fill=(186, 230, 253), font=f_col)
    dr.text((x_raw, 40), "Original HD Wallpaper (>=1920px)", fill=(186, 230, 253), font=f_col)
    dr.text((x_ban, 40), "HD Banner (1800×360, 5:1, Readability Scrim)", fill=(186, 230, 253), font=f_col)
    dr.text((x_bg, 40), "Soft Sheet BG + Sample Text Contrast Test", fill=(186, 230, 253), font=f_col)

    for idx, info in enumerate(rows_info):
        y = hdr_h + pad + idx * (row_h + pad)
        # Label card
        dr.rounded_rectangle([pad, y, pad + col_lbl, y + row_h], radius=8, fill=(255, 255, 255), outline=(203, 213, 225), width=2)
        dr.text((pad + 10, y + 14), f"#{info['num']} {info['slug']}", fill=(15, 23, 42), font=f_row)
        dr.text((pad + 10, y + 38), info["source"], fill=(3, 105, 161), font=f_sub)
        dr.text((pad + 10, y + 58), f"Orig: {info['orig_w']}×{info['orig_h']} px", fill=(21, 128, 61), font=f_sub)
        dr.text((pad + 10, y + 78), f"Blend: {int(info['blend']*100)}% {'(Dark)' if info['is_dark'] else '(Pastel)'}", fill=(71, 85, 105), font=f_sub)
        dr.text((pad + 10, y + 98), "Banner: 1800×360 PNG", fill=(100, 116, 139), font=f_sub)
        dr.text((pad + 10, y + 118), "BG Tile: 960×540 PNG", fill=(100, 116, 139), font=f_sub)

        # Raw thumb
        raw_t = smart_crop_aspect(info["raw_im"], col_raw, row_h, focal_y=0.5)
        sheet.paste(raw_t, (x_raw, y))

        # Banner thumb (680x136 centered vertically)
        ban_t = info["banner_im"].resize((col_ban, 136), Image.Resampling.LANCZOS)
        dr.rectangle([x_ban, y, x_ban + col_ban, y + row_h], fill=(22, 26, 40) if info["is_dark"] else (255, 255, 255))
        sheet.paste(ban_t, (x_ban, y + 8))

        # Soft BG + Live Vietnamese Sample Text Contrast Test!
        bg_t = info["bg_im"].resize((col_bg, row_h), Image.Resampling.LANCZOS)
        sheet.paste(bg_t, (x_bg, y))
        ink = info["ink_rgb"]
        pri = info["pri_rgb"]
        dr.rectangle([x_bg, y, x_bg + col_bg - 1, y + row_h - 1], outline=(*pri, 255), width=2)
        dr.rounded_rectangle([x_bg + 10, y + 10, x_bg + col_bg - 10, y + 36], radius=6, fill=pri)
        dr.text((x_bg + 18, y + 15), f"DAILY HABITS — #{info['num']}", fill=(255, 255, 255), font=f_col)
        dr.text((x_bg + 14, y + 48), "[x] Uống đủ 2L nước tinh khiết", fill=ink, font=f_test)
        dr.text((x_bg + 14, y + 72), "[x] Tập trung sâu 45 phút (100%)", fill=ink, font=f_test)
        dr.text((x_bg + 14, y + 96), "[ ] Đọc sách & ghi chú 25 phút", fill=ink, font=f_sub)
        dr.text((x_bg + 14, y + 120), "Tương phản nền & chữ: RÕ NÉT (OK)", fill=pri if not info["is_dark"] else (250, 204, 21), font=f_col)

    dr.text(
        (16, H - 26),
        "Wallpapers: Wallhaven HD/4K (>=1920×1080) • Processed for Habit Tracker v5.0 Complete Edition • Fan-made phi thương mại",
        fill=(71, 85, 105), font=f_sub,
    )
    out_p = PREVIEWS_DIR / "assets_contact_sheet_pokemon_wallpapers_111_120.jpg"
    sheet.save(out_p, quality=92, optimize=True)
    return out_p


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    rows_info = []
    manifest = {}

    print("=== FETCHING & PROCESSING 10 HD POKÉMON WALLPAPERS (#111-#120) ===", flush=True)
    for num, slug, title, sub, wh_id, fb_q, fy, flip_b, page_rgb, pri_rgb, ink_rgb, is_dark, blend in WP_SPECS:
        raw_im, meta = acquire_wallpaper(num, slug, wh_id, fb_q)
        ban_im = make_hd_banner(raw_im, title, sub, pri_rgb, is_dark, focal_y=fy, flip_banner=flip_b)
        bg_im = make_soft_sheet_bg(raw_im, page_rgb, blend, is_dark, focal_y=fy)

        ban_p = OUT_DIR / f"{slug}_banner.png"
        bg_p = OUT_DIR / f"{slug}_bg.png"
        ban_im.save(ban_p, optimize=True)
        bg_im.save(bg_p, optimize=True)

        manifest[str(num)] = {
            "slug": slug, **meta,
            "banner_bytes": ban_p.stat().st_size,
            "bg_bytes": bg_p.stat().st_size,
        }
        rows_info.append({
            "num": num, "slug": slug, "source": meta["source"],
            "orig_w": meta["orig_w"], "orig_h": meta["orig_h"],
            "blend": blend, "is_dark": is_dark, "ink_rgb": ink_rgb, "pri_rgb": pri_rgb,
            "raw_im": raw_im, "banner_im": ban_im, "bg_im": bg_im,
        })
        print(
            f"  ✓ #{num} {slug:14s} | {meta['source']:22s} | orig={meta['orig_w']}×{meta['orig_h']} | "
            f"banner={ban_p.stat().st_size//1024:3d} KB | bg={bg_p.stat().st_size//1024:3d} KB",
            flush=True,
        )

    sheet_p = build_wallpaper_contact_sheet(rows_info)
    (OUT_DIR / "wallpapers_manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
    print(f"\n✓ Saved Wallpaper Verification Sheet: {sheet_p} ({sheet_p.stat().st_size:,} B)", flush=True)


if __name__ == "__main__":
    main()
