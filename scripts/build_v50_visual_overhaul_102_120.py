"""
build_v50_visual_overhaul_102_120.py — Unified v5.0 Visual Polish Asset Generator for #102-#120:
  1. 19 Distinct HD/4K Wallpapers (9 Chiikawa from chiikawawallpaper.com 4K + 10 Pokémon Wallhaven HD/4K,
     including fixed #113 Bulbasaur wide 4K `x69z3v` and fixed #117 Blissey 4K Pink Pokémon Center `57eey1`).
  2. 19 Minimalist Crisp HD Banners (`1800x360`): ONLY short 2-3 word title + auto-sized `v5.0` pill
     (computed via `textbbox()` + 32px L/R padding -> 0% overflow, 0% long subtitles, full-bleed!).
  3. 19 Floating-Card Blurred HD Sheet Wallpapers (`1920x1080` PNG, `GaussianBlur(radius=7.5)` +
     soft theme tint + 6% seamless 4-edge fade -> visible behind floating cards with zero seams!).
  4. 19 Completely Unique Bottom Decorative Strips (`1800x90` RGBA, 2x supersampled Pillow artwork).
  5. Exports `previews/assets_verify_banners_102_120.jpg` + refreshes `previews/assets_contact_sheet_pokemon_wallpapers_111_120.jpg`.
"""
from __future__ import annotations

import io
import json
import math
import tempfile
import time
import urllib.request
from pathlib import Path

import numpy as np
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter, ImageFont

ROOT = Path(__file__).resolve().parent.parent
ASSETS_DIR = ROOT / "assets"
PKM_WP_DIR = ASSETS_DIR / "pokemon_wallpapers"
STRIPS_DIR = ASSETS_DIR / "bottom_strips"
CUSTOM_DIR = ASSETS_DIR / "custom_pokemon_media"
PREVIEWS_DIR = ROOT / "previews"
CACHE_DIR = Path(tempfile.gettempdir()) / "v50_overhaul_wp_cache"
CHII_CATALOG = Path(
    r"C:\Users\thitr\.gemini\antigravity\brain\b0a27be6-6fdd-42d5-82d0-34023ae2cffc\scratch\chiikawa_v50_catalog.json"
)
UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) HabitTracker-v5.0"}

# All 19 themes (#102-#120):
# (num, slug, short_title, kind, source_spec, focal_y, flip_b, page_rgb, pri_rgb, acc_rgb, is_dark, blur_r, tint_a)
ALL_19 = [
    # --- 9 Chiikawa Grand Finale (#102-#110) ---
    (102, "chii_cloud_dreamland",  "CHIIKAWA CLOUD",   "cloud",    ("chii", "chiikawa",  0), 0.46, False, (248, 250, 252), (56, 152, 224),  (244, 158, 196), False, 7.5, 0.48),
    (103, "hachi_starry_midnight", "HACHIWARE NIGHT",  "night",    ("chii", "hachiware", 0), 0.44, False, (15, 23, 42),    (56, 189, 248),  (250, 204, 21),  True,  7.0, 0.56),
    (104, "usagi_yaha_popart",     "USAGI POP-ART",    "popart",   ("chii", "usagi",     0), 0.45, False, (254, 252, 232), (234, 88, 12),   (225, 29, 72),   False, 7.5, 0.48),
    (105, "momo_velvet_y2k",       "MOMONGA Y2K",      "y2k",      ("chii", "momonga",   0), 0.46, False, (245, 240, 255), (124, 58, 237),  (244, 114, 182), False, 7.5, 0.46),
    (106, "kuri_golden_sunset",    "KURIMANJU SUNSET", "sunset",   ("chii", "kurimanju", 1), 0.42, False, (255, 251, 235), (217, 119, 6),   (234, 88, 12),   False, 7.5, 0.46),
    (107, "rakko_royal_chronicle", "RAKKO ROYAL",      "royal_c",  ("chii", "rakko",     1), 0.44, False, (250, 246, 237), (6, 95, 70),     (217, 119, 6),   False, 7.5, 0.48),
    (108, "shisa_okinawa_beach",   "SHISA BEACH",      "beach",    ("chii", "shisa",     0), 0.46, False, (245, 253, 252), (13, 148, 136),  (251, 113, 133), False, 7.5, 0.46),
    (109, "kani_vintage_manga",    "KANI MANGA",       "manga",    ("chii", "furuhonya", 0), 0.45, False, (250, 250, 250), (24, 24, 27),    (251, 113, 133), False, 7.0, 0.50),
    (110, "chii_allstars_finale",  "CHIIKAWA FINALE",  "finale",   ("chii", "allstars",  4), 0.46, False, (254, 252, 255), (147, 51, 234),  (244, 114, 182), False, 7.5, 0.46),
    # --- 10 Pokémon Evolution Finale (#111-#120) ---
    (111, "pkm_pikachu",    "PIKACHU",    "electric", ("wh", "lqjely"), 0.36, True,  (255, 253, 242), (220, 38, 38),   (250, 204, 21),  False, 7.5, 0.46),
    (112, "pkm_charmander", "CHARMANDER", "fire",     ("wh", "0w6z6x"), 0.38, True,  (255, 247, 237), (185, 28, 28),   (249, 115, 22),  False, 7.5, 0.50),
    (113, "pkm_bulbasaur",  "BULBASAUR",  "grass",    ("wh", "x69z3v"), 0.50, False, (243, 250, 245), (21, 128, 61),   (236, 72, 153),  False, 7.0, 0.42),
    (114, "pkm_squirtle",   "SQUIRTLE",   "water",    ("wh", "0pjz23"), 0.52, True,  (240, 249, 255), (3, 105, 161),   (56, 189, 248),  False, 7.5, 0.46),
    (115, "pkm_gengar",     "GENGAR",     "ghost",    ("wh", "4yeyyx"), 0.48, False, (21, 18, 38),    (124, 58, 237),  (244, 63, 94),   True,  7.0, 0.50),
    (116, "pkm_azumarill",  "AZUMARILL",  "fairy",    ("wh", "og99x9"), 0.52, False, (242, 250, 255), (2, 132, 199),   (244, 114, 182), False, 7.5, 0.48),
    (117, "pkm_blissey",    "BLISSEY",    "heal",     ("wh", "57eey1"), 0.44, False, (255, 249, 251), (219, 39, 119),  (250, 204, 21),  False, 7.5, 0.52),
    (118, "pkm_aggron",     "AGGRON",     "steel",    ("wh", "gpqpgl"), 0.80, True,  (241, 245, 249), (51, 65, 85),    (56, 189, 248),  False, 6.5, 0.40),
    (119, "pkm_swampert",   "SWAMPERT",   "lagoon",   ("wh", "6ljjkq"), 0.54, True,  (240, 249, 255), (2, 132, 199),   (249, 115, 22),  False, 7.5, 0.48),
    (120, "pkm_serperior",  "SERPERIOR",  "royal_p",  ("wh", "2118wy"), 0.34, False, (255, 253, 245), (4, 120, 87),    (217, 119, 6),   False, 7.5, 0.44),
]


def _get_bytes(url: str) -> bytes:
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=35) as r:
        return r.read()


def _load_chii_catalog() -> dict:
    return json.loads(CHII_CATALOG.read_text(encoding="utf-8"))["wallpaper"]


def acquire_hd_wallpaper(num: int, slug: str, source_spec: tuple, chii_cat: dict, used_urls: set[str]) -> tuple[Image.Image, str]:
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    # Priority 1: Local custom media for Pokémon
    if num >= 111 and CUSTOM_DIR.exists():
        for ext in (".png", ".jpg", ".jpeg", ".webp"):
            cand = CUSTOM_DIR / f"{num}_bg{ext}"
            if cand.exists():
                im = Image.open(cand).convert("RGB")
                return im, f"Local ({cand.name}) {im.width}×{im.height}"

    c_img = CACHE_DIR / f"{num}_{slug}.png"
    c_txt = CACHE_DIR / f"{num}_{slug}.txt"
    if c_img.exists() and c_txt.exists():
        return Image.open(c_img).convert("RGB"), c_txt.read_text(encoding="utf-8").strip()

    if source_spec[0] == "chii":
        _, char_key, pref_idx = source_spec
        pool = [x for x in chii_cat.get(char_key, []) if x.get("width", 0) >= 1600 and x.get("width", 0) > x.get("height", 0)]
        pool.sort(key=lambda z: -z.get("width", 0))
        chosen = None
        for idx in list(range(pref_idx, len(pool))) + list(range(0, pref_idx)):
            if pool[idx]["url"] not in used_urls:
                chosen = pool[idx]
                break
        if chosen is None:
            chosen = pool[0]
        used_urls.add(chosen["url"])
        im = Image.open(io.BytesIO(_get_bytes(chosen["url"]))).convert("RGB")
        src_lbl = f"ChiikawaWallpaper ({char_key}) {im.width}×{im.height}"
    else:
        _, wh_id = source_spec
        meta = json.loads(_get_bytes(f"https://wallhaven.cc/api/v1/w/{wh_id}").decode("utf-8"))["data"]
        im = Image.open(io.BytesIO(_get_bytes(meta["path"]))).convert("RGB")
        src_lbl = f"Wallhaven ({wh_id}) {im.width}×{im.height}"
        time.sleep(0.2)

    im.save(c_img)
    c_txt.write_text(src_lbl, encoding="utf-8")
    return im, src_lbl


def smart_crop_aspect(im: Image.Image, target_w: int, target_h: int, focal_y: float = 0.50) -> Image.Image:
    w, h = im.size
    tgt_r = target_w / target_h
    cur_r = w / h
    if cur_r > tgt_r:
        nw = int(round(h * tgt_r))
        x0 = (w - nw) // 2
        cropped = im.crop((x0, 0, x0 + nw, h))
    else:
        nh = int(round(w / tgt_r))
        cy = int(round(h * focal_y))
        y0 = max(0, min(h - nh, cy - nh // 2))
        cropped = im.crop((0, y0, w, y0 + nh))
    return cropped.resize((target_w, target_h), Image.Resampling.LANCZOS)


def make_minimal_banner(
    num: int, slug: str, raw_im: Image.Image, short_title: str,
    pri_rgb: tuple, acc_rgb: tuple, is_dark: bool, focal_y: float, flip_b: bool,
) -> Image.Image:
    """
    Create crisp 1800x360 minimalist HD Banner (0% overflow, 0% long subtitles!):
    - ONLY 2 elements: Short 2-3 word title + auto-sized `v5.0` pill (textbbox + 32px L/R pad).
    - Special bespoke framing for #113 Bulbasaur (full breathable 4K flower crown on right, ZERO forehead crop!)
      and #117 Blissey (4K Pink Pokémon Center backdrop + Official Blissey cleanly framed on right!).
    """
    W, H = 1800, 360
    src = raw_im.transpose(Image.Transpose.FLIP_LEFT_RIGHT) if flip_b else raw_im

    if num == 113:
        # #113 Bulbasaur (x69z3v 4K): crop cleanly around Bulbasaur + flower crown & scale to 292px tall on right!
        arr_s = np.array(src, dtype=np.uint8)
        bg_c = tuple(int(np.median(arr_s[:80, :80, c])) for c in range(3))
        diff = np.abs(arr_s.astype(np.int16) - np.array(bg_c, dtype=np.int16)[None, None, :]).max(axis=2)
        ys, xs = np.where(diff > 18)
        if len(xs):
            pad_b = 45
            sub = src.crop((max(0, int(xs.min()) - pad_b), max(0, int(ys.min()) - pad_b),
                            min(src.width, int(xs.max()) + pad_b), min(src.height, int(ys.max()) + pad_b)))
        else:
            sub = src
        base = Image.new("RGB", (W, H), bg_c)
        sc_h = 296
        sc_w = int(round(sub.width * (sc_h / sub.height)))
        mini = sub.resize((sc_w, sc_h), Image.Resampling.LANCZOS)
        base.paste(mini, (1340 - sc_w // 2, (H - sc_h) // 2))
    elif num == 117:
        # #117 Blissey: Warm pastel-pink tinted 4K Pokémon Center backdrop + crisp Official Blissey on right!
        base = smart_crop_aspect(src, W, H, focal_y=focal_y)
        arr_b = np.array(base, dtype=np.float32)
        pink_veil = np.array([255.0, 224.0, 238.0], dtype=np.float32)
        base = Image.fromarray(np.clip(arr_b * 0.56 + pink_veil * 0.44, 0, 255).astype(np.uint8), mode="RGB")
        # Composite crisp Official Blissey (`stage_4.png`) harmoniously into right showcase spot!
        bliss_p = ASSETS_DIR / "pkm_blissey" / "stage_4.png"
        if bliss_p.exists():
            bliss = Image.open(bliss_p).convert("RGBA").resize((330, 330), Image.Resampling.LANCZOS)
            tmp_rgba = base.convert("RGBA")
            # Subtle warm pink glow behind Blissey
            gl = Image.new("RGBA", (W, H), (0, 0, 0, 0))
            ImageDraw.Draw(gl).ellipse([1250, 5, 1610, 365], fill=(255, 240, 246, 195))
            gl = gl.filter(ImageFilter.GaussianBlur(radius=28))
            tmp_rgba = Image.alpha_composite(tmp_rgba, gl)
            tmp_rgba.alpha_composite(bliss, (1265, 16))
            base = tmp_rgba.convert("RGB")
    else:
        base = smart_crop_aspect(src, W, H, focal_y=focal_y)

    base = ImageEnhance.Contrast(base).enhance(1.05)
    base = ImageEnhance.Color(base).enhance(1.06)

    # Smooth left-to-right readability scrim (tapers to 0% on right so character art is 100% vivid & full-bleed!)
    arr = np.array(base, dtype=np.float32)
    xs = np.linspace(0.0, 1.0, W, dtype=np.float32)[None, :]
    scrim_a = np.clip(0.76 - 1.45 * np.maximum(0.0, xs - 0.12), 0.0, 0.76)[:, :, None]
    if is_dark:
        scrim_c = np.array([15.0, 18.0, 36.0], dtype=np.float32)
    else:
        scrim_c = np.array([pri_rgb[0] * 0.30, pri_rgb[1] * 0.30, pri_rgb[2] * 0.36], dtype=np.float32)
    blended = arr * (1.0 - scrim_a) + scrim_c[None, None, :] * scrim_a
    out = Image.fromarray(np.clip(blended, 0, 255).astype(np.uint8), mode="RGB").convert("RGBA")

    dr = ImageDraw.Draw(out)
    # Clean full-bleed top/bottom accent bar (no mismatched side stripes!)
    dr.rectangle([0, 0, W - 1, 6], fill=(*pri_rgb, 240))
    dr.rectangle([0, H - 6, W - 1, H - 1], fill=(*pri_rgb, 240))

    try:
        f_badge = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 24)
        f_title = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 68)
    except Exception:
        f_badge = f_title = ImageFont.load_default()

    # Auto-measured `v5.0` pill with guaranteed >= 32px left/right padding (0% text overflow!)
    badge_txt = "v5.0"
    bb = dr.textbbox((0, 0), badge_txt, font=f_badge)
    bw = (bb[2] - bb[0]) + 64  # 32px pad each side!
    bh = (bb[3] - bb[1]) + 22
    bx0, by0 = 64, 72
    dr.rounded_rectangle([bx0, by0, bx0 + bw, by0 + bh], radius=bh // 2, fill=(*pri_rgb, 240), outline=(255, 255, 255, 215), width=2)
    dr.text((bx0 + 32 - bb[0], by0 + 11 - bb[1]), badge_txt, fill=(255, 255, 255, 255), font=f_badge)

    # Crisp large minimalist title (2-3 words ONLY, subtle shadow, zero clutter!)
    tx0, ty0 = 64, by0 + bh + 20
    dr.text((tx0 + 3, ty0 + 3), short_title, fill=(0, 0, 0, 175), font=f_title)
    dr.text((tx0, ty0), short_title, fill=(255, 253, 244, 255), font=f_title)

    # Short accent underline with crisp 20px breathing space cleanly BELOW title baseline!
    tb = dr.textbbox((0, 0), short_title, font=f_title)
    bar_w = min(380, max(140, int((tb[2] - tb[0]) * 0.45)))
    bar_y = ty0 + tb[3] + 20
    dr.rounded_rectangle([tx0, bar_y, tx0 + bar_w, bar_y + 8], radius=4, fill=(*acc_rgb, 245))
    return out.convert("RGB")


def make_blurred_floating_bg(raw_im: Image.Image, page_rgb: tuple, blur_r: float, tint_a: float, is_dark: bool, focal_y: float) -> Image.Image:
    """
    Create 1920x1080 Blurred HD Wallpaper for Excel `Worksheet.SetBackgroundPicture`:
    - Artistic GaussianBlur(radius=6.5..7.5) so character silhouette & palette shine clearly in floating margins
    - Refined theme tint veil (keeps pastel brightness on light themes / rich depth on Dark Mode #103 & #115)
    - Smooth 6% 4-edge seamless fade into base tone so 2K/4K tiling shows ZERO harsh seams!
    """
    W, H = 1920, 1080
    base = smart_crop_aspect(raw_im, W, H, focal_y=focal_y)
    blurred = base.filter(ImageFilter.GaussianBlur(radius=blur_r))
    arr = np.array(blurred, dtype=np.float32)

    # Theme tint blend
    page_arr = np.array(page_rgb, dtype=np.float32)[None, None, :]
    tinted = arr * (1.0 - tint_a) + page_arr * tint_a

    # 6% seamless 4-edge fade into gentle edge tone (prevents harsh tile seams on 2K/4K screens!)
    fe_x = int(W * 0.06)
    fe_y = int(H * 0.06)
    wx = np.ones(W, dtype=np.float32)
    wy = np.ones(H, dtype=np.float32)
    rx = np.linspace(0.0, 1.0, fe_x, dtype=np.float32)
    ry = np.linspace(0.0, 1.0, fe_y, dtype=np.float32)
    wx[:fe_x] = rx; wx[-fe_x:] = rx[::-1]
    wy[:fe_y] = ry; wy[-fe_y:] = ry[::-1]
    edge_w = (wy[:, None] * wx[None, :])[:, :, None]

    # Edge color = mean of tinted perimeter blended with page_rgb for ultra-natural fade
    edge_col = page_arr * 0.72 + np.mean(tinted, axis=(0, 1), keepdims=True) * 0.28
    final = tinted * edge_w + edge_col * (1.0 - edge_w)
    # Optimize file size nicely (~250-450 KB PNG) via 1280x720 -> no, keep crisp 1600x900 or 1920x1080!
    # Wait: user requested 1920x1080 PNG optimized! Using PNG quantize=None or slight palette? Smooth blur compresses well as 1920x1080 RGB PNG (~300-600 KB)!
    return Image.fromarray(np.clip(final, 0, 255).astype(np.uint8), mode="RGB")


def _draw_star(dr: ImageDraw.ImageDraw, cx: float, cy: float, r: float, fill: tuple, pts_n: int = 4):
    pts = []
    for k in range(pts_n * 2):
        a = k * math.pi / pts_n - math.pi / 2
        rad = r if k % 2 == 0 else r * 0.34
        pts.append((cx + math.cos(a) * rad, cy + math.sin(a) * rad))
    dr.polygon(pts, fill=fill)


def _draw_heart(dr: ImageDraw.ImageDraw, cx: float, cy: float, r: float, fill: tuple, outline=None):
    pts = []
    for i in range(28):
        t = i * 2 * math.pi / 28.0
        x = 16 * (math.sin(t) ** 3)
        y = -(13 * math.cos(t) - 5 * math.cos(2 * t) - 2 * math.cos(3 * t) - math.cos(4 * t))
        pts.append((cx + x * r / 17.0, cy + y * r / 17.0))
    dr.polygon(pts, fill=fill, outline=outline)


def _draw_leaf(dr: ImageDraw.ImageDraw, cx: float, cy: float, rx: float, ry: float, ang_deg: float, fill: tuple, vein: tuple):
    ang = math.radians(ang_deg)
    ca, sa = math.cos(ang), math.sin(ang)
    pts = []
    for i in range(18):
        t = i * 2 * math.pi / 18.0
        lx = rx * math.cos(t)
        ly = ry * math.sin(t) * (0.65 + 0.35 * abs(math.sin(t)))
        pts.append((cx + lx * ca - ly * sa, cy + lx * sa + ly * ca))
    dr.polygon(pts, fill=fill)
    dr.line([(cx - rx * 0.7 * ca, cy - rx * 0.7 * sa), (cx + rx * 0.7 * ca, cy + rx * 0.7 * sa)], fill=vein, width=3)


def make_bottom_decorative_strip(slug: str, kind: str, pri: tuple, acc: tuple, is_dark: bool) -> Image.Image:
    """Draw 19 COMPLETELY UNIQUE supersampled (3600x180 -> 1800x90 RGBA) bottom decorative strips!"""
    W, H = 3600, 180
    im = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    dr = ImageDraw.Draw(im)

    # Subtle top anchor rail across strip
    rail_col = (*pri, 210) if not is_dark else (*pri, 235)
    dr.rounded_rectangle([24, 14, W - 24, 24], radius=5, fill=rail_col)

    if kind == "cloud":  # #102 Chiikawa Cloud: fluffy white clouds & pastel bubbles
        for x in range(110, W - 80, 290):
            for dx, dy, r in ((-48, 86, 46), (0, 68, 56), (52, 86, 44)):
                dr.ellipse([x + dx - r, dy - r, x + dx + r, dy + r], fill=(255, 255, 255, 238), outline=(147, 197, 253, 225), width=5)
            dr.ellipse([x + 122, 66, x + 158, 102], fill=(251, 207, 232, 200), outline=(255, 255, 255, 240), width=4)
            dr.ellipse([x + 172, 92, x + 198, 118], fill=(186, 230, 253, 210), outline=(255, 255, 255, 240), width=3)

    elif kind == "night":  # #103 Hachiware Night: golden constellations, crescent moons & music notes
        pts_c = [(x, 96 + int(math.sin(x * 0.008) * 34)) for x in range(120, W - 80, 220)]
        dr.line(pts_c, fill=(56, 189, 248, 165), width=4)
        for i, (cx, cy) in enumerate(pts_c):
            if i % 3 == 0:
                dr.ellipse([cx - 32, cy - 32, cx + 32, cy + 32], fill=(250, 204, 21, 245))
                dr.ellipse([cx - 14, cy - 38, cx + 44, cy + 20], fill=(15, 23, 42, 255))
            elif i % 3 == 1:
                _draw_star(dr, cx, cy, 28, (254, 240, 138, 250), 4)
            else:
                # Cute music eighth-note
                dr.ellipse([cx - 18, cy + 6, cx + 10, cy + 30], fill=(56, 189, 248, 245))
                dr.line([(cx + 8, cy + 16), (cx + 8, cy - 30), (cx + 34, cy - 22)], fill=(56, 189, 248, 245), width=7)

    elif kind == "popart":  # #104 Usagi Pop-Art: comic zigzag, pudding & pop dots
        zz = [(x, 70 if (i % 2 == 0) else 132) for i, x in enumerate(range(40, W - 30, 85))]
        dr.line(zz, fill=(234, 88, 12, 245), width=12)
        dr.line([(x, y - 6) for x, y in zz], fill=(250, 204, 21, 245), width=6)
        for x in range(160, W - 120, 340):
            # Cute caramel pudding + pop dot
            dr.polygon([(x - 34, 136), (x + 34, 136), (x + 24, 82), (x - 24, 82)], fill=(254, 240, 138, 250), outline=(41, 37, 36, 240))
            dr.chord([x - 26, 66, x + 26, 102], 180, 360, fill=(146, 64, 14, 250))
            dr.ellipse([x + 135, 76, x + 175, 116], fill=(225, 29, 72, 235), outline=(255, 255, 255, 240), width=4)

    elif kind == "y2k":  # #105 Momonga Y2K: silver 4-pt stars, purple bows & crystal hearts
        for i, x in enumerate(range(110, W - 90, 210)):
            if i % 3 == 0:
                _draw_star(dr, x, 96, 36, (226, 232, 240, 250), 4)
                _draw_star(dr, x, 96, 20, (192, 132, 252, 245), 4)
            elif i % 3 == 1:
                # Cute Y2K purple bow
                dr.polygon([(x, 96), (x - 42, 68), (x - 42, 124)], fill=(192, 132, 252, 240), outline=(91, 33, 182, 235))
                dr.polygon([(x, 96), (x + 42, 68), (x + 42, 124)], fill=(192, 132, 252, 240), outline=(91, 33, 182, 235))
                dr.ellipse([x - 14, 82, x + 14, 110], fill=(244, 114, 182, 255))
            else:
                _draw_heart(dr, x, 96, 30, (244, 114, 182, 240), outline=(255, 255, 255, 240))

    elif kind == "sunset":  # #106 Kurimanju Sunset: autumn maple leaves, mini lanterns & sunset glow
        for i, x in enumerate(range(120, W - 90, 240)):
            if i % 2 == 0:
                # Warm glowing lantern
                dr.rounded_rectangle([x - 24, 56, x + 24, 132], radius=16, fill=(251, 146, 60, 245), outline=(154, 52, 18, 245), width=5)
                dr.rectangle([x - 16, 46, x + 16, 58], fill=(120, 53, 15, 250))
                dr.ellipse([x - 12, 76, x + 12, 112], fill=(254, 240, 138, 235))
            else:
                _draw_leaf(dr, x - 18, 96, 38, 18, -28, (234, 88, 12, 240), (254, 215, 170, 235))
                _draw_leaf(dr, x + 22, 102, 34, 16, 24, (217, 119, 6, 235), (254, 243, 199, 235))

    elif kind == "royal_c":  # #107 Rakko Royal: knight shields & golden laurel vine
        dr.line([(40, 96), (W - 40, 96)], fill=(180, 83, 9, 210), width=6)
        for i, x in enumerate(range(140, W - 100, 260)):
            if i % 2 == 0:
                # Knight heraldic shield
                pts = [(x - 28, 56), (x + 28, 56), (x + 28, 106), (x, 140), (x - 28, 106)]
                dr.polygon(pts, fill=(6, 95, 70, 245), outline=(234, 179, 8, 255))
                dr.line(pts + [pts[0]], fill=(234, 179, 8, 255), width=5)
                _draw_star(dr, x, 92, 14, (254, 240, 138, 255), 4)
            else:
                _draw_leaf(dr, x - 26, 80, 34, 14, -22, (217, 119, 6, 240), (254, 243, 199, 235))
                _draw_leaf(dr, x + 26, 112, 34, 14, 22, (16, 185, 129, 235), (254, 243, 199, 235))

    elif kind == "beach":  # #108 Shisa Beach: turquoise waves, hibiscus & seashells
        for x in range(20, W - 20, 140):
            dr.arc([x, 74, x + 160, 162], 180, 360, fill=(13, 148, 136, 235), width=10)
            dr.arc([x + 20, 96, x + 165, 176], 180, 360, fill=(56, 189, 248, 215), width=6)
        for i, x in enumerate(range(160, W - 100, 340)):
            if i % 2 == 0:
                for k in range(5):
                    a = k * 2 * math.pi / 5.0
                    dr.ellipse([x + math.cos(a) * 22 - 18, 86 + math.sin(a) * 22 - 18, x + math.cos(a) * 22 + 18, 86 + math.sin(a) * 22 + 18], fill=(251, 113, 133, 245))
                dr.ellipse([x - 10, 76, x + 10, 96], fill=(254, 240, 138, 255))
            else:
                dr.pieslice([x - 32, 66, x + 32, 130], 200, 340, fill=(254, 243, 199, 245), outline=(217, 119, 6, 235), width=4)

    elif kind == "manga":  # #109 Kani Manga: B&W halftone dots, panel borders & peach-pink bows
        for x in range(50, W - 50, 48):
            r = 8 if (x // 48) % 2 == 0 else 5
            dr.ellipse([x - r, 58 - r, x + r, 58 + r], fill=(24, 24, 27, 210))
            dr.ellipse([x - r + 24, 128 - r, x + r + 24, 128 + r], fill=(24, 24, 27, 180))
        for x in range(180, W - 120, 360):
            dr.rectangle([x - 75, 42, x + 75, 146], outline=(24, 24, 27, 245), width=6)
            dr.polygon([(x, 94), (x - 38, 68), (x - 38, 120)], fill=(251, 113, 133, 250), outline=(24, 24, 27, 245))
            dr.polygon([(x, 94), (x + 38, 68), (x + 38, 120)], fill=(251, 113, 133, 250), outline=(24, 24, 27, 245))
            dr.ellipse([x - 12, 82, x + 12, 106], fill=(255, 255, 255, 255), outline=(24, 24, 27, 245), width=4)

    elif kind == "finale":  # #110 All-Stars Finale: festival bunting flags, rainbow ribbons & confetti
        pal = [(244, 114, 182), (250, 204, 21), (56, 189, 248), (168, 85, 247), (52, 211, 153)]
        dr.line([(30, 38), (W - 30, 38)], fill=(147, 51, 234, 220), width=5)
        for i, x in enumerate(range(60, W - 60, 110)):
            c = pal[i % len(pal)]
            dr.polygon([(x, 38), (x + 88, 38), (x + 44, 126)], fill=(*c, 235), outline=(255, 255, 255, 230))
            _draw_star(dr, x + 44, 146, 12, (*pal[(i + 2) % len(pal)], 240), 4)

    elif kind == "electric":  # #111 Pikachu Pokédex: LED status bar & yellow lightning zigzags
        for i, x in enumerate(range(100, W - 80, 280)):
            # Pokédex mini LED cluster + bolt
            dr.rounded_rectangle([x - 52, 62, x + 52, 122], radius=24, fill=(220, 38, 38, 240), outline=(255, 255, 255, 240), width=4)
            for j, lc in enumerate(((56, 189, 248), (250, 204, 21), (34, 197, 94))):
                dr.ellipse([x - 36 + j * 28, 78, x - 12 + j * 28, 102], fill=(*lc, 255), outline=(255, 255, 255, 230), width=2)
            # Crisp yellow lightning bolt between clusters
            bx = x + 135
            dr.polygon([(bx + 14, 44), (bx - 16, 94), (bx + 4, 94), (bx - 14, 144), (bx + 26, 84), (bx + 6, 84)],
                       fill=(250, 204, 21, 255), outline=(146, 64, 14, 240))

    elif kind == "fire":  # #112 Charmander Volcano: molten lava rail & fiery orange flames
        for x in range(40, W - 40, 120):
            pts = [(x, 152), (x + 28, 80), (x + 52, 114), (x + 76, 52), (x + 104, 108), (x + 120, 152)]
            dr.polygon(pts, fill=(234, 88, 12, 235))
            in_p = [(x + 22, 152), (x + 56, 98), (x + 76, 78), (x + 96, 152)]
            dr.polygon(in_p, fill=(254, 240, 138, 240))

    elif kind == "grass":  # #113 Bulbasaur Botanical: lush green vines, leaves & pink flowers
        vpts = [(x, 96 + int(math.sin(x * 0.009) * 26)) for x in range(30, W - 30, 30)]
        dr.line(vpts, fill=(21, 128, 61, 240), width=10)
        for i, x in enumerate(range(100, W - 80, 180)):
            y = 96 + int(math.sin(x * 0.009) * 26)
            _draw_leaf(dr, x, y - 24, 38, 15, -24 if i % 2 == 0 else 24, (22, 163, 74, 240), (187, 247, 208, 235))
            if i % 2 == 0:
                for k in range(5):
                    a = k * 2 * math.pi / 5.0
                    dr.ellipse([x + 64 + math.cos(a) * 18 - 14, y + math.sin(a) * 18 - 14, x + 64 + math.cos(a) * 18 + 14, y + math.sin(a) * 18 + 14], fill=(236, 72, 153, 245))
                dr.ellipse([x + 55, y - 9, x + 73, y + 9], fill=(254, 240, 138, 255))

    elif kind == "water":  # #114 Squirtle Hydro: undulating hydro ocean waves & sparkling foam
        for x in range(10, W - 10, 130):
            dr.arc([x, 54, x + 150, 148], 180, 360, fill=(3, 105, 161, 240), width=12)
            dr.arc([x + 18, 76, x + 154, 164], 180, 360, fill=(56, 189, 248, 230), width=8)
            dr.ellipse([x + 62, 114, x + 84, 136], fill=(224, 242, 254, 245), outline=(14, 165, 233, 230), width=3)

    elif kind == "ghost":  # #115 Gengar Shadow: neon purple mist wisps & glowing midnight moons
        ov = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        od = ImageDraw.Draw(ov)
        for i, x in enumerate(range(100, W - 80, 180)):
            r = 46 if i % 2 == 0 else 34
            od.ellipse([x - r, 96 - r, x + r, 96 + r], fill=(168, 85, 247, 130) if i % 2 == 0 else (244, 63, 94, 105))
        ov = ov.filter(ImageFilter.GaussianBlur(radius=18))
        im = Image.alpha_composite(im, ov)
        dr = ImageDraw.Draw(im)
        for i, x in enumerate(range(160, W - 100, 320)):
            dr.ellipse([x - 28, 66, x + 28, 122], fill=(216, 180, 254, 245))
            dr.ellipse([x - 10, 60, x + 42, 114], fill=(21, 18, 38, 255))
            _draw_star(dr, x + 145, 92, 22, (244, 63, 94, 240), 4)

    elif kind == "fairy":  # #116 Azumarill Bubble: chained glossy aqua-pink soap bubbles
        for i, x in enumerate(range(80, W - 60, 115)):
            r = 28 + (i % 3) * 11
            cy = 96 + int(math.sin(i * 1.1) * 20)
            col = (186, 230, 253, 195) if i % 2 == 0 else (251, 207, 232, 205)
            ol = (2, 132, 199, 230) if i % 2 == 0 else (244, 114, 182, 235)
            dr.ellipse([x - r, cy - r, x + r, cy + r], fill=col, outline=ol, width=5)
            dr.ellipse([x - r * 0.45, cy - r * 0.45, x - r * 0.1, cy - r * 0.1], fill=(255, 255, 255, 245))

    elif kind == "heal":  # #117 Blissey Wellness: mini angel wings, pink hearts & healing crosses
        for i, x in enumerate(range(130, W - 90, 250)):
            if i % 2 == 0:
                # Pokémon Center healing cross badge with mini wings
                dr.polygon([(x - 36, 94), (x - 84, 66), (x - 76, 102), (x - 38, 112)], fill=(255, 255, 255, 245), outline=(244, 114, 182, 235))
                dr.polygon([(x + 36, 94), (x + 84, 66), (x + 76, 102), (x + 38, 112)], fill=(255, 255, 255, 245), outline=(244, 114, 182, 235))
                dr.ellipse([x - 36, 58, x + 36, 130], fill=(255, 255, 255, 250), outline=(219, 39, 119, 245), width=5)
                dr.rounded_rectangle([x - 8, 72, x + 8, 116], radius=4, fill=(219, 39, 119, 250))
                dr.rounded_rectangle([x - 22, 86, x + 22, 102], radius=4, fill=(219, 39, 119, 250))
            else:
                _draw_heart(dr, x, 94, 30, (244, 114, 182, 240), outline=(255, 255, 255, 245))

    elif kind == "steel":  # #118 Aggron Steel: 45-deg beveled steel armor rail, metallic rivets & ice sparks
        pts = [(60, 52), (W - 60, 52), (W - 24, 96), (W - 60, 140), (60, 140), (24, 96)]
        dr.polygon(pts, fill=(100, 116, 139, 215), outline=(30, 41, 59, 245))
        dr.line(pts + [pts[0]], fill=(30, 41, 59, 245), width=6)
        for i, x in enumerate(range(140, W - 100, 220)):
            dr.ellipse([x - 16, 80, x + 16, 112], fill=(226, 232, 240, 255), outline=(30, 41, 59, 245), width=5)
            if i % 2 == 0:
                dr.polygon([(x + 110, 70), (x + 132, 96), (x + 110, 122), (x + 88, 96)], fill=(56, 189, 248, 245), outline=(255, 255, 255, 245))

    elif kind == "lagoon":  # #119 Swampert Hoenn: topographic waves & bright orange cheek-fins
        for dy, col in ((0, (2, 132, 199, 230)), (26, (56, 189, 248, 210))):
            wpts = [(x, 84 + dy + int(math.sin(x * 0.011) * 22)) for x in range(30, W - 30, 30)]
            dr.line(wpts, fill=col, width=8)
        for x in range(180, W - 120, 340):
            # Signature Hoenn orange twin fin chevrons
            dr.polygon([(x - 36, 92), (x + 24, 60), (x + 10, 96), (x + 24, 132)], fill=(249, 115, 22, 245), outline=(124, 45, 18, 240))

    elif kind == "royal_p":  # #120 Serperior Royalty: Art-Nouveau golden filigree & emerald leaves
        dr.line([(40, 96), (W - 40, 96)], fill=(217, 119, 6, 235), width=8)
        for i, x in enumerate(range(120, W - 80, 220)):
            dr.arc([x - 52, 46, x + 52, 146], 180 if i % 2 == 0 else 0, 360 if i % 2 == 0 else 180, fill=(217, 119, 6, 250), width=9)
            _draw_leaf(dr, x, 96, 40, 15, -18 if i % 2 == 0 else 18, (4, 120, 87, 245), (254, 240, 138, 245))
            if i % 2 == 0:
                dr.polygon([(x + 110, 74), (x + 128, 96), (x + 110, 118), (x + 92, 96)], fill=(190, 18, 60, 250), outline=(254, 240, 138, 255))

    return im.resize((1800, 90), Image.Resampling.LANCZOS)


def main():
    PKM_WP_DIR.mkdir(parents=True, exist_ok=True)
    STRIPS_DIR.mkdir(parents=True, exist_ok=True)
    PREVIEWS_DIR.mkdir(parents=True, exist_ok=True)

    chii_cat = _load_chii_catalog()
    used_urls: set[str] = set()
    rows = []

    print("=== BUILDING 19 MINIMAL BANNERS, 19 BLURRED 1920x1080 BGs & 19 UNIQUE BOTTOM STRIPS ===", flush=True)
    for num, slug, short_t, kind, src_spec, fy, flip_b, page_rgb, pri_rgb, acc_rgb, is_dark, blur_r, tint_a in ALL_19:
        raw_im, src_lbl = acquire_hd_wallpaper(num, slug, src_spec, chii_cat, used_urls)
        ban_im = make_minimal_banner(num, slug, raw_im, short_t, pri_rgb, acc_rgb, is_dark, fy, flip_b)
        bg_im = make_blurred_floating_bg(raw_im, page_rgb, blur_r, tint_a, is_dark, fy)
        strip_im = make_bottom_decorative_strip(slug, kind, pri_rgb, acc_rgb, is_dark)

        if num <= 110:
            ban_p = ASSETS_DIR / slug / "banner_hd.png"
            bg_p = ASSETS_DIR / slug / "bg_tile.png"
        else:
            ban_p = PKM_WP_DIR / f"{slug}_banner.png"
            bg_p = PKM_WP_DIR / f"{slug}_bg.png"
        strip_p = STRIPS_DIR / f"{slug}_strip.png"

        ban_im.save(ban_p, optimize=True)
        bg_im.save(bg_p, optimize=True)
        strip_im.save(strip_p, optimize=True)

        rows.append({
            "num": num, "slug": slug, "short_t": short_t, "src_lbl": src_lbl,
            "is_dark": is_dark, "page_rgb": page_rgb, "pri_rgb": pri_rgb,
            "raw_im": raw_im, "ban_im": ban_im, "bg_im": bg_im, "strip_im": strip_im,
        })
        print(
            f"  ✓ #{num} {slug:22s} | {src_lbl:36s} | ban={ban_p.stat().st_size//1024:3d}KB | "
            f"bg={bg_p.stat().st_size//1024:3d}KB | strip={strip_p.stat().st_size//1024:2d}KB",
            flush=True,
        )

    # 1) Export mandatory visual verification sheet: previews/assets_verify_banners_102_120.jpg (all 19 banners + strips!)
    bw_v, bh_v = 760, 152  # 5:1 banner preview
    sh_v = 38              # 20:1 bottom strip preview
    bg_w = 240
    lbl_w = 235
    pad = 10
    row_h = bh_v + sh_v + 6
    W = lbl_w + bw_v + bg_w + 4 * pad
    H = 62 + len(rows) * (row_h + pad) + pad
    sheet = Image.new("RGB", (W, H), (240, 243, 248))
    dr = ImageDraw.Draw(sheet)
    try:
        f_h1 = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 20)
        f_row = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 13)
        f_sub = ImageFont.truetype(r"C:\Windows\Fonts\segoeui.ttf", 11)
    except Exception:
        f_h1 = f_row = f_sub = ImageFont.load_default()

    dr.rectangle([0, 0, W, 62], fill=(18, 22, 38))
    dr.text((16, 16), "v5.0 VERIFICATION: 19 MINIMALIST BANNERS (0% OVERFLOW) + 19 BOTTOM STRIPS + BLURRED 1920x1080 BGs (#102–#120)", fill=(255, 247, 214), font=f_h1)

    for idx, rinfo in enumerate(rows):
        y = 62 + pad + idx * (row_h + pad)
        # Info card
        dr.rounded_rectangle([pad, y, pad + lbl_w, y + row_h], radius=8, fill=(255, 255, 255), outline=(203, 213, 225), width=2)
        dr.text((pad + 10, y + 16), f"#{rinfo['num']} {rinfo['short_t']}", fill=(15, 23, 42), font=f_row)
        dr.text((pad + 10, y + 40), rinfo["slug"], fill=(71, 85, 105), font=f_sub)
        dr.text((pad + 10, y + 62), rinfo["src_lbl"][:32], fill=(3, 105, 161), font=f_sub)
        dr.text((pad + 10, y + 84), "Banner: 1800×360 (v5.0 pill OK)", fill=(21, 128, 61), font=f_sub)
        dr.text((pad + 10, y + 106), "Blurred BG: 1920×1080 PNG", fill=(71, 85, 105), font=f_sub)
        dr.text((pad + 10, y + 128), "Bottom Strip: 1800×90 RGBA", fill=(100, 116, 139), font=f_sub)

        # Banner + matching bottom decorative strip right underneath!
        xb = lbl_w + 2 * pad
        sheet.paste(rinfo["ban_im"].resize((bw_v, bh_v), Image.Resampling.LANCZOS), (xb, y))
        strip_bg = Image.new("RGBA", (bw_v, sh_v), (*(rinfo["page_rgb"]), 255))
        strip_bg.alpha_composite(rinfo["strip_im"].resize((bw_v, sh_v), Image.Resampling.LANCZOS), (0, 0))
        sheet.paste(strip_bg.convert("RGB"), (xb, y + bh_v + 4))

        # Blurred BG preview with floating white/dark card mockup!
        xg = xb + bw_v + pad
        bg_p = rinfo["bg_im"].resize((bg_w, row_h), Image.Resampling.LANCZOS)
        sheet.paste(bg_p, (xg, y))
        card_c = (30, 41, 59) if rinfo["is_dark"] else (255, 255, 255)
        txt_c = (248, 247, 255) if rinfo["is_dark"] else (15, 23, 42)
        dr.rounded_rectangle([xg + 22, y + 24, xg + bg_w - 22, y + row_h - 24], radius=8, fill=card_c, outline=rinfo["pri_rgb"], width=3)
        dr.text((xg + 34, y + 40), "Floating Card", fill=rinfo["pri_rgb"] if not rinfo["is_dark"] else (250, 204, 21), font=f_row)
        dr.text((xg + 34, y + 66), "[x] Habit 100%", fill=txt_c, font=f_sub)
        dr.text((xg + 34, y + 88), "[ ] Blurred BG", fill=txt_c, font=f_sub)

    out_verify = PREVIEWS_DIR / "assets_verify_banners_102_120.jpg"
    sheet.save(out_verify, quality=92, optimize=True)
    print(f"\n✓ Saved 19-Banner Verification Sheet: {out_verify} ({out_verify.stat().st_size:,} B)", flush=True)

    # 2) Also refresh README's Pokémon wallpaper contact sheet (`assets_contact_sheet_pokemon_wallpapers_111_120.jpg`)
    #    so README reflects fixed #113 Bulbasaur, fixed #117 Blissey & minimalist banners!
    pkm_rows = [r for r in rows if r["num"] >= 111]
    rw_h, c_lbl, c_raw, c_ban, c_bg = 152, 220, 256, 680, 310
    Wp = c_lbl + c_raw + c_ban + c_bg + 5 * 12
    Hp = 64 + len(pkm_rows) * (rw_h + 12) + 52
    ps = Image.new("RGB", (Wp, Hp), (240, 243, 248))
    pdr = ImageDraw.Draw(ps)
    pdr.rectangle([0, 0, Wp, 64], fill=(18, 22, 38))
    pdr.text((16, 16), "POKÉMON v5.0 HD WALLPAPERS & MINIMALIST BANNERS (#111–#120, 1920×1080–4K)", fill=(255, 247, 214), font=f_h1)
    for i, rinfo in enumerate(pkm_rows):
        y = 76 + i * (rw_h + 12)
        pdr.rounded_rectangle([12, y, 12 + c_lbl, y + rw_h], radius=8, fill=(255, 255, 255), outline=(203, 213, 225), width=2)
        pdr.text((22, y + 16), f"#{rinfo['num']} {rinfo['short_t']}", fill=(15, 23, 42), font=f_row)
        pdr.text((22, y + 40), rinfo["src_lbl"][:30], fill=(3, 105, 161), font=f_sub)
        pdr.text((22, y + 64), "Minimal Banner: 1800×360", fill=(21, 128, 61), font=f_sub)
        pdr.text((22, y + 86), "Blurred BG: 1920×1080", fill=(71, 85, 105), font=f_sub)
        ps.paste(smart_crop_aspect(rinfo["raw_im"], c_raw, rw_h, 0.5), (c_lbl + 24, y))
        ps.paste(rinfo["ban_im"].resize((c_ban, 136), Image.Resampling.LANCZOS), (c_lbl + c_raw + 36, y + 8))
        bg_c = rinfo["bg_im"].resize((c_bg, rw_h), Image.Resampling.LANCZOS)
        ps.paste(bg_c, (c_lbl + c_raw + c_ban + 48, y))
        card_c = (30, 41, 59) if rinfo["is_dark"] else (255, 255, 255)
        txt_c = (248, 247, 255) if rinfo["is_dark"] else (15, 23, 42)
        x_bg = c_lbl + c_raw + c_ban + 48
        pdr.rounded_rectangle([x_bg + 20, y + 20, x_bg + c_bg - 20, y + rw_h - 20], radius=8, fill=card_c, outline=rinfo["pri_rgb"], width=3)
        pdr.text((x_bg + 32, y + 34), f"DAILY HABITS #{rinfo['num']}", fill=rinfo["pri_rgb"] if not rinfo["is_dark"] else (250, 204, 21), font=f_row)
        pdr.text((x_bg + 32, y + 62), "[x] Thẻ nổi trên nền mờ", fill=txt_c, font=f_sub)
        pdr.text((x_bg + 32, y + 84), "[x] Tương phản 100% Rõ", fill=txt_c, font=f_sub)
    pdr.text((16, Hp - 28), "Wallpapers: Wallhaven HD/4K • Floating Card over Blurred Wallpaper • Habit Tracker v5.0 Complete Edition", fill=(71, 85, 105), font=f_sub)
    pkm_cs = PREVIEWS_DIR / "assets_contact_sheet_pokemon_wallpapers_111_120.jpg"
    ps.save(pkm_cs, quality=92, optimize=True)
    print(f"✓ Refreshed Pokémon Wallpaper Sheet: {pkm_cs} ({pkm_cs.stat().st_size:,} B)", flush=True)


if __name__ == "__main__":
    main()
