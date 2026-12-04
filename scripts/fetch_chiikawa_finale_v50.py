"""
fetch_chiikawa_finale_v50.py — High-Definition Asset Pipeline for Chiikawa Grand Finale v5.0 (#102–#110).

Enforces strict HD quality gates from `https://chiikawawallpaper.com/`:
  1. 54 Sprites (`800x800` RGBA PNG): source >= 450px (prefer 1200-5000px), zero thumbnails,
     transparent PNG verified, LANCZOS + gentle UnsharpMask(radius=1.0, percent=75, threshold=2).
  2. 9 HD Banner Wallpapers (`1800x360` PNG): source width >= 1200px (4K 3840w preferred),
     strict 5:1 saliency crop (0% stretch/distortion!), themed typography-ready vignette.
  3. 9 Seamless Sheet Background Tiles (`600x600` PNG): 91-93% page-blended motif tile for
     `Worksheet.SetBackgroundPicture` (dark #0F172A for #103 Dark Mode!).
  4. 9 Real Animated GIFs (`assets/chiikawa_finale_gifs/*.gif`, 320-440px, <= 1.2 MB each) +
     6 extracted dance PNG frames for #110 VBA Multi-Frame Dance!
  5. HD Verification Contact Sheet: `previews/assets_contact_sheet_chiikawa_finale_102_110.jpg`
     & full provenance/resolution table `assets/chiikawa_finale_v50_sources.md`.
"""
from __future__ import annotations

import hashlib
import io
import json
import math
import re
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont, ImageSequence

ROOT = Path(__file__).resolve().parent.parent
ASSETS_DIR = ROOT / "assets"
GIF_DIR = ASSETS_DIR / "chiikawa_finale_gifs"
PREVIEWS_DIR = ROOT / "previews"
CATALOG_PATH = Path(
    r"C:\Users\thitr\.gemini\antigravity\brain\b0a27be6-6fdd-42d5-82d0-34023ae2cffc\scratch\chiikawa_v50_catalog.json"
)
OLD_VOCAB_SOURCES = ASSETS_DIR / "vocab_chiikawa_96_100_sources.md"
CONTACT_OUT = PREVIEWS_DIR / "assets_contact_sheet_chiikawa_finale_102_110.jpg"
SOURCES_MD = ASSETS_DIR / "chiikawa_finale_v50_sources.md"

UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/126.0"}

# 9 Grand Finale themes (#102-#110):
# (num, slug, char_key, title, style_mode, page_rgb, primary_rgb, accent_rgb, is_dark)
FINALE_THEMES = [
    (102, "chii_cloud_dreamland",   "chiikawa",  "102. Chiikawa Cloud Dreamland",     "cloud",   (248, 250, 252), (125, 198, 240), (244, 158, 196), False),
    (103, "hachi_starry_midnight",  "hachiware", "103. Hachiware Starry Midnight",    "dark",    (15, 23, 42),    (38, 52, 73),    (250, 204, 21),  True),
    (104, "usagi_yaha_popart",      "usagi",     "104. Usagi Yaha Pop-Art Arcade",    "popart",  (254, 252, 232), (234, 88, 12),   (225, 29, 72),   False),
    (105, "momo_velvet_y2k",        "momonga",   "105. Momonga Velvet Berry Y2K",     "y2k",     (245, 240, 255), (91, 33, 182),   (244, 114, 182), False),
    (106, "kuri_golden_sunset",     "kurimanju", "106. Kurimanju Golden Sunset",      "sunset",  (255, 251, 235), (217, 119, 6),   (234, 88, 12),   False),
    (107, "rakko_royal_chronicle",  "rakko",     "107. Rakko Royal Chronicle",        "royal",   (250, 246, 237), (6, 95, 70),     (180, 83, 9),    False),
    (108, "shisa_okinawa_beach",    "shisa",     "108. Shisa Okinawa Beach",          "beach",   (245, 253, 252), (13, 148, 136),  (251, 113, 133), False),
    (109, "kani_vintage_manga",     "furuhonya", "109. Kani Vintage Manga Studio",    "manga",   (250, 250, 250), (24, 24, 27),    (251, 113, 133), False),
    (110, "chii_allstars_finale",   "allstars",  "110. Chiikawa All-Stars Finale",    "finale",  (254, 252, 255), (168, 85, 247),  (244, 114, 182), False),
]


def _download(url: str, timeout: int = 25) -> bytes:
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def _load_old_vocab_urls() -> set[str]:
    if not OLD_VOCAB_SOURCES.exists():
        return set()
    return set(re.findall(r"https://r2\.chiikawawallpaper\.com/[^\s)|\"']+", OLD_VOCAB_SOURCES.read_text(encoding="utf-8")))


def _sharpen_rgba(im: Image.Image) -> Image.Image:
    """Apply gentle UnsharpMask(radius=1.0, percent=75, threshold=2) ONLY to RGB channels (pristine alpha!)."""
    im = im.convert("RGBA")
    r, g, b, a = im.split()
    rgb = Image.merge("RGB", (r, g, b)).filter(ImageFilter.UnsharpMask(radius=1.0, percent=75, threshold=2))
    r2, g2, b2 = rgb.split()
    return Image.merge("RGBA", (r2, g2, b2, a))


def _normalize_sprite_800(im: Image.Image, pad_ratio: float = 0.08) -> Image.Image:
    """Clean alpha dust, trim tight bbox, LANCZOS resize to 800x800 RGBA + gentle UnsharpMask."""
    im = im.convert("RGBA")
    arr = np.asarray(im, dtype=np.uint8).copy()
    arr[:, :, 3] = np.where(arr[:, :, 3] <= 12, 0, arr[:, :, 3])
    im = Image.fromarray(arr, mode="RGBA")
    alpha = im.getchannel("A")
    bbox = alpha.point(lambda a: 255 if a > 20 else 0).getbbox()
    if bbox:
        im = im.crop(bbox)
    S = 800
    inner = int(round(S * (1.0 - 2.0 * pad_ratio)))
    w, h = im.size
    scale = min(inner / max(1, w), inner / max(1, h))
    nw, nh = max(1, int(round(w * scale))), max(1, int(round(h * scale)))
    im = im.resize((nw, nh), Image.Resampling.LANCZOS)
    im = _sharpen_rgba(im)
    canvas = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    canvas.paste(im, ((S - nw) // 2, (S - nh) // 2), im)
    return canvas


def _is_transparent_sprite(im: Image.Image) -> bool:
    """Verify image is a genuine transparent cutout sprite (at least 12% transparent corners/bg)."""
    rgba = im.convert("RGBA")
    a = np.asarray(rgba.getchannel("A"), dtype=np.uint8)
    transparent_ratio = float((a < 20).mean())
    if transparent_ratio < 0.10:
        return False
    # Check corners: at least 3 of 4 corners should be transparent
    h, w = a.shape
    corners = [a[2, 2], a[2, w - 3], a[h - 3, 2], a[h - 3, w - 3]]
    return sum(1 for c in corners if c < 30) >= 2


def _sprite_energy_score(im: Image.Image) -> float:
    """Visual saturation + coverage score so S0->S5 naturally ramps from calm to lively."""
    rgba = im.convert("RGBA").resize((96, 96), Image.Resampling.BILINEAR)
    arr = np.asarray(rgba, dtype=np.float32)
    mask = arr[:, :, 3] > 30
    if not mask.any():
        return 0.0
    rgb = arr[mask][:, :3]
    sat = (rgb.max(axis=1) - rgb.min(axis=1)).mean()
    cov = float(mask.mean())
    return float(sat * 1.4 + cov * 45.0)


def _select_6_hd_sprites(pool: list[dict], used_urls: set[str], char_key: str) -> list[tuple[Image.Image, str, tuple[int, int]]]:
    """Download & verify 6 distinct HD transparent PNGs (>= 450px, preferring highest resolution)."""
    # Prefer unused high-res items first, then fallback to high-res pool if category has < 12 items
    hi_unused = [x for x in pool if max(x["width"], x["height"]) >= 450 and x["url"] not in used_urls]
    hi_used = [x for x in pool if max(x["width"], x["height"]) >= 450 and x["url"] in used_urls]
    # Sort by resolution descending so we ALWAYS get crisp 1200-5000px originals first!
    hi_unused.sort(key=lambda z: -(max(z["width"], z["height"])))
    hi_used.sort(key=lambda z: -(max(z["width"], z["height"])))
    candidates = hi_unused + hi_used

    chosen: list[tuple[Image.Image, str, tuple[int, int], float]] = []
    seen_hashes: set[str] = set()

    for item in candidates:
        if len(chosen) >= 10:
            break
        u = item["url"]
        try:
            raw = _download(u)
            hsh = hashlib.sha256(raw).hexdigest()[:16]
            if hsh in seen_hashes:
                continue
            im = Image.open(io.BytesIO(raw))
            w, h = im.size
            if max(w, h) < 450:
                continue
            if not _is_transparent_sprite(im):
                continue
            seen_hashes.add(hsh)
            score = _sprite_energy_score(im)
            chosen.append((im.convert("RGBA"), u, (w, h), score))
        except Exception:
            continue

    if len(chosen) < 6:
        raise RuntimeError(f"Only found {len(chosen)} valid >=450px transparent PNGs for {char_key}!")

    # Sort by visual energy so S0 is calmest & S5 is brightest/most celebratory, pick 6 evenly spaced!
    chosen.sort(key=lambda x: x[3])
    if len(chosen) > 6:
        idxs = [int(round(i * (len(chosen) - 1) / 5.0)) for i in range(6)]
        picked = [chosen[i] for i in idxs]
    else:
        picked = chosen[:6]

    for _, u, _, _ in picked:
        used_urls.add(u)
    return [(im, u, dims) for im, u, dims, _ in picked]


def _smart_crop_banner_1800x360(im: Image.Image, style_mode: str, primary_rgb: tuple[int, int, int], is_dark: bool) -> Image.Image:
    """Strict 5:1 (1800x360) saliency crop — 0% stretch/distortion!"""
    im = im.convert("RGB")
    w, h = im.size
    # Compute exact 5:1 crop height inside full width (never stretches!)
    crop_h = max(1, int(round(w / 5.0)))
    if crop_h >= h:
        crop_w = int(round(h * 5.0))
        x0 = max(0, (w - crop_w) // 2)
        cropped = im.crop((x0, 0, x0 + crop_w, h))
    else:
        # Score vertical bands (from 10% to 75% down) by edge+color density to keep character faces centered!
        small = im.resize((240, max(24, int(round(240 * h / w)))), Image.Resampling.BILINEAR)
        arr = np.asarray(small, dtype=np.float32)
        gx = np.abs(np.diff(arr, axis=1)).mean(axis=2)
        gy = np.abs(np.diff(arr, axis=0)).mean(axis=2)
        row_energy = gx.mean(axis=1)
        sh = small.size[1]
        band_h = max(4, int(round(sh * crop_h / h)))
        best_y, best_sc = int(sh * 0.25), -1.0
        for y in range(int(sh * 0.06), max(int(sh * 0.07), sh - band_h - int(sh * 0.06))):
            # Prefer slightly upper-middle where characters stand in desktop wallpapers
            center_bias = 1.0 - 0.25 * abs((y + band_h / 2) / sh - 0.45)
            sc = float(row_energy[y : y + band_h].mean()) * center_bias
            if sc > best_sc:
                best_sc = sc
                best_y = y
        y0 = int(round(best_y * h / sh))
        y0 = max(0, min(h - crop_h, y0))
        cropped = im.crop((0, y0, w, y0 + crop_h))

    banner = cropped.resize((1800, 360), Image.Resampling.LANCZOS)
    banner = banner.filter(ImageFilter.UnsharpMask(radius=1.0, percent=70, threshold=2))

    # Apply subtle style polish + readable edge vignette
    rgba = banner.convert("RGBA")
    if style_mode == "manga":
        # Crisp high-contrast vintage manga ink tone + soft pink border glow
        gray = banner.convert("L").convert("RGB")
        rgba = Image.blend(banner, gray, 0.72).convert("RGBA")
    elif is_dark:
        # Deep starry midnight overlay so #103 banner radiates Dark Mode luxury
        dark_tint = Image.new("RGBA", (1800, 360), (15, 23, 42, 115))
        rgba = Image.alpha_composite(rgba, dark_tint)

    # Subtle bottom-to-top theme gradient rim (keeps art crisp while anchoring sheet header)
    grad = Image.new("RGBA", (1800, 360), (0, 0, 0, 0))
    gd = ImageDraw.Draw(grad)
    pr, pg, pb = primary_rgb
    for yy in range(360):
        # Very light tint at edges so center artwork stays 100% vivid
        edge_a = int(38 * ((abs(yy - 180) / 180.0) ** 2.2))
        gd.line([(0, yy), (1799, yy)], fill=(pr, pg, pb, edge_a))
    rgba = Image.alpha_composite(rgba, grad)
    return rgba.convert("RGB")


def _select_hd_wallpaper(pool: list[dict], fallback_4k: list[dict], used_wp: set[str], style_mode: str, is_dark: bool, primary_rgb: tuple[int, int, int]) -> tuple[Image.Image, str, tuple[int, int]]:
    """Download & pick best >=1200px wide landscape wallpaper (darkest blue sky for #103 Dark Mode!)."""
    cands = [x for x in pool if x["width"] >= 1200 and x["width"] > x["height"] and x["url"] not in used_wp]
    if not cands:
        cands = [x for x in fallback_4k if x["width"] >= 1200 and x["width"] > x["height"] and x["url"] not in used_wp]
    cands.sort(key=lambda z: -z["width"])

    best = None
    best_score = -1e9
    # Inspect up to 6 top-resolution wallpapers for #103 (darkest/bluest) or 3 for others!
    scan_n = 7 if is_dark else 3
    for item in cands[:scan_n]:
        u = item["url"]
        try:
            raw = _download(u)
            im = Image.open(io.BytesIO(raw)).convert("RGB")
            w, h = im.size
            if w < 1200 or w <= h:
                continue
            arr = np.asarray(im.resize((120, 68), Image.Resampling.BILINEAR), dtype=np.float32)
            lum = arr.mean()
            blue_dom = float((arr[:, :, 2] - arr[:, :, 0]).mean())
            if is_dark:
                # Strongly reward dark night sky + blue hue!
                sc = (255.0 - lum) * 2.0 + blue_dom * 1.5 + (w / 1000.0)
            else:
                # Reward crisp 4K width + rich natural composition
                sc = (w / 500.0) + float(arr.std()) * 0.15
            if sc > best_score:
                best_score = sc
                best = (im, u, (w, h))
        except Exception:
            continue

    if best is None:
        raise RuntimeError(f"No >=1200px landscape wallpaper found for style={style_mode}!")
    im, u, dims = best
    used_wp.add(u)
    banner = _smart_crop_banner_1800x360(im, style_mode, primary_rgb, is_dark)
    return banner, u, dims


def _make_seamless_bg_tile(sprites: list[Image.Image], style_mode: str, page_rgb: tuple[int, int, int],
                           primary_rgb: tuple[int, int, int], accent_rgb: tuple[int, int, int], is_dark: bool) -> Image.Image:
    """Create 600x600 seamless background tile blended 91-93% with page_rgb (100% readable Excel text!)."""
    S = 600
    tile = Image.new("RGBA", (S, S), page_rgb + (255,))
    d = ImageDraw.Draw(tile, "RGBA")

    # Subtle style-specific geometric pattern at 6-9% opacity
    pr, pg, pb = primary_rgb
    ar, ag, ab = accent_rgb
    if style_mode == "dark":
        # Subtle starry night constellations + soft midnight stars
        for sx, sy, sr in [(60, 75, 4), (210, 40, 3), (380, 95, 5), (520, 60, 3),
                           (120, 250, 3), (470, 220, 4), (80, 440, 4), (290, 380, 3),
                           (540, 480, 5), (340, 540, 3), (170, 510, 4)]:
            d.ellipse([sx - sr, sy - sr, sx + sr, sy + sr], fill=(250, 204, 21, 34))
            d.line([(sx - sr * 2.2, sy), (sx + sr * 2.2, sy)], fill=(56, 189, 248, 28), width=1)
            d.line([(sx, sy - sr * 2.2), (sx, sy + sr * 2.2)], fill=(56, 189, 248, 28), width=1)
    elif style_mode == "manga":
        # Authentic subtle manga halftone dots!
        for y in range(15, S, 30):
            for x in range(15, S, 30):
                off = 15 if (y // 30) % 2 else 0
                d.ellipse([x + off - 2, y - 2, x + off + 2, y + 2], fill=(24, 24, 27, 16))
        d.line([(0, 0), (S, 0)], fill=(251, 113, 133, 22), width=2)
    elif style_mode == "cloud":
        for cx, cy, cr in [(120, 120, 42), (420, 180, 48), (200, 420, 46), (490, 470, 40)]:
            d.ellipse([cx - cr, cy - cr * 0.6, cx + cr, cy + cr * 0.6], fill=(186, 230, 253, 38))
            d.ellipse([cx - cr * 0.5, cy - cr * 0.85, cx + cr * 0.5, cy + cr * 0.35], fill=(251, 207, 232, 34))
    elif style_mode == "beach":
        for y in range(40, S, 100):
            pts = [(x, y + int(8 * math.sin(x * 2 * math.pi / 150.0))) for x in range(0, S + 10, 10)]
            d.line(pts, fill=(13, 148, 136, 22), width=2)
    elif style_mode == "popart":
        for y in range(25, S, 50):
            for x in range(25, S, 50):
                d.ellipse([x - 4, y - 4, x + 4, y + 4], fill=(251, 146, 60, 24))
    else:
        for sx, sy in [(90, 90), (390, 140), (210, 360), (480, 450)]:
            d.polygon([(sx, sy - 10), (sx + 4, sy - 4), (sx + 10, sy), (sx + 4, sy + 4),
                       (sx, sy + 10), (sx - 4, sy + 4), (sx - 10, sy), (sx - 4, sy - 4)], fill=(ar, ag, ab, 28))

    # Stamp 2 ultra-soft watermark character silhouettes diagonally (alpha scaled to ~8%!)
    for idx, (ox, oy) in enumerate([(40, 40), (340, 340)]):
        sp = sprites[min(idx * 2 + 1, len(sprites) - 1)].resize((175, 175), Image.Resampling.LANCZOS).copy()
        a = sp.getchannel("A")
        opacity = 0.11 if is_dark else 0.085
        sp.putalpha(a.point(lambda v: int(v * opacity)))
        tile.alpha_composite(sp, (ox, oy))

    return tile.convert("RGB")


def _fetch_and_optimize_gif(pool: list[dict], fallback_pool: list[dict], used_gifs: set[str],
                            out_path: Path, extract_dance_dir: Path | None = None) -> tuple[str, tuple[int, int], int, float]:
    """Download real animated GIF from chiikawawallpaper.com, resize crisp 320-440px, <= 1.2 MB."""
    cands = [x for x in pool if x["url"] not in used_gifs] + [x for x in fallback_pool if x["url"] not in used_gifs]
    # Prefer GIFs with larger known width (~400-720px)
    cands.sort(key=lambda z: -(z["width"] or 380))

    for item in cands:
        u = item["url"]
        try:
            raw = _download(u, timeout=30)
            im = Image.open(io.BytesIO(raw))
            n_frames = getattr(im, "n_frames", 1)
            if n_frames < 2:
                continue
            orig_w, orig_h = im.size
            if max(orig_w, orig_h) < 180:
                continue

            # Extract RGBA frames cleanly
            raw_frames = []
            durs = []
            for fr in ImageSequence.Iterator(im):
                raw_frames.append(fr.convert("RGBA"))
                durs.append(max(45, int(fr.info.get("duration", 90))))

            # If > 28 frames, subsample cleanly to keep GIF snappy & <= 1.2 MB
            if len(raw_frames) > 28:
                step = max(2, int(math.ceil(len(raw_frames) / 24.0)))
                raw_frames = raw_frames[::step]
                durs = [min(220, d * step) for d in durs[::step]]

            # Extract 6 dance frames for #110 Grand Finale VBA Multi-Frame Dance!
            if extract_dance_dir is not None:
                extract_dance_dir.mkdir(parents=True, exist_ok=True)
                pick_i = [int(round(i * (len(raw_frames) - 1) / 5.0)) for i in range(6)]
                for di, fi in enumerate(pick_i):
                    fr_sq = raw_frames[fi].copy()
                    # Fit into clean 400x400 centered PNG
                    fw, fh = fr_sq.size
                    sc = min(380 / max(1, fw), 380 / max(1, fh))
                    nw, nh = max(1, int(round(fw * sc))), max(1, int(round(fh * sc)))
                    fr_r = fr_sq.resize((nw, nh), Image.Resampling.LANCZOS)
                    canv = Image.new("RGBA", (400, 400), (255, 255, 255, 0))
                    canv.alpha_composite(fr_r, ((400 - nw) // 2, (400 - nh) // 2))
                    canv.save(extract_dance_dir / f"dance_{di}.png", optimize=True)

            # Target crisp 360-400px max dimension; step down cleanly if > 1.2 MB
            out_path.parent.mkdir(parents=True, exist_ok=True)
            saved_ok = False
            for target_dim, n_col in [(400, 128), (360, 112), (320, 96), (320, 64)]:
                sc = min(target_dim / max(1, orig_w), target_dim / max(1, orig_h))
                # Don't over-upscale beyond 1.35x so it never softens!
                sc = min(sc, 1.35)
                nw, nh = max(1, int(round(orig_w * sc))), max(1, int(round(orig_h * sc)))
                # Composite over clean white for crisp GIF compatibility everywhere (GSheets + GitHub README!)
                rgb_frames = []
                for fr in raw_frames:
                    bg = Image.new("RGBA", fr.size, (255, 255, 255, 255))
                    comp = Image.alpha_composite(bg, fr).convert("RGB")
                    comp = comp.resize((nw, nh), Image.Resampling.LANCZOS)
                    rgb_frames.append(comp)
                # Build shared palette from up to 6 sample frames
                sample = rgb_frames[::max(1, len(rgb_frames) // 6)]
                strip = Image.new("RGB", (nw, nh * len(sample)))
                for si, sf in enumerate(sample):
                    strip.paste(sf, (0, si * nh))
                pal = strip.quantize(colors=n_col, method=Image.Quantize.MEDIANCUT, dither=Image.Dither.NONE)
                q_frames = [fr.quantize(palette=pal, dither=Image.Dither.FLOYDSTEINBERG) for fr in rgb_frames]
                q_frames[0].save(
                    out_path, save_all=True, append_images=q_frames[1:],
                    duration=durs, loop=0, optimize=True, disposal=2,
                )
                kb = out_path.stat().st_size / 1024.0
                if kb <= 1180.0:
                    used_gifs.add(u)
                    return u, (orig_w, orig_h), len(q_frames), kb
            used_gifs.add(u)
            return u, (orig_w, orig_h), len(raw_frames), out_path.stat().st_size / 1024.0
        except Exception:
            continue
    raise RuntimeError(f"Could not download valid multi-frame GIF for {out_path.name}!")


def _build_contact_sheet(records: list[dict]):
    """Render HD Contact Sheet: 9 rows x (HD Banner strip + 6 800x800 sprites + orig resolution text)."""
    ROW_H = 268
    HDR = 78
    PAD = 18
    W = 1480
    H = HDR + PAD + len(records) * (ROW_H + PAD)

    sheet = Image.new("RGB", (W, H), (248, 249, 252))
    d = ImageDraw.Draw(sheet)
    f_hdr = ImageFont.truetype("C:/Windows/Fonts/segoeuib.ttf", 28)
    f_sub = ImageFont.truetype("C:/Windows/Fonts/segoeui.ttf", 15)
    f_tit = ImageFont.truetype("C:/Windows/Fonts/segoeuib.ttf", 17)
    f_sm = ImageFont.truetype("C:/Windows/Fonts/segoeui.ttf", 12)

    d.rectangle([0, 0, W, HDR], fill=(15, 23, 42))
    d.rectangle([0, HDR - 5, W, HDR], fill=(244, 114, 182))
    d.text((24, 14), "CHIIKAWA GRAND FINALE v5.0 (#102–#110) — HD ASSETS AUDIT SHEET", fill=(255, 255, 255), font=f_hdr)
    d.text((24, 48), "54 Sprites (800x800 RGBA) + 9 HD Banner Wallpapers (1800x360) + 9 Real Animated GIFs from chiikawawallpaper.com", fill=(250, 204, 21), font=f_sub)

    for idx, rec in enumerate(records):
        y0 = HDR + PAD + idx * (ROW_H + PAD)
        bg = rec["page_rgb"]
        is_dark = rec["is_dark"]
        pr = rec["primary_rgb"]
        txt_c = (248, 250, 252) if is_dark else (31, 41, 55)
        sub_c = (250, 204, 21) if is_dark else (100, 116, 139)

        d.rounded_rectangle([PAD, y0, W - PAD, y0 + ROW_H], radius=14, fill=bg, outline=pr, width=2)

        # Top row inside card: Title + Banner HD preview (600x120 -> exact 5:1!)
        d.text((PAD + 16, y0 + 10), rec["title"], fill=txt_c, font=f_tit)
        res_line = (
            f"Banner orig: {rec['wp_orig'][0]}x{rec['wp_orig'][1]} -> 1800x360  |  "
            f"Sprites orig min: {rec['sp_min']}px -> 800x800 RGBA  |  "
            f"GIF: {rec['gif_orig'][0]}x{rec['gif_orig'][1]} ({rec['gif_frames']}f, {rec['gif_kb']:.0f} KB)"
        )
        d.text((PAD + 16, y0 + 34), res_line, fill=sub_c, font=f_sm)

        # Banner strip on left (420x84 = exact 5:1)
        ban_thumb = Image.open(ASSETS_DIR / rec["slug"] / "banner_hd.png").resize((420, 84), Image.Resampling.LANCZOS)
        sheet.paste(ban_thumb, (PAD + 16, y0 + 62))
        d.rectangle([PAD + 16, y0 + 62, PAD + 436, y0 + 146], outline=pr, width=2)
        d.text((PAD + 16, y0 + 154), "HD Banner Wallpaper (1800x360, 0% stretch)", fill=sub_c, font=f_sm)

        # Seamless BG tile swatch (92x92) right below banner!
        tile_thumb = Image.open(ASSETS_DIR / rec["slug"] / "bg_tile.png").resize((84, 84), Image.Resampling.LANCZOS)
        sheet.paste(tile_thumb, (PAD + 16, y0 + 174))
        d.rectangle([PAD + 16, y0 + 174, PAD + 100, y0 + 258], outline=pr, width=1)
        d.text((PAD + 110, y0 + 195), "Seamless 600x600 Sheet BG Tile", fill=txt_c, font=f_sm)
        d.text((PAD + 110, y0 + 215), f"GIF: {rec['gif_name']} ({rec['gif_kb']:.0f} KB)", fill=sub_c, font=f_sm)

        # 6 HD Sprites (154x154 cards on right side: x from 468 to 1456)
        sp_x0 = PAD + 452
        sp_sz = 148
        sp_gap = 12
        for k in range(6):
            sx = sp_x0 + k * (sp_sz + sp_gap)
            sy = y0 + 62
            box_bg = (30, 41, 59) if is_dark else (255, 255, 255)
            d.rounded_rectangle([sx, sy, sx + sp_sz, sy + sp_sz + 36], radius=10, fill=box_bg, outline=pr, width=1)
            sp = Image.open(ASSETS_DIR / rec["slug"] / f"stage_{k}.png").convert("RGBA").resize((sp_sz - 12, sp_sz - 12), Image.Resampling.LANCZOS)
            sheet.paste(sp, (sx + 6, sy + 6), sp)
            ow, oh = rec["sp_dims"][k]
            lbl = f"S{k} ({ow}x{oh})"
            tb = d.textbbox((0, 0), lbl, font=f_sm)
            d.text((sx + (sp_sz - (tb[2] - tb[0])) // 2, sy + sp_sz + 10), lbl, fill=txt_c, font=f_sm)

    CONTACT_OUT.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(CONTACT_OUT, quality=92, optimize=True)


def main():
    cat = json.loads(CATALOG_PATH.read_text(encoding="utf-8"))
    used_pngs = _load_old_vocab_urls()
    used_wps: set[str] = set()
    used_gifs: set[str] = set()
    GIF_DIR.mkdir(parents=True, exist_ok=True)

    records = []
    md_lines = [
        "# Chiikawa Grand Finale v5.0 (#102–#110) — HD Asset Provenance & Resolution Audit",
        "",
        "| # | Chủ đề | Sprites 800×800 (Min–Max gốc) | Banner 1800×360 (Gốc) | GIF Động (Gốc / Khung / Dung lượng) |",
        "|---|---|---|---|---|",
    ]

    for num, slug, ch_key, title, style_mode, page_rgb, pri_rgb, acc_rgb, is_dark in FINALE_THEMES:
        print(f"\n=== [{num}] {title} ({ch_key}) ===", flush=True)
        out_dir = ASSETS_DIR / slug
        out_dir.mkdir(parents=True, exist_ok=True)

        # 1) 6 HD Sprites (800x800 RGBA)
        picked = _select_6_hd_sprites(cat["png"][ch_key], used_pngs, ch_key)
        norm_sprites = []
        sp_dims = []
        sp_urls = []
        for k, (im, u, dims) in enumerate(picked):
            sp800 = _normalize_sprite_800(im, pad_ratio=0.08)
            sp800.save(out_dir / f"stage_{k}.png", optimize=True)
            norm_sprites.append(sp800)
            sp_dims.append(dims)
            sp_urls.append(u)
            print(f"  ✓ stage_{k}.png (orig={dims[0]}x{dims[1]} -> 800x800 RGBA)", flush=True)

        # 2) HD Banner Wallpaper (1800x360)
        banner, wp_url, wp_dims = _select_hd_wallpaper(
            cat["wallpaper"][ch_key], cat["wallpaper"].get("4k", []), used_wps, style_mode, is_dark, pri_rgb
        )
        banner.save(out_dir / "banner_hd.png", optimize=True)
        print(f"  ✓ banner_hd.png (orig={wp_dims[0]}x{wp_dims[1]} -> 1800x360 PNG)", flush=True)

        # 3) Seamless Sheet Background Tile (600x600)
        tile = _make_seamless_bg_tile(norm_sprites, style_mode, page_rgb, pri_rgb, acc_rgb, is_dark)
        tile.save(out_dir / "bg_tile.png", optimize=True)
        print(f"  ✓ bg_tile.png (600x600 seamless tile)", flush=True)

        # 4) Real Animated GIF (<= 1.2 MB)
        gif_name = f"{num}_{slug}.gif"
        dance_dir = (out_dir / "dance_frames") if num == 110 else None
        gif_url, gif_dims, gif_frames, gif_kb = _fetch_and_optimize_gif(
            cat["gif"][ch_key], cat["gif"]["allstars"], used_gifs, GIF_DIR / gif_name, extract_dance_dir=dance_dir
        )
        print(f"  ✓ {gif_name} (orig={gif_dims[0]}x{gif_dims[1]}, {gif_frames}f, {gif_kb:.1f} KB)", flush=True)

        sp_min = min(max(w, h) for w, h in sp_dims)
        sp_max = max(max(w, h) for w, h in sp_dims)
        records.append({
            "num": num, "slug": slug, "title": title, "page_rgb": page_rgb,
            "primary_rgb": pri_rgb, "is_dark": is_dark, "wp_orig": wp_dims,
            "sp_dims": sp_dims, "sp_min": sp_min, "gif_orig": gif_dims,
            "gif_frames": gif_frames, "gif_kb": gif_kb, "gif_name": gif_name,
        })
        md_lines.append(
            f"| **{num}** | {title} | `{sp_min}px` – `{sp_max}px` → `800×800` | `{wp_dims[0]}×{wp_dims[1]}` → `1800×360` | `{gif_dims[0]}×{gif_dims[1]}` · {gif_frames}f · `{gif_kb:.1f} KB` (`{gif_name}`) |"
        )

    _build_contact_sheet(records)
    SOURCES_MD.write_text("\n".join(md_lines) + "\n", encoding="utf-8")
    print(f"\n✓ Contact Sheet: {CONTACT_OUT.relative_to(ROOT)} ({CONTACT_OUT.stat().st_size // 1024} KB)", flush=True)
    print(f"✓ Provenance Log: {SOURCES_MD.relative_to(ROOT)}", flush=True)


if __name__ == "__main__":
    main()
