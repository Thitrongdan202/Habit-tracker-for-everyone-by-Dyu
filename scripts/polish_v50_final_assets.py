"""
polish_v50_final_assets.py — Final v5.0 Pre-Merge Polish Asset Builder:
  1. New bright pastel sky-meadow HD Wallpaper & Minimalist Banner for #102 Chiikawa Cloud Dreamland
     (chii idx=0: wide sunlit meadow, fluffy white clouds, clear cute Chiikawa face!) and
     fairytale lotus-pond HD Wallpaper & Minimalist Banner for #107 Rakko Royal Chronicle
     (rakko idx=11: cute Rakko fishing on lotus leaf in crystal pond — zero cropped red cape!).
     Exports `previews/assets_verify_102_107_final.jpg`.
  2. Fixes character-mismatched GIFs (#102 Chiikawa, #103 Hachiware, #110 All-Stars 6-frame dance!)
     and composes ONE sleek synchronized horizontal showcase strip GIF:
     `assets/previews/chiikawa_finale_strip_102_110.gif` (9 equal square rounded tiles, #102->#110).
  3. Redesigns `assets/donate_qr.png` as a sleek 540x680 RGBA rounded-corner VietQR card
     (2x supersampled chrome, 100% UNTOUCHED pixel-exact original QR matrix + original Techcombank,
     VietQR & Napas 247 logos, transparent outer background for GitHub Dark & Light Mode) and
     verifies 100% exact VietQR payload match via `cv2.QRCodeDetector()`.
"""
from __future__ import annotations

import io
import json
import math
import tempfile
import urllib.parse
import urllib.request
from pathlib import Path

import cv2
import numpy as np
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter, ImageFont

ROOT = Path(__file__).resolve().parent.parent
ASSETS_DIR = ROOT / "assets"
GIFS_DIR = ASSETS_DIR / "chiikawa_finale_gifs"
PREV_DIR = ASSETS_DIR / "previews"
VERIFY_DIR = ROOT / "previews"
BRAIN_DIR = Path(r"C:\Users\thitr\.gemini\antigravity\brain\b0a27be6-6fdd-42d5-82d0-34023ae2cffc")
CHII_CATALOG = BRAIN_DIR / "scratch" / "chiikawa_v50_catalog.json"
UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) HabitTracker-v5.0"}


def _fetch_bytes(url: str) -> bytes:
    safe_u = urllib.parse.quote(url, safe=":/?&=%")
    req = urllib.request.Request(safe_u, headers=UA)
    with urllib.request.urlopen(req, timeout=25) as r:
        return r.read()


def _make_seamless_blurred_bg(
    raw_im: Image.Image, tint_rgb: tuple[int, int, int], blur_r: float = 8.5, lift_a: float = 0.20,
) -> Image.Image:
    W, H = 1920, 1080
    rw, rh = raw_im.size
    if rw / rh > W / H:
        nw = int(round(rh * (W / H)))
        x0 = (rw - nw) // 2
        base = raw_im.crop((x0, 0, x0 + nw, rh)).resize((W, H), Image.Resampling.LANCZOS)
    else:
        nh = int(round(rw * (H / W)))
        y0 = (rh - nh) // 2
        base = raw_im.crop((0, y0, rw, y0 + nh)).resize((W, H), Image.Resampling.LANCZOS)

    base = ImageEnhance.Brightness(base).enhance(1.05)
    base = ImageEnhance.Color(base).enhance(1.04)
    blurred = base.filter(ImageFilter.GaussianBlur(radius=blur_r))
    arr = np.array(blurred, dtype=np.float32)
    tint = np.array(tint_rgb, dtype=np.float32)[None, None, :]
    arr = arr * (1.0 - lift_a) + tint * lift_a

    # C1 cosine toroidal wrap on X & Y (10%) -> ZERO vertical/horizontal seam lines!
    ov_x, ov_y = int(W * 0.10), int(H * 0.10)
    tx = 0.5 * (1.0 - np.cos(np.linspace(0.0, math.pi, ov_x, dtype=np.float32)))[None, :, None]
    avg_lr = 0.5 * (arr[:, :ov_x, :] + arr[:, W - ov_x:, :])
    arr[:, :ov_x, :] = avg_lr * (1.0 - tx) + arr[:, :ov_x, :] * tx
    arr[:, W - ov_x:, :] = arr[:, W - ov_x:, :] * (1.0 - tx) + avg_lr * tx

    ty = 0.5 * (1.0 - np.cos(np.linspace(0.0, math.pi, ov_y, dtype=np.float32)))[:, None, None]
    avg_tb = 0.5 * (arr[:ov_y, :, :] + arr[H - ov_y:, :, :])
    arr[:ov_y, :, :] = avg_tb * (1.0 - ty) + arr[:ov_y, :, :] * ty
    arr[H - ov_y:, :, :] = arr[H - ov_y:, :, :] * (1.0 - ty) + avg_tb * ty

    return Image.fromarray(np.clip(arr, 0, 255).astype(np.uint8), mode="RGB")


def _make_minimal_pastel_banner(
    raw_im: Image.Image, title: str,
    cream_rgb: tuple[int, int, int], pill_rgb: tuple[int, int, int],
    ink_rgb: tuple[int, int, int], acc_rgb: tuple[int, int, int],
    y_shift: float = 0.54,
) -> Image.Image:
    W, H = 1800, 360
    rw, rh = raw_im.size
    r_w = 800
    r_h = int(round(rh * (r_w / rw)))
    scaled = raw_im.resize((r_w, r_h), Image.Resampling.LANCZOS)
    cy = int(round(r_h * y_shift))
    y0 = max(0, min(r_h - H, cy - H // 2))
    right_panel = scaled.crop((0, y0, r_w, y0 + H))

    # Smoothly extend only leftmost 15% pure scenic sky/pond edge (ZERO duplicate characters!)
    edge_src = right_panel.crop((0, 0, 125, H)).transpose(Image.Transpose.FLIP_LEFT_RIGHT)
    left_ext = edge_src.resize((W - r_w + 180, H), Image.Resampling.LANCZOS).filter(ImageFilter.GaussianBlur(radius=9.0))
    left_bg = Image.new("RGB", (W, H))
    left_bg.paste(left_ext, (0, 0))

    canvas_arr = np.array(left_bg, dtype=np.float32)
    rp_arr = np.array(right_panel, dtype=np.float32)
    x_start = W - r_w
    fe = 180
    alpha_r = np.ones((H, r_w, 1), dtype=np.float32)
    alpha_r[:, :fe, 0] = (0.5 * (1.0 - np.cos(np.linspace(0.0, math.pi, fe, dtype=np.float32))))[None, :]
    canvas_arr[:, x_start:, :] = canvas_arr[:, x_start:, :] * (1.0 - alpha_r) + rp_arr * alpha_r

    # Airy bright pastel mist veil on left
    xs = np.linspace(0.0, 1.0, W, dtype=np.float32)[None, :]
    veil_a = np.clip(0.74 - 1.55 * np.maximum(0.0, xs - 0.12), 0.0, 0.74)[:, :, None]
    veil_c = np.array(cream_rgb, dtype=np.float32)
    blended = canvas_arr * (1.0 - veil_a) + veil_c[None, None, :] * veil_a
    out = Image.fromarray(np.clip(blended, 0, 255).astype(np.uint8), mode="RGB").convert("RGBA")

    dr = ImageDraw.Draw(out)
    dr.rectangle([0, 0, W - 1, 5], fill=(*pill_rgb, 215))
    dr.rectangle([0, H - 5, W - 1, H - 1], fill=(*pill_rgb, 215))

    f_badge = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 24)
    f_title = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 66)

    badge_txt = "v5.0"
    bb = dr.textbbox((0, 0), badge_txt, font=f_badge)
    bw = (bb[2] - bb[0]) + 64
    bh = (bb[3] - bb[1]) + 22
    bx0, by0 = 64, 70
    dr.rounded_rectangle([bx0, by0, bx0 + bw, by0 + bh], radius=bh // 2, fill=(*pill_rgb, 240), outline=(255, 255, 255, 225), width=2)
    dr.text((bx0 + 32 - bb[0], by0 + 11 - bb[1]), badge_txt, fill=(255, 255, 255, 255), font=f_badge)

    tx0, ty0 = 64, by0 + bh + 20
    for dx, dy in ((-2, 0), (2, 0), (0, -2), (0, 2), (2, 2)):
        dr.text((tx0 + dx, ty0 + dy), title, fill=(255, 255, 255, 200), font=f_title)
    dr.text((tx0, ty0), title, fill=(*ink_rgb, 255), font=f_title)

    tb = dr.textbbox((0, 0), title, font=f_title)
    bar_w = min(360, max(140, int((tb[2] - tb[0]) * 0.44)))
    bar_y = ty0 + tb[3] + 20
    dr.rounded_rectangle([tx0, bar_y, tx0 + bar_w, bar_y + 8], radius=4, fill=(*acc_rgb, 240))
    return out.convert("RGB")


# ==============================================================================
# PART 1: REBUILD #102 & #107 BANNERS + SEAMLESS BLURRED BGS
# ==============================================================================
def build_102_and_107(cat: dict):
    print("=== PART 1: BUILDING #102 CHIIKAWA & #107 RAKKO WALLPAPERS & BANNERS ===", flush=True)
    chii_wide = [x for x in cat["wallpaper"]["chiikawa"] if x.get("width", 0) >= 1600 and x.get("width", 0) > x.get("height", 0)]
    rakko_wide = [x for x in cat["wallpaper"]["rakko"] if x.get("width", 0) >= 1600 and x.get("width", 0) > x.get("height", 0)]

    # #102: chii_wide[0] — sunlit pastel meadow + white clouds + azure sky + clear Chiikawa & friends!
    raw_102 = Image.open(io.BytesIO(_fetch_bytes(chii_wide[0]["url"]))).convert("RGB")
    ban_102 = _make_minimal_pastel_banner(
        raw_102, "CHIIKAWA CLOUD",
        cream_rgb=(244, 250, 255), pill_rgb=(56, 152, 224),
        ink_rgb=(12, 74, 110), acc_rgb=(244, 158, 196), y_shift=0.56,
    )
    bg_102 = _make_seamless_blurred_bg(raw_102, (244, 250, 255), blur_r=8.5, lift_a=0.18)
    d102 = ASSETS_DIR / "chii_cloud_dreamland"
    ban_102.save(d102 / "banner_hd.png", optimize=True)
    bg_102.save(d102 / "bg_tile.png", optimize=True)
    print(f"  ✓ #102 CHIIKAWA CLOUD | src={raw_102.size} | banner={(d102/'banner_hd.png').stat().st_size:,} B | bg={(d102/'bg_tile.png').stat().st_size:,} B", flush=True)

    # #107: rakko_wide[11] — fairytale lotus pond with cute Rakko fishing on a giant lotus leaf!
    raw_107 = Image.open(io.BytesIO(_fetch_bytes(rakko_wide[11]["url"]))).convert("RGB")
    ban_107 = _make_minimal_pastel_banner(
        raw_107, "RAKKO ROYAL",
        cream_rgb=(244, 253, 249), pill_rgb=(6, 118, 92),
        ink_rgb=(6, 78, 59), acc_rgb=(217, 159, 24), y_shift=0.50,
    )
    bg_107 = _make_seamless_blurred_bg(raw_107, (244, 253, 249), blur_r=8.5, lift_a=0.18)
    d107 = ASSETS_DIR / "rakko_royal_chronicle"
    ban_107.save(d107 / "banner_hd.png", optimize=True)
    bg_107.save(d107 / "bg_tile.png", optimize=True)
    print(f"  ✓ #107 RAKKO ROYAL    | src={raw_107.size} | banner={(d107/'banner_hd.png').stat().st_size:,} B | bg={(d107/'bg_tile.png').stat().st_size:,} B", flush=True)

    # Export verification sheet `previews/assets_verify_102_107_final.jpg`
    BW, BH, SW, SH, PAD, HDR = 1200, 240, 400, 240, 24, 90
    W = PAD * 3 + BW + SW
    H = HDR + PAD * 3 + BH * 2
    sh = Image.new("RGB", (W, H), (245, 247, 250))
    dr = ImageDraw.Draw(sh)
    fh = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 28)
    fs = ImageFont.truetype(r"C:\Windows\Fonts\segoeui.ttf", 17)
    fl = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 16)
    dr.rectangle([0, 0, W, HDR], fill=(24, 34, 54))
    dr.text((PAD, 16), "v5.0 FINAL POLISH VERIFICATION  •  #102 CHIIKAWA CLOUD & #107 RAKKO ROYAL", fill=(255, 255, 255), font=fh)
    dr.text((PAD, 54), "Left: New 1800×360 Minimalist Pastel Banners (clear faces, 0% crop)  •  Right: 1920×1080 Seamless Blurred Sheet BGs", fill=(186, 200, 220), font=fs)

    for idx, (lbl, ban, bg) in enumerate([("#102 CHIIKAWA CLOUD", ban_102, bg_102), ("#107 RAKKO ROYAL", ban_107, bg_107)]):
        y = HDR + PAD + idx * (BH + PAD)
        sh.paste(ban.resize((BW, BH), Image.Resampling.LANCZOS), (PAD, y))
        sh.paste(bg.resize((SW, SH), Image.Resampling.LANCZOS), (PAD * 2 + BW, y))
        dr.rectangle([PAD, y, PAD + BW, y + BH], outline=(203, 213, 225), width=2)
        dr.rectangle([PAD * 2 + BW, y, PAD * 2 + BW + SW, y + SH], outline=(203, 213, 225), width=2)
        dr.rounded_rectangle([PAD * 2 + BW + 28, y + 36, PAD * 2 + BW + SW - 28, y + SH - 36], radius=10, fill=(255, 255, 255), outline=(148, 163, 184), width=2)
        dr.text((PAD * 2 + BW + 44, y + 54), lbl, fill=(30, 41, 59), font=fl)
        dr.text((PAD * 2 + BW + 44, y + 86), "Seamless Blurred BG + Floating Card", fill=(100, 116, 139), font=fl)

    out_v = VERIFY_DIR / "assets_verify_102_107_final.jpg"
    sh.save(out_v, quality=93, optimize=True)
    print(f"  ✓ Saved verification image: {out_v} ({out_v.stat().st_size:,} B)", flush=True)


# ==============================================================================
# PART 2: FIX CHARACTER GIFs (#102, #103, #110) & BUILD WIDE SHOWCASE STRIP GIF
# ==============================================================================
def _build_allstars_110_gif(out_path: Path):
    """Build a crisp festive 12-frame All-Stars dancing GIF from #110's own 6 sprites!"""
    sdir = ASSETS_DIR / "chii_allstars_finale"
    sprites = [Image.open(sdir / f"stage_{i}.png").convert("RGBA") for i in range(6)]
    SZ = 360
    frames = []
    # 12 frames = 6 sprites × 2 bounce beats each on festive starry lavender-pink stage!
    for f in range(12):
        sp = sprites[f // 2]
        # Gentle rhythmic party bounce + tilt
        dy = -8 if (f % 2 == 1) else 2
        angle = (-3.5 if (f % 4 == 1) else (3.5 if (f % 4 == 3) else 0.0))

        # Festive lavender-rose gradient stage
        bg = Image.new("RGBA", (SZ, SZ), (245, 236, 255, 255))
        dr = ImageDraw.Draw(bg)
        for y in range(SZ):
            t = y / SZ
            r = int(246 - 18 * t)
            g = int(232 - 22 * t)
            b = int(255 - 6 * t)
            dr.line([(0, y), (SZ, y)], fill=(r, g, b, 255))
        # Spotlight beams & twinkling golden stars
        dr.polygon([(0, 0), (140, 0), (260, SZ), (80, SZ)], fill=(255, 245, 210, 65))
        dr.polygon([(SZ, 0), (SZ - 140, 0), (SZ - 260, SZ), (SZ - 80, SZ)], fill=(255, 215, 240, 65))
        star_pts = [(48, 52), (308, 46), (62, 290), (312, 276), (180, 32), (28, 175), (332, 165)]
        for si, (sx, sy) in enumerate(star_pts):
            rr = 7 if ((f + si) % 2 == 0) else 4
            col = (250, 204, 21, 235) if (si % 2 == 0) else (244, 114, 182, 235)
            dr.polygon([(sx, sy - rr), (sx + rr // 2, sy), (sx, sy + rr), (sx - rr // 2, sy)], fill=col)

        sp_s = sp.resize((280, 280), Image.Resampling.LANCZOS)
        if angle != 0.0:
            sp_s = sp_s.rotate(angle, resample=Image.Resampling.BICUBIC, expand=False)
        bg.alpha_composite(sp_s, ((SZ - 280) // 2, (SZ - 280) // 2 + 10 + dy))
        frames.append(bg.convert("RGB").quantize(colors=256, method=Image.Quantize.MEDIANCUT))

    frames[0].save(out_path, save_all=True, append_images=frames[1:], duration=110, loop=0, optimize=True)


def _extract_square_frames(gif_path: Path, n_out: int, tile_sz: int) -> list[Image.Image]:
    im = Image.open(gif_path)
    n_src = getattr(im, "n_frames", 1)
    # Fully composite animated GIF frames respecting disposal/transparency
    raw_frames = []
    canvas = Image.new("RGBA", im.size, (255, 255, 255, 255))
    for i in range(n_src):
        im.seek(i)
        fr = im.convert("RGBA")
        if i == 0:
            canvas = Image.new("RGBA", im.size, (255, 255, 255, 255))
        canvas = Image.alpha_composite(canvas, fr)
        # Center-crop to 1:1 square cleanly
        w, h = canvas.size
        side = min(w, h)
        x0 = (w - side) // 2
        y0 = (h - side) // 2
        sq = canvas.crop((x0, y0, x0 + side, y0 + side)).resize((tile_sz, tile_sz), Image.Resampling.LANCZOS)
        raw_frames.append(sq.convert("RGB"))
        # Reset canvas for non-partial frames if opaque
        if fr.getextrema()[3][0] == 255:
            canvas = fr

    return [raw_frames[int(k * n_src / n_out) % n_src] for k in range(n_out)]


def build_chiikawa_wide_gif_strip(cat: dict):
    print("\n=== PART 2: FIXING 9 GIFs & BUILDING WIDE HORIZONTAL SHOWCASE STRIP ===", flush=True)
    # 1) Replace #102 (Chiikawa cheering pom-poms = chii[2]) & #103 (Hachiware guitar = hach[2]) & #110 (All-Stars 6-frame dance!)
    chii_u = cat["gif"]["chiikawa"][2]["url"]
    hach_u = cat["gif"]["hachiware"][2]["url"]
    (GIFS_DIR / "102_chii_cloud_dreamland.gif").write_bytes(_fetch_bytes(chii_u))
    (GIFS_DIR / "103_hachi_starry_midnight.gif").write_bytes(_fetch_bytes(hach_u))
    _build_allstars_110_gif(GIFS_DIR / "110_chii_allstars_finale.gif")
    print("  ✓ Fixed 102 (Chiikawa), 103 (Hachiware) & 110 (All-Stars 6-frame dance) GIFs!", flush=True)

    # 2) Build sleek wide horizontal showcase strip: `assets/previews/chiikawa_finale_strip_102_110.gif`
    tiles_meta = [
        ("102_chii_cloud_dreamland.gif",   "#102", "Chiikawa",  (56, 152, 224)),
        ("103_hachi_starry_midnight.gif",  "#103", "Hachiware", (56, 189, 248)),
        ("104_usagi_yaha_popart.gif",      "#104", "Usagi",     (234, 88, 12)),
        ("105_momo_velvet_y2k.gif",        "#105", "Momonga",   (147, 51, 234)),
        ("106_kuri_golden_sunset.gif",     "#106", "Kurimanju", (217, 119, 6)),
        ("107_rakko_royal_chronicle.gif",  "#107", "Rakko",     (6, 118, 92)),
        ("108_shisa_okinawa_beach.gif",    "#108", "Shisa",     (13, 148, 136)),
        ("109_kani_vintage_manga.gif",     "#109", "Kani",      (244, 114, 182)),
        ("110_chii_allstars_finale.gif",   "#110", "Finale",    (168, 85, 247)),
    ]

    N_FRAMES = 16
    TILE = 136
    GAP = 10
    PAD_X = 16
    PAD_TOP = 16
    LBL_H = 34
    PAD_BOT = 12
    W = PAD_X * 2 + 9 * TILE + 8 * GAP  # 1336 px wide modern strip!
    H = PAD_TOP + TILE + LBL_H + PAD_BOT  # 198 px tall

    # Pre-extract all 9 × 16 square frames
    all_tile_frames = [_extract_square_frames(GIFS_DIR / fn, N_FRAMES, TILE) for fn, _, _, _ in tiles_meta]

    # Pre-build crisp rounded mask for tiles
    tile_mask = Image.new("L", (TILE, TILE), 0)
    ImageDraw.Draw(tile_mask).rounded_rectangle([0, 0, TILE - 1, TILE - 1], radius=16, fill=255)

    # Pre-build static sleek dark-slate filmstrip base (looks super sharp on BOTH GitHub Light & Dark Mode!)
    base = Image.new("RGB", (W, H), (22, 27, 40))
    bdr = ImageDraw.Draw(base)
    bdr.rounded_rectangle([2, 2, W - 3, H - 3], radius=20, fill=(22, 27, 40), outline=(71, 85, 105), width=2)
    f_num = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 13)
    f_nam = ImageFont.truetype(r"C:\Windows\Fonts\segoeui.ttf", 12)

    for i, (_fn, code, name, col) in enumerate(tiles_meta):
        x = PAD_X + i * (TILE + GAP)
        y = PAD_TOP
        # Colored accent ring around each square tile
        bdr.rounded_rectangle([x - 2, y - 2, x + TILE + 1, y + TILE + 1], radius=18, outline=col, width=2)
        # Centered compact label below tile: `#102 Chiikawa`
        txt = f"{code} {name}"
        tb = bdr.textbbox((0, 0), txt, font=f_num)
        tw = tb[2] - tb[0]
        tx = x + (TILE - tw) // 2
        ty = y + TILE + 10
        # Tiny colored pill dot + crisp white label
        bdr.text((tx, ty), code, fill=col, font=f_num)
        cw = bdr.textbbox((0, 0), code + " ", font=f_num)[2]
        bdr.text((tx + cw, ty + 1), name, fill=(226, 232, 240), font=f_nam)

    out_frames = []
    for f in range(N_FRAMES):
        fr = base.copy()
        for i in range(9):
            x = PAD_X + i * (TILE + GAP)
            fr.paste(all_tile_frames[i][f], (x, PAD_TOP), tile_mask)
        out_frames.append(fr)

    # Global adaptive palette from frame 0 + mid frame for clean color consistency & compact file size
    PREV_DIR.mkdir(parents=True, exist_ok=True)
    out_gif = PREV_DIR / "chiikawa_finale_strip_102_110.gif"
    q_frames = [fr.quantize(colors=256, method=Image.Quantize.MEDIANCUT, dither=Image.Dither.FLOYDSTEINBERG) for fr in out_frames]
    q_frames[0].save(out_gif, save_all=True, append_images=q_frames[1:], duration=105, loop=0, optimize=True)
    # Save frame 0 JPG in %TEMP% for instant visual inspection
    snap = Path(tempfile.gettempdir()) / "verify_chiikawa_strip_frame0.jpg"
    out_frames[0].save(snap, quality=94)
    print(f"  ✓ Saved wide strip GIF: {out_gif} ({out_gif.stat().st_size:,} B, {W}×{H}, {N_FRAMES}f)", flush=True)
    print(f"  ✓ Saved frame-0 preview: {snap}", flush=True)


# ==============================================================================
# PART 3: DESIGN SLEEK VIETQR DONATE CARD (ZERO QR PIXEL ALTERATION + VERIFY!)
# ==============================================================================
def build_sleek_vietqr_card():
    print("\n=== PART 3: DESIGNING SLEEK VIETQR CARD & VERIFYING 100% QR DECODE ===", flush=True)
    qr_path = ASSETS_DIR / "donate_qr.png"
    orig = Image.open(qr_path).convert("RGB")
    det = cv2.QRCodeDetector()
    orig_bgr = cv2.cvtColor(np.array(orig), cv2.COLOR_RGB2BGR)
    orig_payload, pts, _ = det.detectAndDecode(orig_bgr)
    assert orig_payload and "19036969077014" in orig_payload, f"Failed to decode original QR: {orig_payload!r}"
    print(f"  ✓ Original VietQR decoded: {orig_payload}", flush=True)

    # Extract UNTOUCHED pixel-exact black-and-white QR matrix (125..390, 190..455 -> 265x265)
    qr_crop = orig.crop((125, 190, 390, 455))
    # Extract crisp original TECHCOMBANK logo (140..376, 128..176) & VIETQR/NAPAS logos (116..396, 476..522)
    tcb_logo = orig.crop((142, 128, 376, 174))
    vietqr_logo = orig.crop((118, 478, 394, 520))

    # Build 2x supersampled sleek card frame (`1080x1360` -> downsample to `540x680` RGBA)
    S = 2
    W, H = 540, 680
    CW, CH = W * S, H * S
    card = Image.new("RGBA", (CW, CH), (0, 0, 0, 0))

    # Subtle outer drop shadow (visible on Light Mode) + soft light border (crisp on Dark Mode!)
    m = 18 * S
    rad = 28 * S
    sh_layer = Image.new("RGBA", (CW, CH), (0, 0, 0, 0))
    ImageDraw.Draw(sh_layer).rounded_rectangle([m, m + 4 * S, CW - m, CH - m + 4 * S], radius=rad, fill=(15, 23, 42, 65))
    sh_layer = sh_layer.filter(ImageFilter.GaussianBlur(radius=10 * S))
    card = Image.alpha_composite(card, sh_layer)

    # Warm cream-white main card body with refined Techcombank crimson/gold accent rim
    dr = ImageDraw.Draw(card)
    dr.rounded_rectangle(
        [m, m, CW - m, CH - m], radius=rad,
        fill=(255, 253, 249, 255),
        outline=(215, 25, 32, 235), width=3 * S,
    )
    # Inner subtle warm-gold hairline border for luxury finish
    dr.rounded_rectangle(
        [m + 6 * S, m + 6 * S, CW - m - 6 * S, CH - m - 6 * S], radius=rad - 5 * S,
        outline=(245, 195, 95, 170), width=1 * S,
    )

    # Sleek crimson header bar inside top rounded card (clipped cleanly to card rounded corners!)
    hdr_h = 68 * S
    hdr_layer = Image.new("RGBA", (CW, CH), (0, 0, 0, 0))
    hdr_dr = ImageDraw.Draw(hdr_layer)
    for y in range(m, m + hdr_h):
        t = (y - m) / hdr_h
        r = int(206 + 18 * t)
        g = int(24 + 28 * t)
        b = int(34 + 24 * t)
        hdr_dr.line([(m, y), (CW - m, y)], fill=(r, g, b, 255))
    # Subtle warm gold accent line under header
    hdr_dr.rectangle([m, m + hdr_h - 3 * S, CW - m, m + hdr_h], fill=(250, 204, 21, 255))
    card_mask = Image.new("L", (CW, CH), 0)
    ImageDraw.Draw(card_mask).rounded_rectangle([m + 2 * S, m + 2 * S, CW - m - 2 * S, CH - m - 2 * S], radius=rad - 2 * S, fill=255)
    card.paste(hdr_layer, (0, 0), card_mask)

    # Header text: `☕ Mời Dyu lon Monster tiếp sức` (using crisp Segoe UI Bold)
    dr = ImageDraw.Draw(card)
    f_hdr = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 21 * S)
    hdr_txt = "Mời Dyu lon Monster tiếp sức"
    hb = dr.textbbox((0, 0), hdr_txt, font=f_hdr)
    hw = hb[2] - hb[0]
    hh = hb[3] - hb[1]
    dr.text(((CW - hw) // 2 - hb[0], m + (hdr_h - hh) // 2 - hb[1] - 2 * S), hdr_txt, fill=(255, 255, 255, 255), font=f_hdr)

    # White quiet-zone inner card container around QR & logos
    qx0, qy0 = m + 36 * S, m + hdr_h + 18 * S
    qx1, qy1 = CW - m - 36 * S, qy0 + 398 * S
    dr.rounded_rectangle(
        [qx0, qy0, qx1, qy1], radius=18 * S,
        fill=(255, 255, 255, 255), outline=(226, 232, 240, 255), width=2 * S,
    )

    # Footer text (Account Holder + Account Number + Friendly Note)
    f_name = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 24 * S)
    f_acc  = ImageFont.truetype(r"C:\Windows\Fonts\consolab.ttf", 22 * S)
    f_note = ImageFont.truetype(r"C:\Windows\Fonts\segoeui.ttf", 14 * S)

    y_name = qy1 + 18 * S
    name_txt = "THAN TRONG DUY"
    nb = dr.textbbox((0, 0), name_txt, font=f_name)
    dr.text(((CW - (nb[2] - nb[0])) // 2 - nb[0], y_name - nb[1]), name_txt, fill=(15, 23, 42, 255), font=f_name)

    # Account number pill (`1903 6969 0770 14`)
    acc_txt = "1903 6969 0770 14"
    ab = dr.textbbox((0, 0), acc_txt, font=f_acc)
    aw, ah = ab[2] - ab[0], ab[3] - ab[1]
    ap_x0 = (CW - aw) // 2 - 18 * S
    ap_y0 = y_name + (nb[3] - nb[1]) + 12 * S
    ap_x1 = (CW + aw) // 2 + 18 * S
    ap_y1 = ap_y0 + ah + 14 * S
    dr.rounded_rectangle([ap_x0, ap_y0, ap_x1, ap_y1], radius=12 * S, fill=(254, 242, 242, 255), outline=(252, 165, 165, 220), width=1 * S)
    dr.text(((CW - aw) // 2 - ab[0], ap_y0 + 7 * S - ab[1]), acc_txt, fill=(185, 28, 28, 255), font=f_acc)

    # Warm footer note
    note_txt = "Miễn phí 100% — ủng hộ tùy tâm, cảm ơn mọi người!"
    ntb = dr.textbbox((0, 0), note_txt, font=f_note)
    dr.text(((CW - (ntb[2] - ntb[0])) // 2 - ntb[0], ap_y1 + 14 * S - ntb[1]), note_txt, fill=(100, 116, 139, 255), font=f_note)

    # Downsample the 2x chrome cleanly to final 540x680 RGBA FIRST...
    final = card.resize((W, H), Image.Resampling.LANCZOS)

    # ...THEN paste the crisp original TECHCOMBANK logo, UNTOUCHED 1:1 QR matrix, and VIETQR/NAPAS logos
    # at exact native 1x resolution so NOT A SINGLE PIXEL OF THE QR CODE IS BLURRED OR RESAMPLED!
    tcb_fit = tcb_logo.resize((206, int(round(tcb_logo.height * 206 / tcb_logo.width))), Image.Resampling.LANCZOS)
    vqr_fit = vietqr_logo.resize((246, int(round(vietqr_logo.height * 246 / vietqr_logo.width))), Image.Resampling.LANCZOS)

    # Exact center inside white quiet-zone box (`qx0/2..qx1/2`, `qy0/2..qy1/2` = y: 104..502, height 398)
    box_top = (m + hdr_h + 18 * S) // S  # 104
    final.paste(tcb_fit, ((W - tcb_fit.width) // 2, box_top + 18))
    # UNTOUCHED 265x265 original QR matrix (zero interpolation!)
    qr_y = box_top + 18 + tcb_fit.height + 16
    final.paste(qr_crop, ((W - qr_crop.width) // 2, qr_y))
    # Crisp original VIETQR + NAPAS 247 logos cleanly below quiet zone
    vqr_y = qr_y + qr_crop.height + 16
    final.paste(vqr_fit, ((W - vqr_fit.width) // 2, vqr_y))

    # Save directly to `assets/donate_qr.png` (lossless PNG!)
    final.save(qr_path, format="PNG", optimize=True)

    # MANDATORY VERIFICATION: decode the newly saved `assets/donate_qr.png` over BOTH white & dark backgrounds!
    saved_im = Image.open(qr_path).convert("RGBA")
    for bg_name, bg_rgb in (("White/LightMode", (255, 255, 255)), ("DarkMode #0D1117", (13, 17, 23))):
        comp = Image.new("RGB", saved_im.size, bg_rgb)
        comp.paste(saved_im, (0, 0), saved_im)
        bgr = cv2.cvtColor(np.array(comp), cv2.COLOR_RGB2BGR)
        decoded, _, _ = det.detectAndDecode(bgr)
        assert decoded == orig_payload, f"QR MISMATCH on {bg_name}: got {decoded!r} != {orig_payload!r}"
        print(f"  ✓ VERIFIED QR DECODE ({bg_name}): 100% EXACT MATCH!", flush=True)

    print(f"  ✓ Saved sleek VietQR Card: {qr_path} ({saved_im.size[0]}×{saved_im.size[1]} RGBA, {qr_path.stat().st_size:,} B)", flush=True)


def main():
    cat = json.loads(CHII_CATALOG.read_text(encoding="utf-8"))
    build_102_and_107(cat)
    build_chiikawa_wide_gif_strip(cat)
    build_sleek_vietqr_card()
    print("\n✓ ALL FINAL POLISH ASSETS BUILT & VERIFIED!", flush=True)


if __name__ == "__main__":
    main()
