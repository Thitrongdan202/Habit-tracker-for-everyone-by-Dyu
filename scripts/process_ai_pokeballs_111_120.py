"""
process_ai_pokeballs_111_120.py — Post-process 9 AI-drawn HD Specialty Poké Balls + 3D spherical
anime cel-shaded Luxury Ball (#120) + 5 Opening/Summoning Poké Balls (S1 for #116-#120) into
crisp 800x800 RGBA sprites, preserving 100% of the existing 45 PokéAPI Official Artwork Pokémon
sprites untouched, and export the single canonical previews/assets_contact_sheet_pokemon_111_120.jpg.
"""
from __future__ import annotations

import math
from pathlib import Path

import cv2
import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont

ROOT = Path(__file__).resolve().parent.parent
ASSETS_DIR = ROOT / "assets"
PREVIEWS_DIR = ROOT / "previews"

BRAIN_DIR = Path(r"C:\Users\thitr\.gemini\antigravity\brain\b0a27be6-6fdd-42d5-82d0-34023ae2cffc")
AI_BALL_PATHS: dict[str, Path] = {
    "pkm_pikachu":    BRAIN_DIR / "pokemon_fast_ball_1796263303216.jpg",
    "pkm_charmander": BRAIN_DIR / "repeat_ball_anime_collector_v2_1796263321731.jpg",
    "pkm_bulbasaur":  BRAIN_DIR / "friend_ball_tilted_right_1796263326954.jpg",
    "pkm_squirtle":   BRAIN_DIR / "dive_ball_illustration_1796263310801.jpg",
    "pkm_gengar":     BRAIN_DIR / "master_ball_collector_v2_1796263329038.jpg",
    "pkm_azumarill":  BRAIN_DIR / "love_ball_illustration_v2_1796263356153.jpg",
    "pkm_blissey":    BRAIN_DIR / "pokemon_heal_ball_1796263340311.jpg",
    "pkm_aggron":     BRAIN_DIR / "heavy_ball_illustration_1796263343338.jpg",
    "pkm_swampert":   BRAIN_DIR / "lure_ball_illustration_1796263344154.jpg",
}


def cutout_white_bg_clean(jpg_path: Path, dark_rim: bool = False) -> Image.Image:
    """
    Border-seeded flood-fill white background removal with anti-aliased alpha matting & RGB defringing.
    Preserves interior white lower domes and white emblems ('M', heart, button) 100% untouched!
    """
    im = Image.open(jpg_path).convert("RGB")
    rgb = np.array(im, dtype=np.uint8)
    h, w = rgb.shape[:2]

    # 1) Identify near-white pixels (high brightness, low saturation)
    r, g, b = rgb[:, :, 0].astype(np.int16), rgb[:, :, 1].astype(np.int16), rgb[:, :, 2].astype(np.int16)
    max_c = np.maximum(np.maximum(r, g), b)
    min_c = np.minimum(np.minimum(r, g), b)
    chroma = max_c - min_c
    # Background candidate: very bright and near-neutral
    bg_cand = ((min_c >= 232) & (chroma <= 22)).astype(np.uint8)

    # 2) Connected components seeded strictly from image borders (so interior white shell is NEVER touched!)
    num_lbl, labels = cv2.connectedComponents(bg_cand, connectivity=4)
    border_lbls = set(np.unique(labels[0, :])) | set(np.unique(labels[-1, :])) | set(np.unique(labels[:, 0])) | set(np.unique(labels[:, -1]))
    border_lbls.discard(0)
    bg_mask = np.isin(labels, list(border_lbls)).astype(np.uint8)

    # 3) Keep only the main foreground component(s) (drop tiny stray JPEG specks < 0.08% of area)
    fg_raw = (1 - bg_mask).astype(np.uint8)
    n_fg, fg_lbl, stats, _ = cv2.connectedComponentsWithStats(fg_raw, connectivity=8)
    if n_fg > 1:
        areas = stats[1:, cv2.CC_STAT_AREA]
        max_a = int(areas.max())
        keep = np.zeros_like(fg_raw)
        for lbl_i in range(1, n_fg):
            if stats[lbl_i, cv2.CC_STAT_AREA] >= max(80, int(max_a * 0.0015)):
                keep[fg_lbl == lbl_i] = 1
        fg_raw = keep
        bg_mask = 1 - fg_raw

    # 4) Soft anti-aliased edge transition + white-fringe decontamination along 2px outer rim
    dist_fg = cv2.distanceTransform(fg_raw, cv2.DIST_L2, 3)
    alpha = np.where(fg_raw > 0, 255, 0).astype(np.float32)

    # Smooth only the 2px outermost ring where white background blended into black ink outline
    outer_ring = (dist_fg > 0) & (dist_fg <= 2.2)
    lum = (0.299 * r + 0.587 * g + 0.114 * b)
    # Pixels on the 1-2px outer rim that are mostly white JPEG anti-aliasing get proportional alpha
    soft_a = np.clip((250.0 - lum) / 55.0 * 255.0, 0.0, 255.0)
    alpha[outer_ring] = np.where(lum[outer_ring] > 195, soft_a[outer_ring], 255.0)
    alpha = cv2.GaussianBlur(alpha, (3, 3), 0.6)
    alpha[bg_mask == 1] = 0.0
    alpha[dist_fg >= 2.5] = 255.0
    alpha_u8 = np.clip(alpha, 0, 255).astype(np.uint8)

    # Decontaminate white halo on semi-transparent rim pixels by replacing RGB with nearest solid interior pixel
    rgb_clean = rgb.copy()
    semi = (alpha_u8 > 0) & (alpha_u8 < 240)
    if np.any(semi):
        solid = (alpha_u8 >= 240).astype(np.uint8)
        dil = rgb.copy()
        for _ in range(3):
            k_f = solid.astype(np.float32)
            denom = cv2.blur(k_f, (3, 3))
            next_solid = cv2.dilate(solid, np.ones((3, 3), np.uint8), iterations=1)
            ring = (next_solid == 1) & (solid == 0)
            for c in range(3):
                num = cv2.blur(dil[:, :, c].astype(np.float32) * k_f, (3, 3))
                vals = np.where(denom > 1e-5, num / np.maximum(denom, 1e-5), dil[:, :, c])
                dil[:, :, c][ring] = np.clip(vals[ring], 0, 255).astype(np.uint8)
            solid = next_solid
        rgb_clean[semi] = dil[semi]

    rgba = Image.fromarray(np.dstack([rgb_clean, alpha_u8]), mode="RGBA")
    return fit_800(rgba, pad_frac=0.085, dark_rim=dark_rim)


def render_3d_cel_luxury_ball() -> Image.Image:
    """
    Ultra-HD 1600x1600 -> 800x800 3D-raytraced spherical anime cel-shaded Luxury Ball (#120).
    Heroic low-angle 3/4 view (yaw=+20 deg right, pitch=+13 deg upward), mirror piano-black lacquer,
    gleaming metallic royal-gold equatorial & crown rings, crimson ruby jewel dots, crisp anime ink!
    """
    S = 1600
    R = 640.0
    cx, cy = S / 2.0, S / 2.0
    yy, xx = np.mgrid[0:S, 0:S].astype(np.float32)
    nx = (xx - cx) / R
    ny = (cy - yy) / R  # +y is UP
    r2 = nx * nx + ny * ny
    inside = r2 <= 1.0
    nz = np.sqrt(np.maximum(0.0, 1.0 - r2))

    # Rotate surface normal into ball-local coordinates (yaw right 20 deg, pitch upward 13 deg -> heroic low-angle!)
    yaw = math.radians(-20.0)
    pitch = math.radians(13.0)
    # Apply pitch around X, then yaw around Y
    cy_p, sy_p = math.cos(pitch), math.sin(pitch)
    ny1 = ny * cy_p - nz * sy_p
    nz1 = ny * sy_p + nz * cy_p
    nx1 = nx

    cy_y, sy_y = math.cos(yaw), math.sin(yaw)
    lx = nx1 * cy_y + nz1 * sy_y
    ly = ny1
    lz = -nx1 * sy_y + nz1 * cy_y

    # Spherical coordinates in ball-local space
    lat = np.arcsin(np.clip(ly, -1.0, 1.0))            # -pi/2 .. +pi/2 (0 = equator)
    lon = np.arctan2(lx, lz)                           # 0 = front button center
    # Distance from front center button (0, 0, 1)
    btn_ang = np.arccos(np.clip(lz, -1.0, 1.0))

    # Lighting vectors in view space (key light upper-left-front + cool rim light upper-right)
    L_key = np.array([-0.48, 0.62, 0.62], dtype=np.float32)
    L_key /= np.linalg.norm(L_key)
    V = np.array([0.0, 0.0, 1.0], dtype=np.float32)
    H = L_key + V
    H /= np.linalg.norm(H)

    ndotl = nx * L_key[0] + ny * L_key[1] + nz * L_key[2]
    ndoth = nx * H[0] + ny * H[1] + nz * H[2]
    fresnel = np.power(np.clip(1.0 - nz, 0.0, 1.0), 2.4)

    # Base obsidian piano-black lacquer with anime cel-shaded tonal bands!
    col = np.zeros((S, S, 3), dtype=np.float32)
    # Cel-shaded black lacquer (deep obsidian -> cool charcoal mid -> bright glossy highlight)
    black_base = np.where(ndotl > 0.32, 46.0, np.where(ndotl > -0.15, 28.0, 16.0))
    col[:, :, 0] = black_base
    col[:, :, 1] = black_base + 2.0
    col[:, :, 2] = black_base + 8.0

    # Gold metallic shading (rich anime royal gold: shadow amber -> bright gold -> champagne shine)
    gold_r = np.where(ndotl > 0.35, 252.0, np.where(ndotl > -0.10, 226.0, 168.0))
    gold_g = np.where(ndotl > 0.35, 210.0, np.where(ndotl > -0.10, 170.0, 114.0))
    gold_b = np.where(ndotl > 0.35, 68.0,  np.where(ndotl > -0.10, 38.0,  22.0))
    # Metallic specular glint on gold
    gold_spec = (ndoth > 0.90) & (ndotl > 0.2)
    gold_r = np.where(gold_spec, 255.0, gold_r)
    gold_g = np.where(gold_spec, 248.0, gold_g)
    gold_b = np.where(gold_spec, 195.0, gold_b)

    # Crimson ruby shading (vivid scarlet-ruby with bright highlight)
    ruby_r = np.where(ndotl > 0.30, 238.0, np.where(ndotl > -0.10, 196.0, 136.0))
    ruby_g = np.where(ndotl > 0.30, 38.0,  np.where(ndotl > -0.10, 22.0,  14.0))
    ruby_b = np.where(ndotl > 0.30, 62.0,  np.where(ndotl > -0.10, 42.0,  28.0))

    # 1) Official Luxury Ball lore bands around the equator:
    #    - Crimson ruby central stripe (|lat| < 0.088) framed by gleaming gold double rails (0.088..0.165)
    #    - Crisp black ink outlines separating gold/ruby/obsidian!
    eq_gold = (np.abs(lat) >= 0.072) & (np.abs(lat) <= 0.162)
    eq_ruby = np.abs(lat) < 0.072
    eq_ink = ((np.abs(lat) >= 0.156) & (np.abs(lat) <= 0.174)) | ((np.abs(lat) >= 0.064) & (np.abs(lat) <= 0.080))

    for mask_m, (mr, mg, mb) in ((eq_gold, (gold_r, gold_g, gold_b)), (eq_ruby, (ruby_r, ruby_g, ruby_b))):
        col[:, :, 0] = np.where(mask_m, mr, col[:, :, 0])
        col[:, :, 1] = np.where(mask_m, mg, col[:, :, 1])
        col[:, :, 2] = np.where(mask_m, mb, col[:, :, 2])

    # 2) Top crown concentric golden ring & ruby dot (official Luxury Ball top dome emblem!)
    crown_ang = np.arccos(np.clip(ly, -1.0, 1.0))  # 0 at north pole
    crown_gold = (crown_ang >= 0.34) & (crown_ang <= 0.45)
    crown_ruby = crown_ang <= 0.21
    crown_gold_inner = (crown_ang > 0.21) & (crown_ang <= 0.26)
    crown_ink = ((crown_ang >= 0.44) & (crown_ang <= 0.47)) | ((crown_ang >= 0.32) & (crown_ang <= 0.35)) | ((crown_ang >= 0.19) & (crown_ang <= 0.22))
    for mask_m, (mr, mg, mb) in (
        (crown_gold | crown_gold_inner, (gold_r, gold_g, gold_b)),
        (crown_ruby, (ruby_r, ruby_g, ruby_b)),
    ):
        col[:, :, 0] = np.where(mask_m, mr, col[:, :, 0])
        col[:, :, 1] = np.where(mask_m, mg, col[:, :, 1])
        col[:, :, 2] = np.where(mask_m, mb, col[:, :, 2])

    # 3) Side ruby jewel dots inlaid along the equatorial band (official Luxury Ball flank accents!)
    for flank_lon in (-1.05, 1.05):
        d_flank = np.sqrt((lon - flank_lon) ** 2 + (lat - 0.0) ** 2)
        f_ring = (d_flank >= 0.105) & (d_flank <= 0.155)
        f_ruby = d_flank < 0.105
        f_ink = (d_flank >= 0.148) & (d_flank <= 0.168)
        col[:, :, 0] = np.where(f_ring, gold_r, np.where(f_ruby, ruby_r, col[:, :, 0]))
        col[:, :, 1] = np.where(f_ring, gold_g, np.where(f_ruby, ruby_g, col[:, :, 1]))
        col[:, :, 2] = np.where(f_ring, gold_b, np.where(f_ruby, ruby_b, col[:, :, 2]))
        eq_ink = eq_ink | f_ink

    # Apply crisp black ink borders on stripes & crown
    ink_all = eq_ink | crown_ink
    col[ink_all] = np.array([14.0, 14.0, 18.0], dtype=np.float32)

    # 4) Center release button: heavy gold outer bezel + black groove + pearlescent white-gold center button!
    btn_black_outer = (btn_ang >= 0.245) & (btn_ang <= 0.285)
    btn_gold = (btn_ang >= 0.155) & (btn_ang < 0.245)
    btn_inner_ink = (btn_ang >= 0.138) & (btn_ang < 0.155)
    btn_core = btn_ang < 0.138
    col[:, :, 0] = np.where(btn_gold, gold_r, col[:, :, 0])
    col[:, :, 1] = np.where(btn_gold, gold_g, col[:, :, 1])
    col[:, :, 2] = np.where(btn_gold, gold_b, col[:, :, 2])
    col[btn_black_outer | btn_inner_ink] = np.array([15.0, 15.0, 20.0], dtype=np.float32)
    # Pearlescent white center button with soft shadow
    b_shade = np.where(ndotl > 0.25, 252.0, 224.0)
    col[:, :, 0] = np.where(btn_core, b_shade, col[:, :, 0])
    col[:, :, 1] = np.where(btn_core, b_shade - 2.0, col[:, :, 1])
    col[:, :, 2] = np.where(btn_core, b_shade - 6.0, col[:, :, 2])

    # 5) Crisp anime mirror-lacquer specular reflection arcs on the upper-left obsidian dome!
    # Sweeping glossy white window highlight + secondary smaller dot + warm gold Fresnel rim
    spec_main = (ndoth > 0.945) & (ny > 0.05) & (~btn_core)
    spec_soft = (ndoth > 0.86) & (ndoth <= 0.945) & (ny > 0.0)
    col[spec_soft] = col[spec_soft] * 0.72 + np.array([255.0, 250.0, 240.0]) * 0.28
    col[spec_main] = col[spec_main] * 0.18 + np.array([255.0, 255.0, 255.0]) * 0.82

    # Subtle golden-silver Fresnel rim glow along lower-right & upper-left edges so black lacquer pops!
    rim_mask = inside & (fresnel > 0.42) & (nx * 0.5 - ny * 0.6 > -0.1)
    col[rim_mask] = np.clip(col[rim_mask] + fresnel[rim_mask, None] * np.array([95.0, 82.0, 48.0]), 0, 255)

    # 6) Crisp anime thick black ink outer contour around the entire sphere
    r_px = np.sqrt((xx - cx) ** 2 + (yy - cy) ** 2)
    outline = (r_px >= R - 18.0) & (r_px <= R + 3.0)
    col[outline] = np.array([14.0, 14.0, 18.0], dtype=np.float32)

    # Smooth anti-aliased outer edge alpha
    alpha = np.clip((R + 3.5 - r_px) * 1.4, 0.0, 1.0) * 255.0
    rgba = np.dstack([np.clip(col, 0, 255).astype(np.uint8), np.clip(alpha, 0, 255).astype(np.uint8)])
    im1600 = Image.fromarray(rgba, mode="RGBA")
    return fit_800(im1600, pad_frac=0.085, dark_rim=False)


def tight_crop_rgba(im: Image.Image, pad_px: int = 4) -> Image.Image:
    arr = np.array(im.convert("RGBA"))
    ys, xs = np.where(arr[:, :, 3] > 12)
    if len(xs) == 0:
        return im.convert("RGBA")
    y0, y1 = max(0, int(ys.min()) - pad_px), min(arr.shape[0], int(ys.max()) + 1 + pad_px)
    x0, x1 = max(0, int(xs.min()) - pad_px), min(arr.shape[1], int(xs.max()) + 1 + pad_px)
    return im.crop((x0, y0, x1, y1))


def fit_800(im: Image.Image, pad_frac: float = 0.085, dark_rim: bool = False) -> Image.Image:
    cropped = tight_crop_rgba(im, pad_px=4)
    target = int(800 * (1.0 - 2.0 * pad_frac))
    scale = min(target / max(1, cropped.width), target / max(1, cropped.height))
    nw, nh = max(1, int(round(cropped.width * scale))), max(1, int(round(cropped.height * scale)))
    resized = cropped.resize((nw, nh), Image.Resampling.LANCZOS)

    canvas = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    ox, oy = (800 - nw) // 2, (800 - nh) // 2

    if dark_rim:
        a = resized.split()[3]
        g_alpha = Image.new("L", (800, 800), 0)
        g_alpha.paste(a, (ox, oy))
        g_alpha = g_alpha.filter(ImageFilter.MaxFilter(11)).filter(ImageFilter.GaussianBlur(radius=14))
        g_arr = np.array(g_alpha, dtype=np.float32) * 0.55
        g_rgba = np.zeros((800, 800, 4), dtype=np.uint8)
        g_rgba[:, :, 0] = 216
        g_rgba[:, :, 1] = 180
        g_rgba[:, :, 2] = 254
        g_rgba[:, :, 3] = np.clip(g_arr, 0, 255).astype(np.uint8)
        canvas = Image.alpha_composite(canvas, Image.fromarray(g_rgba, mode="RGBA"))

    canvas.alpha_composite(resized, (ox, oy))
    return canvas


def _draw_sparkle(dr: ImageDraw.ImageDraw, cx: float, cy: float, r: float, fill: tuple):
    pts = []
    for k in range(8):
        a = k * math.pi / 4.0
        rad = r if k % 2 == 0 else r * 0.28
        pts.append((cx + math.cos(a) * rad, cy + math.sin(a) * rad))
    dr.polygon(pts, fill=fill)


def make_summoning_open_ball(ball_s0: Image.Image, inner_rgb: tuple, outer_rgb: tuple, kind: str, seam_tilt_deg: float = 0.0) -> Image.Image:
    """
    Create Stage S1 (Popped-open Summoning Poké Ball) for #116-#120 directly from the exact AI/3D-cel S0 ball!
    Splits cleanly along the ball's tilted equatorial seam, lifts & rotates the top lid open, and radiates
    a blazing white-gold summoning energy core + dynamic elemental rays & particles from the center!
    """
    cropped = tight_crop_rgba(ball_s0, pad_px=4)
    bsize = 540
    scale = min(bsize / cropped.width, bsize / cropped.height)
    bw, bh = int(round(cropped.width * scale)), int(round(cropped.height * scale))
    b = cropped.resize((bw, bh), Image.Resampling.LANCZOS)

    # Rotate temporarily so equator is horizontal, split cleanly, then rotate halves back!
    b_pad = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    bx0, by0 = (800 - bw) // 2, (800 - bh) // 2
    b_pad.alpha_composite(b, (bx0, by0))
    b_lvl = b_pad.rotate(-seam_tilt_deg, resample=Image.Resampling.BICUBIC, center=(400, 400))

    top_lvl = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    bot_lvl = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    top_lvl.paste(b_lvl.crop((0, 0, 800, 400)), (0, 0))
    bot_lvl.paste(b_lvl.crop((0, 400, 800, 800)), (0, 400))

    # Open gap + lift & tilt upper lid around rear-right hinge
    bot_shifted = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    bot_shifted.alpha_composite(bot_lvl, (0, 22))
    bot_final = bot_shifted.rotate(seam_tilt_deg, resample=Image.Resampling.BICUBIC, center=(400, 412))

    top_shifted = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    top_shifted.alpha_composite(top_lvl, (0, -24))
    top_open = top_shifted.rotate(10.5, resample=Image.Resampling.BICUBIC, center=(620, 395))
    top_final = top_open.rotate(seam_tilt_deg, resample=Image.Resampling.BICUBIC, center=(400, 412))

    canvas = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    cx, cy = 400, 412

    # 1) Vibrant outer summoning aura
    aura = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    ad = ImageDraw.Draw(aura)
    ad.ellipse([cx - 350, cy - 350, cx + 350, cy + 350], fill=(*outer_rgb, 72))
    ad.ellipse([cx - 250, cy - 250, cx + 250, cy + 250], fill=(*inner_rgb, 118))
    ad.ellipse([cx - 165, cy - 165, cx + 165, cy + 165], fill=(255, 254, 232, 185))
    aura = aura.filter(ImageFilter.GaussianBlur(radius=34))
    canvas = Image.alpha_composite(canvas, aura)

    # 2) Sharp anime summoning light beams bursting outward!
    rays = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    rd = ImageDraw.Draw(rays)
    for idx, deg in enumerate((-162, -138, -114, -88, -62, -34, -12, 14, 170)):
        ang = math.radians(deg + seam_tilt_deg)
        length = 355 if idx % 2 == 0 else 290
        spread = 0.085 if idx % 2 == 0 else 0.055
        col = (255, 253, 224, 190) if idx % 2 == 0 else (*outer_rgb, 145)
        pts = [
            (cx, cy - 8),
            (cx + math.cos(ang - spread) * length, cy - 8 + math.sin(ang - spread) * length),
            (cx + math.cos(ang + spread) * length, cy - 8 + math.sin(ang + spread) * length),
        ]
        rd.polygon(pts, fill=col)
    rays = rays.filter(ImageFilter.GaussianBlur(radius=7))
    canvas = Image.alpha_composite(canvas, rays)

    # 3) Bottom half -> blazing core inside seam -> lifted top lid
    canvas = Image.alpha_composite(canvas, bot_final)

    seam = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    sd = ImageDraw.Draw(seam)
    sd.ellipse([cx - 250, cy - 42, cx + 250, cy + 54], fill=(*inner_rgb, 225))
    sd.ellipse([cx - 215, cy - 26, cx + 215, cy + 38], fill=(255, 255, 238, 250))
    seam = seam.rotate(seam_tilt_deg, resample=Image.Resampling.BICUBIC, center=(cx, cy))
    seam = seam.filter(ImageFilter.GaussianBlur(radius=12))
    canvas = Image.alpha_composite(canvas, seam)

    canvas = Image.alpha_composite(canvas, top_final)

    # 4) Foreground seam glint & themed sparkles!
    fg = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    fd = ImageDraw.Draw(fg)
    fd.line([(cx - 235, cy + 12), (cx + 215, cy - 18)], fill=(255, 255, 255, 235), width=14)
    fg = fg.rotate(seam_tilt_deg, resample=Image.Resampling.BICUBIC, center=(cx, cy)).filter(ImageFilter.GaussianBlur(radius=5))
    canvas = Image.alpha_composite(canvas, fg)

    sp = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    spd = ImageDraw.Draw(sp)
    for sx, sy, sr, scol in (
        (195, 275, 26, (255, 254, 230, 248)),
        (595, 235, 22, (*outer_rgb, 242)),
        (315, 138, 20, (*inner_rgb, 245)),
        (495, 158, 28, (255, 254, 230, 248)),
        (158, 415, 18, (*outer_rgb, 235)),
        (640, 385, 20, (*inner_rgb, 238)),
        (400, 405, 32, (255, 255, 255, 250)),
    ):
        _draw_sparkle(spd, sx, sy, sr, scol)
    if kind in ("fairy", "lagoon"):
        for bx, by, br in ((225, 205, 22), (565, 190, 18), (625, 315, 15), (180, 345, 16)):
            spd.ellipse([bx - br, by - br, bx + br, by + br], fill=(*inner_rgb, 150), outline=(255, 255, 255, 240), width=4)
    canvas = Image.alpha_composite(canvas, sp)
    return canvas


SPECS = [
    (111, "pkm_pikachu",    "#111 Pikachu Electric Pokédex",   "Fast Ball",   "AI Collector", (254, 240, 138), (245, 158, 11), "electric", False, False, 0.0,
     ["Fast Ball", "Pichu", "Pikachu", "Raichu", "Raichu Alola", "Pikachu G-Max"]),
    (112, "pkm_charmander", "#112 Charmander Volcano Forge",   "Repeat Ball", "AI Collector", (253, 186, 116), (220, 38, 38),  "fire",     False, False, 0.0,
     ["Repeat Ball", "Charmander", "Charmeleon", "Charizard", "Mega Charizard X", "Charizard G-Max"]),
    (113, "pkm_bulbasaur",  "#113 Bulbasaur Botanical Dex",    "Friend Ball", "AI Collector", (167, 243, 208), (22, 163, 74),  "grass",    False, False, 0.0,
     ["Friend Ball", "Bulbasaur", "Ivysaur", "Venusaur", "Mega Venusaur", "Venusaur G-Max"]),
    (114, "pkm_squirtle",   "#114 Squirtle Hydro Tide",        "Dive Ball",   "AI Collector", (186, 230, 253), (2, 132, 199),  "water",    False, False, 0.0,
     ["Dive Ball", "Squirtle", "Wartortle", "Blastoise", "Mega Blastoise", "Blastoise G-Max"]),
    (115, "pkm_gengar",     "#115 Gengar Shadow Night (Dark)", "Master Ball", "AI Collector", (216, 180, 254), (168, 85, 247), "ghost",    True,  False, 0.0,
     ["Master Ball", "Gastly", "Haunter", "Gengar", "Mega Gengar", "Gengar G-Max"]),
    (116, "pkm_azumarill",  "#116 Azumarill Bubble Fairy",     "Love Ball",   "AI Collector", (251, 207, 232), (244, 114, 182),"fairy",    False, True,   6.0,
     ["Love Ball", "Love Ball Open", "Azurill", "Marill", "Azumarill", "Azumarill Shiny"]),
    (117, "pkm_blissey",    "#117 Blissey Center Wellness",    "Heal Ball",   "AI Collector", (254, 243, 199), (244, 114, 182),"heal",     False, True,  -14.0,
     ["Heal Ball", "Heal Ball Open", "Happiny", "Chansey", "Blissey", "Blissey Halo"]),
    (118, "pkm_aggron",     "#118 Aggron Steel Blueprint",     "Heavy Ball",  "AI Collector", (226, 232, 240), (56, 189, 248), "steel",    False, True,  -14.0,
     ["Heavy Ball", "Heavy Ball Open", "Aron", "Lairon", "Aggron", "Mega Aggron"]),
    (119, "pkm_swampert",   "#119 Swampert Hoenn Lagoon",      "Lure Ball",   "AI Collector", (125, 211, 252), (249, 115, 22), "lagoon",   False, True,  -14.0,
     ["Lure Ball", "Lure Ball Open", "Mudkip", "Marshtomp", "Swampert", "Mega Swampert"]),
    (120, "pkm_serperior",  "#120 Serperior Unova Royalty",    "Luxury Ball", "3D Cel-Shaded",(167, 243, 208), (217, 119, 6),  "royal",    False, True,  -4.0,
     ["Luxury Ball", "Luxury Ball Open", "Snivy", "Servine", "Serperior", "Serperior Shiny"]),
]


def _sharpness(im: Image.Image) -> float:
    g = np.array(im.convert("L"), dtype=np.float32)
    return float(cv2.Laplacian(g, cv2.CV_32F).var())


def main():
    rows_meta = []
    for num, slug, label, ball_name, ball_src, inner_c, outer_c, kind, is_dark, has_open_s1, tilt_deg, caps in SPECS:
        out_dir = ASSETS_DIR / slug
        if slug in AI_BALL_PATHS:
            s0_im = cutout_white_bg_clean(AI_BALL_PATHS[slug], dark_rim=is_dark)
        else:
            s0_im = render_3d_cel_luxury_ball()
        s0_im.save(out_dir / "stage_0.png", optimize=True)

        if has_open_s1:
            s1_im = make_summoning_open_ball(s0_im, inner_c, outer_c, kind, seam_tilt_deg=tilt_deg)
            s1_im.save(out_dir / "stage_1.png", optimize=True)

        sharps = [_sharpness(Image.open(out_dir / f"stage_{k}.png")) for k in range(6)]
        rows_meta.append((num, slug, label, ball_name, ball_src, is_dark, caps, sharps))
        print(f"  ✓ #{num} {slug:14s} | S0={ball_name:11s} ({ball_src}) | S1_open={str(has_open_s1):5s} | sharp={[int(s) for s in sharps]}", flush=True)

    # Render single canonical contact sheet: previews/assets_contact_sheet_pokemon_111_120.jpg
    tile, label_w, pad, hdr_h, ftr_h = 230, 290, 12, 74, 44
    W = label_w + 6 * tile + 7 * pad
    H = hdr_h + 10 * (tile + pad) + ftr_h
    sheet = Image.new("RGB", (W, H), (244, 246, 250))
    dr = ImageDraw.Draw(sheet)
    try:
        f_h1 = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 22)
        f_col = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 13)
        f_row = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 14)
        f_sub = ImageFont.truetype(r"C:\Windows\Fonts\segoeui.ttf", 11)
    except Exception:
        f_h1 = f_col = f_row = f_sub = ImageFont.load_default()

    dr.rectangle([0, 0, W, hdr_h], fill=(20, 24, 42))
    dr.text((18, 12), "POKÉMON v5.0 COMPLETE — AI MULTI-ANGLE POKÉ BALLS + POKÉAPI OFFICIAL ARTWORK (800×800)", fill=(255, 247, 214), font=f_h1)
    col_hdrs = ["S0 (0% Poké Ball)", "S1 (1-24%)", "S2 (25-49%)", "S3 (50-74%)", "S4 (75-99%)", "S5 (100% MAX + Aura)"]
    for c, ch in enumerate(col_hdrs):
        dr.text((label_w + pad + c * (tile + pad) + 12, 48), ch, fill=(186, 230, 253), font=f_col)

    for r, (num, slug, label, ball_name, ball_src, is_dark, caps, sharps) in enumerate(rows_meta):
        y = hdr_h + pad + r * (tile + pad)
        dr.rounded_rectangle([10, y, label_w - 6, y + tile], radius=10, fill=(255, 255, 255), outline=(203, 213, 225), width=2)
        dr.text((22, y + 18), label, fill=(15, 23, 42), font=f_row)
        dr.text((22, y + 44), f"S0: {ball_name} ({ball_src})", fill=(3, 105, 161), font=f_sub)
        dr.text((22, y + 66), "Pokémon: PokéAPI Official HD (475px→4×)", fill=(21, 128, 61), font=f_sub)
        dr.text((22, y + 88), f"Avg sharpness: {sum(sharps)/6:.0f}", fill=(100, 116, 139), font=f_sub)
        p1 = " → ".join(caps[1:4])
        p2 = "→ " + " → ".join(caps[4:])
        dr.text((22, y + 122), "Evolution:", fill=(51, 65, 85), font=f_sub)
        dr.text((22, y + 142), p1, fill=(71, 85, 105), font=f_sub)
        dr.text((22, y + 160), p2, fill=(71, 85, 105), font=f_sub)

        for c in range(6):
            x = label_w + pad + c * (tile + pad)
            bg_c = (21, 18, 38) if is_dark else (255, 255, 255)
            ol_c = (139, 92, 246) if is_dark else (203, 213, 225)
            dr.rounded_rectangle([x, y, x + tile, y + tile], radius=10, fill=bg_c, outline=ol_c, width=2)
            sp = Image.open(ASSETS_DIR / slug / f"stage_{c}.png").convert("RGBA").resize((tile - 16, tile - 16), Image.Resampling.LANCZOS)
            tile_im = Image.new("RGBA", (tile, tile), (*bg_c, 255))
            tile_im.alpha_composite(sp, (8, 8))
            sheet.paste(tile_im.convert("RGB"), (x + 2, y + 2))
            cap_col = (216, 180, 254) if is_dark else (100, 116, 139)
            dr.text((x + 8, y + tile - 18), caps[c], fill=cap_col, font=f_sub)

    dr.text(
        (18, H - 28),
        "Artwork: Official Pokémon Artwork via PokéAPI (pokeapi.co) & Custom HD Specialty Poké Balls • Fan-made phi thương mại (Pokémon © Nintendo / Creatures Inc. / GAME FREAK)",
        fill=(71, 85, 105), font=f_sub,
    )
    out_jpg = PREVIEWS_DIR / "assets_contact_sheet_pokemon_111_120.jpg"
    sheet.save(out_jpg, quality=93, optimize=True)
    print(f"\n✓ Saved canonical v5.0 Contact Sheet: {out_jpg} ({out_jpg.stat().st_size:,} B)", flush=True)


if __name__ == "__main__":
    main()
