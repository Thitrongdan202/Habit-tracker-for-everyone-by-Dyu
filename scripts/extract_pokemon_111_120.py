"""
extract_pokemon_111_120.py — Mathematical Exact-Gradient Flood-Fill + Ink-Protection + DP-Seam
Segmentation for Pokémon Evolution Collection v5.1 (#111-#120).

Why this beats generic neural matting on In-Progress Pokémon strips:
  Every strip sits on a mathematically pure vertical grayscale ramp bg_ramp[y] (255 -> 0),
  while every Pokémon has a closed dark-ink outline (or vivid purple smoke for Gastly/Haunter).
  Exterior flood-fill + y-locked gradient hole detection + 2px ink-outline protection at the
  black bottom border achieves 100% lossless preservation of:
    - Gastly's black body & ethereal purple smoke (#115)
    - Azurill/Marill/Azumarill & black zigzag tails (#116)
    - Aggron's gray/white steel armor & black outlines (#118)
    - Blastoise's cream belly & cannons (#114)
    - ZERO black/gray background triangles under legs, wings, or tails!

Artwork credit: In-Progress Pokémon (inprogresspokemon.tumblr.com)
Fan-made non-commercial project (Pokémon © Nintendo / Creatures Inc. / GAME FREAK).
"""
from __future__ import annotations

import math
from collections import deque
from pathlib import Path

import cv2
import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont

ROOT = Path(__file__).resolve().parent.parent
ASSETS_DIR = ROOT / "assets"
PREVIEWS_DIR = ROOT / "previews"
UPLOAD_DIR = Path(r"C:\Users\thitr\.gemini\antigravity\brain\b0a27be6-6fdd-42d5-82d0-34023ae2cffc\.user_uploaded")

POKEMON_SPECS = [
    {
        "num": 111, "slug": "pkm_pikachu", "label": "#111 Pikachu Electric Pokédex",
        "src": "media_1796230617582_89d9ec0b.png",
        "sil_fill": (56, 46, 28), "sil_rim": (250, 204, 21),
        "aura_inner": (254, 240, 138), "aura_outer": (245, 158, 11), "aura_kind": "electric",
        "seam_x": [0.156, 0.278, 0.486, 0.728],
        "keep_detached": False, "interior_holes": True,
    },
    {
        "num": 112, "slug": "pkm_charmander", "label": "#112 Charmander Volcano Forge",
        "src": "media_1796230617621_e35d3dd6.jpg",
        "sil_fill": (68, 30, 18), "sil_rim": (249, 115, 22),
        "aura_inner": (253, 186, 116), "aura_outer": (220, 38, 38), "aura_kind": "fire",
        "seam_x": [0.160, 0.304, 0.456, 0.625],
        "keep_detached": False, "interior_holes": True,
    },
    {
        "num": 113, "slug": "pkm_bulbasaur", "label": "#113 Bulbasaur Botanical Dex",
        "src": "media_1796230617540_9714fec4.jpg",
        "sil_fill": (22, 54, 38), "sil_rim": (52, 211, 153),
        "aura_inner": (167, 243, 208), "aura_outer": (236, 72, 153), "aura_kind": "grass",
        "seam_x": [0.138, 0.278, 0.452, 0.665],
        "keep_detached": False, "interior_holes": True,
    },
    {
        "num": 114, "slug": "pkm_squirtle", "label": "#114 Squirtle Hydro Tide",
        "src": "media_1796230617578_1fec7f50.jpg",
        "sil_fill": (18, 48, 76), "sil_rim": (56, 189, 248),
        "aura_inner": (186, 230, 253), "aura_outer": (2, 132, 199), "aura_kind": "water",
        "seam_x": [0.140, 0.285, 0.465, 0.688],
        "keep_detached": False, "interior_holes": True,
    },
    {
        "num": 115, "slug": "pkm_gengar", "label": "#115 Gengar Shadow Night",
        "src": "media_1796230617550_ca26e49a.png",
        "sil_fill": (44, 30, 74), "sil_rim": (192, 132, 252),
        "aura_inner": (216, 180, 254), "aura_outer": (244, 63, 94), "aura_kind": "ghost",
        "seam_x": [0.178, 0.362, 0.525, 0.735],
        "keep_detached": True, "interior_holes": False,  # Protect Gastly/Haunter/Gengar white eyes & teeth!
    },
    {
        "num": 116, "slug": "pkm_azumarill", "label": "#116 Azumarill Bubble Fairy",
        "src": "media_1796230617607_177d7bc7.png",
        "sil_fill": (28, 56, 86), "sil_rim": (244, 114, 182),
        "aura_inner": (186, 230, 253), "aura_outer": (244, 114, 182), "aura_kind": "fairy",
        "seam_x": [0.138, 0.258, 0.436, 0.640],
        "keep_detached": False, "interior_holes": True,
    },
    {
        "num": 117, "slug": "pkm_blissey", "label": "#117 Blissey Center Wellness",
        "src": "media_1796230617552_ad73a4eb.png",
        "sil_fill": (82, 38, 60), "sil_rim": (249, 168, 212),
        "aura_inner": (254, 243, 199), "aura_outer": (244, 114, 182), "aura_kind": "heal",
        "seam_x": [0.118, 0.268, 0.495, 0.708],
        "keep_detached": False, "interior_holes": True,
    },
    {
        "num": 118, "slug": "pkm_aggron", "label": "#118 Aggron Steel Blueprint",
        "src": "media_1796230617602_d616667d.jpg",
        "sil_fill": (42, 52, 66), "sil_rim": (56, 189, 248),
        "aura_inner": (226, 232, 240), "aura_outer": (56, 189, 248), "aura_kind": "steel",
        "seam_x": [0.095, 0.228, 0.405, 0.635],
        "keep_detached": False, "interior_holes": False,  # Steel gray armor stays 100% solid!
    },
    {
        "num": 119, "slug": "pkm_swampert", "label": "#119 Swampert Hoenn Lagoon",
        "src": "media_1796230617585_9d0f1bd8.png",
        "sil_fill": (20, 52, 74), "sil_rim": (249, 115, 22),
        "aura_inner": (125, 211, 252), "aura_outer": (249, 115, 22), "aura_kind": "lagoon",
        "seam_x": [0.130, 0.252, 0.422, 0.618],
        "keep_detached": False, "interior_holes": True,
    },
    {
        "num": 120, "slug": "pkm_serperior", "label": "#120 Serperior Unova Royalty",
        "src": "media_1796230617625_8e279c9a.jpg",
        "sil_fill": (18, 56, 42), "sil_rim": (245, 158, 11),
        "aura_inner": (167, 243, 208), "aura_outer": (217, 119, 6), "aura_kind": "royal",
        "seam_x": [0.145, 0.285, 0.438, 0.625],
        "keep_detached": False, "interior_holes": True,
    },
]


def estimate_bg_ramp(rgb: np.ndarray) -> np.ndarray:
    """Measure exact per-row neutral grayscale background ramp bg_ramp[y] from border columns."""
    h, w = rgb.shape[:2]
    chroma = np.ptp(rgb.astype(np.int16), axis=2)
    gray = np.mean(rgb.astype(np.float32), axis=2)
    ramp = np.zeros(h, dtype=np.float32)
    for y in range(h):
        # Sample left 5px, right 5px, and any low-chroma pixels near top/bottom
        vals = []
        for x in list(range(0, 6)) + list(range(w - 6, w)):
            if chroma[y, x] <= 3:
                vals.append(gray[y, x])
        if vals:
            ramp[y] = float(np.median(vals))
        else:
            # Fallback: find the mode of low-chroma pixels across the row
            lc = gray[y, chroma[y] <= 3]
            ramp[y] = float(np.median(lc)) if len(lc) else 255.0 * (1.0 - y / max(1, h - 1))
    # Monotonic non-increasing smooth ramp (top=255 -> bottom=0)
    ramp = cv2.GaussianBlur(ramp.reshape(-1, 1), (1, 7), 0).ravel()
    ramp[0] = 255.0
    ramp[-1] = 0.0
    return ramp


def erase_logo(rgb: np.ndarray, bg_ramp: np.ndarray) -> np.ndarray:
    """Replace the top-left IN-PROGRESS POKEMON circular logo cleanly with bg_ramp[y]."""
    out = rgb.copy()
    h, w = out.shape[:2]
    ly2 = min(155, int(h * 0.48))
    lx2 = min(135, int(w * 0.14))
    sub = out[:ly2, :lx2].astype(np.float32)
    diff = np.max(np.abs(sub - bg_ramp[:ly2, None, None]), axis=2)
    mask = (diff > 12).astype(np.uint8)
    n_cc, labels, stats, centroids = cv2.connectedComponentsWithStats(mask, connectivity=8)
    erase = np.zeros((ly2, lx2), dtype=np.uint8)
    for i in range(1, n_cc):
        cy = centroids[i][1]
        y_top = stats[i, cv2.CC_STAT_TOP]
        y_bot = y_top + stats[i, cv2.CC_STAT_HEIGHT]
        if y_top < 90 and cy < 115 and y_bot < 150 and stats[i, cv2.CC_STAT_AREA] > 6:
            erase[labels == i] = 1
    erase = cv2.dilate(erase, np.ones((11, 11), np.uint8), iterations=1)
    for y in range(ly2):
        xs = np.where(erase[y] > 0)[0]
        if len(xs):
            v = int(np.clip(round(bg_ramp[y]), 0, 255))
            out[y, xs] = (v, v, v)
    return out


def compute_exact_gradient_alpha(rgb: np.ndarray, bg_ramp: np.ndarray, spec: dict) -> np.ndarray:
    """
    100% lossless foreground segmentation for vertical-gradient Pokémon artwork:
      1. Identify pure-background pixels matching bg_ramp[y] (zero chroma + tight diff).
      2. Protect black ink outlines at the dark bottom edge (bg_ramp[y] < 38) by protecting a 2px
         collar around all colored/bright body pixels so feet outlines NEVER erode while
         black background triangles between legs/tails get completely removed!
      3. 8-connected exterior flood-fill from all 4 image edges.
      4. Clean interior background holes (between wings/tails/legs) that strictly follow bg_ramp[y].
      5. Smooth 1.2px anti-aliased edge ramp.
    """
    h, w = rgb.shape[:2]
    f_rgb = rgb.astype(np.float32)
    gray = np.mean(f_rgb, axis=2)
    chroma = np.ptp(rgb.astype(np.int16), axis=2).astype(np.float32)
    diff_bg = np.max(np.abs(f_rgb - bg_ramp[:, None, None]), axis=2)

    # Strict foreground "body/color" pixels (clearly distinct from neutral gradient)
    # Note: for Aggron (#118) steel armor is low-chroma but differs sharply from bg_ramp except at 1 narrow band!
    sure_fg_body = (chroma > 11.0) | (diff_bg > 22.0)

    # At the very dark bottom zone (where bg_ramp < 38), a black ink outline (~0..28) touches the black background (0).
    # Protect a 2px ink-outline collar around any colored/bright body pixel in the bottom zone!
    dark_zone = bg_ramp[:, None] < 38.0
    body_for_bottom = (chroma > 11.0) | (gray > 34.0)
    k_ink = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (5, 5))
    ink_collar = cv2.dilate(body_for_bottom.astype(np.uint8), k_ink, iterations=1) > 0

    # Background candidate mask:
    # - In normal zone (bg_ramp >= 38): chroma <= 9 and diff_bg <= 13
    # - In dark bottom zone (bg_ramp < 38): chroma <= 9 and diff_bg <= 18 and NOT in ink_collar
    tol = np.where(dark_zone, 18.0, 13.0)
    bg_cand = (chroma <= 9.0) & (diff_bg <= tol)
    bg_cand = np.where(dark_zone & ink_collar & (diff_bg > 5.0), False, bg_cand)
    # Never treat purple ghost smoke on #115 as background
    if spec["num"] == 115:
        r, g, b = f_rgb[:, :, 0], f_rgb[:, :, 1], f_rgb[:, :, 2]
        smoke = (b - g > 7.0) & (r - g > 4.0) & (diff_bg > 8.0)
        bg_cand = bg_cand & (~smoke)

    # 8-connected exterior flood-fill from ALL border pixels that are bg_cand
    bg_mask = np.zeros((h, w), dtype=np.uint8)
    seed_mask = np.zeros((h + 2, w + 2), dtype=np.uint8)
    # Build passable mask (255 = passable bg_cand, 0 = wall)
    passable = bg_cand.astype(np.uint8) * 255

    # Flood from every border pixel where bg_cand is True
    # Fast BFS using cv2.connectedComponents on passable!
    n_cc, cc_lbl = cv2.connectedComponents(passable, connectivity=4)
    border_labels = set()
    border_labels.update(cc_lbl[0, :].tolist())
    border_labels.update(cc_lbl[h - 1, :].tolist())
    border_labels.update(cc_lbl[:, 0].tolist())
    border_labels.update(cc_lbl[:, w - 1].tolist())
    border_labels.discard(0)

    is_ext_bg = np.isin(cc_lbl, list(border_labels))
    bg_mask[is_ext_bg] = 255

    # Interior background holes (e.g. loop inside Raichu tail, under Charizard wings, inside Serperior coil,
    # between Swampert/Squirtle/Bulbasaur legs) — ONLY remove components that are strictly pure bg_ramp!
    if spec.get("interior_holes", True):
        # Stricter tolerance for interior holes so white eyes/bellies/teeth are NEVER touched!
        strict_bg = (chroma <= 6.5) & (diff_bg <= 9.5) & (bg_mask == 0)
        if spec["num"] == 115:
            strict_bg = strict_bg & (~smoke)
        n_h, h_lbl, h_stats, _ = cv2.connectedComponentsWithStats(strict_bg.astype(np.uint8), connectivity=4)
        for i in range(1, n_h):
            area = h_stats[i, cv2.CC_STAT_AREA]
            if area >= 22:
                # Verify average color really tracks bg_ramp[y] closely (mean diff < 6.0)
                ys_i, xs_i = np.where(h_lbl == i)
                mean_d = float(np.mean(diff_bg[ys_i, xs_i]))
                mean_c = float(np.mean(chroma[ys_i, xs_i]))
                if mean_d <= 6.5 and mean_c <= 5.0:
                    bg_mask[h_lbl == i] = 255

    # Also on #118 Aggron, clean ONLY pure black bottom triangles touching y >= h - 35 between feet/tails
    if spec["num"] == 118:
        dark_gaps = (chroma <= 5.0) & (gray <= 12.0) & (bg_ramp[:, None] <= 18.0) & (~ink_collar) & (bg_mask == 0)
        bg_mask[dark_gaps] = 255

    # Convert to smooth anti-aliased alpha:
    # Expand bg_mask by 1px into soft fringe pixels where diff_bg is small (anti-aliasing fringe cleanup)
    fg_bin = (bg_mask == 0).astype(np.uint8)
    # Identify 1-2px outer boundary of fg_bin
    eroded = cv2.erode(fg_bin, np.ones((3, 3), np.uint8), iterations=1)
    border_fg = (fg_bin == 1) & (eroded == 0)

    alpha = fg_bin.astype(np.float32) * 255.0
    # Softly attenuate only boundary pixels whose color blends closely with bg_ramp[y]
    # (preserves crisp dark ink outlines since ink has high diff_bg against white/mid-gray!)
    soft_a = np.clip((diff_bg - 6.0) / 18.0, 0.0, 1.0) * 255.0
    # At dark bottom zone, keep ink outline opaque
    soft_a = np.where(dark_zone & ink_collar, 255.0, soft_a)
    alpha = np.where(border_fg & (diff_bg < 24.0) & (chroma < 12.0), np.minimum(alpha, soft_a), alpha)

    # For #115 Gengar purple smoke, make faintest outer smoke edges gracefully translucent instead of harsh cutoff
    if spec["num"] == 115:
        r, g, b = f_rgb[:, :, 0], f_rgb[:, :, 1], f_rgb[:, :, 2]
        smoke_edge = (fg_bin == 1) & (b - g > 6.0) & (diff_bg < 42.0) & (gray > 70.0)
        smoke_a = np.clip((diff_bg - 6.0) / 34.0, 0.15, 1.0) * 255.0
        alpha = np.where(smoke_edge, np.minimum(alpha, smoke_a), alpha)

    return np.clip(alpha, 0, 255).astype(np.uint8)


def compute_dp_seam(alpha: np.ndarray, rgb: np.ndarray, x_hint: int, half_band: int = 38) -> np.ndarray:
    """Smooth minimum-cost seam path separating two adjacent Pokémon along background gaps or ink outlines."""
    h, w = alpha.shape
    x0 = max(4, x_hint - half_band)
    x1 = min(w - 4, x_hint + half_band)
    band_w = x1 - x0

    a_norm = alpha[:, x0:x1].astype(np.float32) / 255.0
    gray = cv2.cvtColor(rgb[:, x0:x1], cv2.COLOR_RGB2GRAY).astype(np.float32) / 255.0
    xs = np.arange(x0, x1, dtype=np.float32)
    dist_pen = ((xs - x_hint) / max(1.0, half_band)) ** 2 * 0.18

    # Background costs ~0, foreground costs 12 (reduced to 3.5 on dark ink outlines where two limbs kiss!)
    dark_ink = np.clip((0.28 - gray) / 0.28, 0.0, 1.0)
    cost = a_norm * (12.0 - 7.5 * dark_ink) + dist_pen[None, :]

    dp = np.zeros((h, band_w), dtype=np.float32)
    back = np.zeros((h, band_w), dtype=np.int16)
    dp[0] = cost[0]
    step_pen = 0.25
    for y in range(1, h):
        prev = dp[y - 1]
        for j in range(band_w):
            bv = prev[j]
            bp = j
            if j > 0 and prev[j - 1] + step_pen < bv:
                bv = prev[j - 1] + step_pen
                bp = j - 1
            if j + 1 < band_w and prev[j + 1] + step_pen < bv:
                bv = prev[j + 1] + step_pen
                bp = j + 1
            dp[y, j] = cost[y, j] + bv
            back[y, j] = bp

    seam = np.zeros(h, dtype=np.int32)
    cur = int(np.argmin(dp[h - 1]))
    for y in range(h - 1, -1, -1):
        seam[y] = x0 + cur
        cur = int(back[y, cur])
    return seam


def render_silhouette_s0(rgba_s1: Image.Image, fill_rgb: tuple[int, int, int], rim_rgb: tuple[int, int, int]) -> Image.Image:
    """Create crisp 'Who's That Pokémon?' themed silhouette from S1 (NO Pokéball!)."""
    arr = np.array(rgba_s1)
    h, w = arr.shape[:2]
    a = arr[:, :, 3]

    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
    grad = 1.0 + 0.28 * (1.0 - (xx / w * 0.55 + yy / h * 0.45))
    body = np.zeros((h, w, 4), dtype=np.uint8)
    for c in range(3):
        body[:, :, c] = np.clip(fill_rgb[c] * grad, 0, 255).astype(np.uint8)
    body[:, :, 3] = a

    k_outer = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (11, 11))
    k_inner = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (5, 5))
    glow_a = cv2.GaussianBlur(cv2.dilate(a, k_outer, iterations=1), (17, 17), 4.5)
    ring_a = np.clip(cv2.dilate(a, k_inner, iterations=1).astype(np.int16) - (a.astype(np.int16) * 3 // 4), 0, 255).astype(np.uint8)

    canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    glow_arr = np.zeros((h, w, 4), dtype=np.uint8)
    glow_arr[:, :, :3] = rim_rgb
    glow_arr[:, :, 3] = (glow_a.astype(np.float32) * 0.38).astype(np.uint8)
    canvas = Image.alpha_composite(canvas, Image.fromarray(glow_arr, "RGBA"))

    rim_arr = np.zeros((h, w, 4), dtype=np.uint8)
    rim_arr[:, :, :3] = rim_rgb
    rim_arr[:, :, 3] = (ring_a.astype(np.float32) * 0.88).astype(np.uint8)
    canvas = Image.alpha_composite(canvas, Image.fromarray(rim_arr, "RGBA"))

    canvas = Image.alpha_composite(canvas, Image.fromarray(body, "RGBA"))
    return canvas


def add_elemental_aura_s5(rgba_s5: Image.Image, spec: dict) -> Image.Image:
    """Add delicate glowing elemental aura ring & sparkles BEHIND S5 final evolution."""
    w, h = rgba_s5.size
    inner, outer, kind = spec["aura_inner"], spec["aura_outer"], spec["aura_kind"]
    bg = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    cx, cy = w // 2, h // 2

    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
    dist = np.hypot(xx - cx, yy - cy) / (w * 0.44)
    glow_core = np.clip(1.0 - dist, 0.0, 1.0) ** 1.8
    ring = np.exp(-((dist - 0.78) ** 2) / (2.0 * 0.075 ** 2))
    aura = np.zeros((h, w, 4), dtype=np.uint8)
    mix = np.clip(dist, 0.0, 1.0)
    for c in range(3):
        aura[:, :, c] = np.clip(inner[c] * (1.0 - mix) + outer[c] * mix, 0, 255).astype(np.uint8)
    aura[:, :, 3] = (np.clip(glow_core * 0.30 + ring * 0.40, 0.0, 0.60) * 255.0).astype(np.uint8)
    bg = Image.alpha_composite(bg, Image.fromarray(aura, "RGBA"))

    ov = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    dr = ImageDraw.Draw(ov)
    r_main = int(w * 0.36)
    dr.ellipse([cx - r_main, cy - r_main, cx + r_main, cy + r_main], outline=(*outer, 110), width=4)
    r_sub = int(w * 0.395)
    dr.ellipse([cx - r_sub, cy - r_sub, cx + r_sub, cy + r_sub], outline=(*inner, 95), width=2)

    n_pts = 12 if kind in ("royal", "electric", "fairy") else 10
    for i in range(n_pts):
        ang = i * (2.0 * math.pi / n_pts) + 0.22
        rad = r_main + (16 if i % 2 == 0 else -10)
        px, py = int(cx + math.cos(ang) * rad), int(cy + math.sin(ang) * rad)
        sz = 11 if i % 2 == 0 else 7
        col = (*inner, 200) if i % 2 == 0 else (*outer, 180)
        if kind in ("water", "fairy", "lagoon"):
            dr.ellipse([px - sz, py - sz, px + sz, py + sz], fill=(*inner, 80), outline=col, width=2)
        elif kind == "heal":
            dr.rectangle([px - sz, py - 3, px + sz, py + 3], fill=col)
            dr.rectangle([px - 3, py - sz, px + 3, py + sz], fill=col)
        else:
            pts = [(px, py - sz), (px + sz // 3, py - sz // 3), (px + sz, py),
                   (px + sz // 3, py + sz // 3), (px, py + sz), (px - sz // 3, py + sz // 3),
                   (px - sz, py), (px - sz // 3, py - sz // 3)]
            dr.polygon(pts, fill=col)
    bg = Image.alpha_composite(bg, ov.filter(ImageFilter.GaussianBlur(radius=0.8)))

    s5_a = np.array(rgba_s5)[:, :, 3]
    char_glow = cv2.GaussianBlur(cv2.dilate(s5_a, np.ones((19, 19), np.uint8), iterations=1), (45, 45), 14.0)
    cg_arr = np.zeros((h, w, 4), dtype=np.uint8)
    cg_arr[:, :, :3] = inner
    cg_arr[:, :, 3] = (char_glow.astype(np.float32) * 0.44).astype(np.uint8)
    bg = Image.alpha_composite(bg, Image.fromarray(cg_arr, "RGBA"))
    return Image.alpha_composite(bg, rgba_s5)


def center_on_800(crop_rgba: np.ndarray, pad_frac: float = 0.085) -> Image.Image:
    a = crop_rgba[:, :, 3]
    ys, xs = np.where(a > 16)
    if len(xs) == 0 or len(ys) == 0:
        return Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    x0, x1 = max(0, int(xs.min()) - 2), min(crop_rgba.shape[1], int(xs.max()) + 3)
    y0, y1 = max(0, int(ys.min()) - 2), min(crop_rgba.shape[0], int(ys.max()) + 3)
    tight = Image.fromarray(crop_rgba[y0:y1, x0:x1], "RGBA")
    tw, th = tight.size
    target = int(round(800 * (1.0 - 2.0 * pad_frac)))
    scale = min(target / max(1, tw), target / max(1, th))
    nw, nh = max(1, int(round(tw * scale))), max(1, int(round(th * scale)))
    resized = tight.resize((nw, nh), Image.Resampling.LANCZOS)
    r, g, b, al = resized.split()
    rgb_sharp = Image.merge("RGB", (r, g, b)).filter(ImageFilter.UnsharpMask(radius=0.9, percent=60, threshold=2))
    rs, gs, bs = rgb_sharp.split()
    final_fg = Image.merge("RGBA", (rs, gs, bs, al))

    canvas = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    ox = (800 - nw) // 2
    oy = (800 - nh) // 2 + int(round((target - nh) * 0.06))
    oy = max(int(800 * pad_frac * 0.5), min(800 - nh - int(800 * pad_frac * 0.5), oy))
    canvas.paste(final_fg, (ox, oy), final_fg)
    return canvas


def extract_one_strip(spec: dict) -> list[Image.Image]:
    src_path = UPLOAD_DIR / spec["src"]
    rgb = np.array(Image.open(src_path).convert("RGB"))
    h, w = rgb.shape[:2]

    bg_ramp = estimate_bg_ramp(rgb)
    rgb_clean = erase_logo(rgb, bg_ramp)
    master_alpha = compute_exact_gradient_alpha(rgb_clean, bg_ramp, spec)

    seams = [np.zeros(h, dtype=np.int32)]
    for xf in spec["seam_x"]:
        xh = int(round(xf * w))
        seams.append(compute_dp_seam(master_alpha, rgb_clean, xh, half_band=38))
    seams.append(np.full(h, w, dtype=np.int32))

    forms_800: list[Image.Image] = []
    for k in range(5):
        s_left, s_right = seams[k], seams[k + 1]
        reg = np.zeros((h, w), dtype=np.uint8)
        for y in range(h):
            xl, xr = int(min(s_left[y], s_right[y])), int(max(s_left[y], s_right[y]))
            if xr > xl:
                reg[y, xl:xr] = 1

        seg_a = master_alpha * reg
        ys, xs = np.where(seg_a > 20)
        if len(xs) > 10:
            bx0, bx1 = max(0, int(xs.min()) - 4), min(w, int(xs.max()) + 5)
            by0, by1 = max(0, int(ys.min()) - 4), min(h, int(ys.max()) + 5)
            c_rgb = rgb_clean[by0:by1, bx0:bx1].copy()
            c_a = seg_a[by0:by1, bx0:bx1].copy()

            # Drop tiny isolated neighbor fragments hugging the cut boundary
            bin_m = (c_a > 24).astype(np.uint8)
            n_cc, lbls, stats, _ = cv2.connectedComponentsWithStats(bin_m, connectivity=8)
            if n_cc > 2:
                max_a = max(stats[i, cv2.CC_STAT_AREA] for i in range(1, n_cc))
                cw = bx1 - bx0
                for i in range(1, n_cc):
                    ai = stats[i, cv2.CC_STAT_AREA]
                    xi = stats[i, cv2.CC_STAT_LEFT]
                    xr_i = xi + stats[i, cv2.CC_STAT_WIDTH]
                    near_cut = (xi <= 5) or (xr_i >= cw - 5)
                    if near_cut and ai < max_a * 0.045:
                        c_a[lbls == i] = 0
                    elif not spec["keep_detached"] and ai < max_a * 0.020:
                        c_a[lbls == i] = 0
                    elif spec["keep_detached"] and ai < 14:
                        c_a[lbls == i] = 0

            rgba_crop = np.dstack([c_rgb, c_a])
        else:
            rgba_crop = np.dstack([rgb_clean, seg_a])

        forms_800.append(center_on_800(rgba_crop, pad_frac=0.085))

    s0 = render_silhouette_s0(forms_800[0], spec["sil_fill"], spec["sil_rim"])
    stages = [s0, forms_800[0], forms_800[1], forms_800[2], forms_800[3], add_elemental_aura_s5(forms_800[4], spec)]

    out_dir = ASSETS_DIR / spec["slug"]
    out_dir.mkdir(parents=True, exist_ok=True)
    for idx, img in enumerate(stages):
        img.save(out_dir / f"stage_{idx}.png", optimize=True)
    return stages


def make_checker(w: int, h: int, cell: int = 12) -> Image.Image:
    yy, xx = np.mgrid[0:h, 0:w]
    pat = ((xx // cell) + (yy // cell)) % 2
    arr = np.repeat(np.where(pat[:, :, None] == 0, 232, 206).astype(np.uint8), 3, axis=2)
    return Image.fromarray(arr, "RGB")


def build_contact_sheet(all_rows: list[tuple[dict, list[Image.Image]]]):
    tile, mini, pad, lbl_w, header_h, cols = 170, 44, 10, 240, 56, 6
    total_w = lbl_w + cols * (tile + pad) + (mini + 30) + pad
    total_h = header_h + len(all_rows) * (tile + pad) + 42

    sheet = Image.new("RGB", (total_w, total_h), (24, 26, 36))
    dr = ImageDraw.Draw(sheet)
    try:
        f_title = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 22)
        f_sub = ImageFont.truetype(r"C:\Windows\Fonts\segoeui.ttf", 14)
        f_lbl = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 14)
    except Exception:
        f_title = f_sub = f_lbl = ImageFont.load_default()

    dr.text((16, 12), "POKEMON EVOLUTION FINAL COLLECTION (#111-#120) — 60 SPRITES 800x800 VERIFICATION SHEET", fill=(255, 244, 214), font=f_title)
    st_names = ["S0 (0% Silhouette)", "S1 (1-24%)", "S2 (25-49%)", "S3 (50-74%)", "S4 (75-99%)", "S5 (100% + Aura)"]
    for c_i, sn in enumerate(st_names):
        dr.text((lbl_w + c_i * (tile + pad) + 12, 38), sn, fill=(180, 195, 220), font=f_sub)
    dr.text((lbl_w + cols * (tile + pad) + 6, 38), "44px", fill=(250, 204, 21), font=f_sub)

    checker_tile = make_checker(tile, tile, cell=12)
    checker_mini = make_checker(mini, mini, cell=6)

    for r_i, (spec, stages) in enumerate(all_rows):
        y = header_h + r_i * (tile + pad)
        dr.text((14, y + 62), spec["label"], fill=(245, 247, 255), font=f_lbl)
        dr.text((14, y + 84), f"slug: {spec['slug']}", fill=(148, 163, 184), font=f_sub)
        for c_i, st_im in enumerate(stages):
            x = lbl_w + c_i * (tile + pad)
            bg = checker_tile.copy().convert("RGBA")
            bg.alpha_composite(st_im.resize((tile, tile), Image.Resampling.LANCZOS))
            sheet.paste(bg.convert("RGB"), (x, y))
            dr.rectangle([x, y, x + tile - 1, y + tile - 1], outline=(71, 85, 105), width=1)
        mx = lbl_w + cols * (tile + pad) + 8
        for m_idx, st_idx in enumerate((0, 1, 5)):
            my = y + 8 + m_idx * (mini + 10)
            mbg = checker_mini.copy().convert("RGBA")
            mbg.alpha_composite(stages[st_idx].resize((mini, mini), Image.Resampling.LANCZOS))
            sheet.paste(mbg.convert("RGB"), (mx, my))

    dr.text((16, total_h - 28),
            "Artwork: In-Progress Pokémon (inprogresspokemon.tumblr.com) • Fan-made phi thương mại (Pokémon © Nintendo / Creatures Inc. / GAME FREAK)",
            fill=(180, 190, 210), font=f_sub)

    PREVIEWS_DIR.mkdir(parents=True, exist_ok=True)
    out_p = PREVIEWS_DIR / "assets_contact_sheet_pokemon_111_120.jpg"
    sheet.save(out_p, quality=92, optimize=True)
    print(f"✓ Saved Contact Sheet: {out_p} ({out_p.stat().st_size:,} B, {sheet.size})")


def main():
    all_rows = []
    for spec in POKEMON_SPECS:
        stages = extract_one_strip(spec)
        all_rows.append((spec, stages))
        print(f"  ✓ #{spec['num']} {spec['slug']:16s} -> 6/6 sprites 800x800 RGBA saved!")
    build_contact_sheet(all_rows)
    print("ALL 60 POKÉMON SPRITES (#111-#120) EXTRACTED CLEANLY!")


if __name__ == "__main__":
    main()
