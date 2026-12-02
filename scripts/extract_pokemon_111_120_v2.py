"""
extract_pokemon_111_120_v2.py — Genuine 4x RealESRGAN_x4plus_anime_6B Super-Resolution +
Per-Form Polygon Seam Separation + Strict Connected-Components Cleanup + 1600px Supersampled
Anime Cel-Shaded Pokémon Eggs (S0) for Pokémon Evolution Final Collection (#111-#120).

Artwork credit: In-Progress Pokémon (inprogresspokemon.tumblr.com)
Fan-made non-commercial project (Pokémon © Nintendo / Creatures Inc. / GAME FREAK).
"""
from __future__ import annotations

import math
import os
import time
from pathlib import Path

import cv2
import numpy as np
import torch
import torch.nn as nn
import torch.nn.functional as F
from PIL import Image, ImageDraw, ImageFilter, ImageFont

ROOT = Path(__file__).resolve().parent.parent
ASSETS_DIR = ROOT / "assets"
PREVIEWS_DIR = ROOT / "previews"
UPLOAD_DIR = Path(r"C:\Users\thitr\.gemini\antigravity\brain\b0a27be6-6fdd-42d5-82d0-34023ae2cffc\.user_uploaded")
TEMP_DIR = Path(os.environ.get("TEMP", r"C:\Windows\Temp"))
ESRGAN_PATH = TEMP_DIR / "RealESRGAN_x4plus_anime_6B.pth"
SR_CACHE_DIR = TEMP_DIR / "pkm_sr4x_cache"


# ══════════════════════════════════════════════════════════════════════════════
# 1) PURE-PYTORCH RRDBNet FOR RealESRGAN_x4plus_anime_6B (4x ANIME UPSCALING)
# ══════════════════════════════════════════════════════════════════════════════
class ResidualDenseBlock(nn.Module):
    def __init__(self, num_feat: int = 64, num_grow_ch: int = 32):
        super().__init__()
        self.conv1 = nn.Conv2d(num_feat, num_grow_ch, 3, 1, 1)
        self.conv2 = nn.Conv2d(num_feat + num_grow_ch, num_grow_ch, 3, 1, 1)
        self.conv3 = nn.Conv2d(num_feat + 2 * num_grow_ch, num_grow_ch, 3, 1, 1)
        self.conv4 = nn.Conv2d(num_feat + 3 * num_grow_ch, num_grow_ch, 3, 1, 1)
        self.conv5 = nn.Conv2d(num_feat + 4 * num_grow_ch, num_feat, 3, 1, 1)
        self.lrelu = nn.LeakyReLU(negative_slope=0.2, inplace=True)

    def forward(self, x):
        x1 = self.lrelu(self.conv1(x))
        x2 = self.lrelu(self.conv2(torch.cat((x, x1), 1)))
        x3 = self.lrelu(self.conv3(torch.cat((x, x1, x2), 1)))
        x4 = self.lrelu(self.conv4(torch.cat((x, x1, x2, x3), 1)))
        x5 = self.conv5(torch.cat((x, x1, x2, x3, x4), 1))
        return x5 * 0.2 + x


class RRDB(nn.Module):
    def __init__(self, num_feat: int = 64, num_grow_ch: int = 32):
        super().__init__()
        self.rdb1 = ResidualDenseBlock(num_feat, num_grow_ch)
        self.rdb2 = ResidualDenseBlock(num_feat, num_grow_ch)
        self.rdb3 = ResidualDenseBlock(num_feat, num_grow_ch)

    def forward(self, x):
        out = self.rdb1(x)
        out = self.rdb2(out)
        out = self.rdb3(out)
        return out * 0.2 + x


class RRDBNet(nn.Module):
    def __init__(self, num_in_ch=3, num_out_ch=3, scale=4, num_feat=64, num_block=6, num_grow_ch=32):
        super().__init__()
        self.scale = scale
        self.conv_first = nn.Conv2d(num_in_ch, num_feat, 3, 1, 1)
        self.body = nn.Sequential(*[RRDB(num_feat, num_grow_ch) for _ in range(num_block)])
        self.conv_body = nn.Conv2d(num_feat, num_feat, 3, 1, 1)
        self.conv_up1 = nn.Conv2d(num_feat, num_feat, 3, 1, 1)
        self.conv_up2 = nn.Conv2d(num_feat, num_feat, 3, 1, 1)
        self.conv_hr = nn.Conv2d(num_feat, num_feat, 3, 1, 1)
        self.conv_last = nn.Conv2d(num_feat, num_out_ch, 3, 1, 1)
        self.lrelu = nn.LeakyReLU(negative_slope=0.2, inplace=True)

    def forward(self, x):
        feat = self.conv_first(x)
        body_feat = self.conv_body(self.body(feat))
        feat = feat + body_feat
        feat = self.lrelu(self.conv_up1(F.interpolate(feat, scale_factor=2, mode="nearest")))
        feat = self.lrelu(self.conv_up2(F.interpolate(feat, scale_factor=2, mode="nearest")))
        return self.conv_last(self.lrelu(self.conv_hr(feat)))


def load_esrgan_anime() -> RRDBNet:
    if not ESRGAN_PATH.exists():
        raise FileNotFoundError(f"Missing {ESRGAN_PATH}")
    model = RRDBNet(num_in_ch=3, num_out_ch=3, scale=4, num_feat=64, num_block=6, num_grow_ch=32)
    ckpt = torch.load(str(ESRGAN_PATH), map_location="cpu", weights_only=True)
    sd = ckpt.get("params_ema", ckpt.get("params", ckpt))
    model.load_state_dict(sd, strict=True)
    model.eval()
    return model


@torch.no_grad()
def upscale_4x_tiled(model: RRDBNet, rgb_u8: np.ndarray, tile: int = 256, pad: int = 16) -> np.ndarray:
    """Run tiled 4x RealESRGAN_x4plus_anime_6B on RGB uint8 array (memory-safe, zero seam artifacts)."""
    h, w, _ = rgb_u8.shape
    out = np.zeros((h * 4, w * 4, 3), dtype=np.uint8)
    for y in range(0, h, tile):
        for x in range(0, w, tile):
            x0, y0 = x, y
            x1, y1 = min(w, x + tile), min(h, y + tile)
            px0, py0 = max(0, x0 - pad), max(0, y0 - pad)
            px1, py1 = min(w, x1 + pad), min(h, y1 + pad)
            patch = rgb_u8[py0:py1, px0:px1].astype(np.float32) / 255.0
            t_in = torch.from_numpy(np.transpose(patch, (2, 0, 1))).unsqueeze(0)
            t_out = model(t_in).squeeze(0).clamp(0.0, 1.0).numpy()
            t_out = (np.transpose(t_out, (1, 2, 0)) * 255.0 + 0.5).astype(np.uint8)
            ox0, oy0 = (x0 - px0) * 4, (y0 - py0) * 4
            ox1, oy1 = ox0 + (x1 - x0) * 4, oy0 + (y1 - y0) * 4
            out[y0 * 4:y1 * 4, x0 * 4:x1 * 4] = t_out[oy0:oy1, ox0:ox1]
    return out


# ══════════════════════════════════════════════════════════════════════════════
# 2) 10 BESPOKE 1600px SUPERSAMPLED ANIME CEL-SHADED POKÉMON EGGS (S0)
# ══════════════════════════════════════════════════════════════════════════════
def _egg_points(cx: float, cy: float, rx: float, ry: float, n: int = 120) -> list[tuple[float, float]]:
    """Classic smooth Pokémon egg contour (slightly narrower top, fuller rounded bottom)."""
    pts = []
    for i in range(n):
        t = i / n * 2.0 * math.pi
        # sin(t) = -1 at top, +1 at bottom
        sy = math.sin(t)
        taper = 1.0 - 0.14 * (-sy) - 0.04 * (sy * sy)
        x = cx + rx * taper * math.cos(t)
        y = cy + ry * sy
        pts.append((x, y))
    return pts


def _draw_star_poly(dr: ImageDraw.ImageDraw, cx: float, cy: float, r: float, fill, outline=None):
    pts = []
    for k in range(8):
        a = k * math.pi / 4.0
        rad = r if k % 2 == 0 else r * 0.35
        pts.append((cx + math.cos(a) * rad, cy + math.sin(a) * rad))
    dr.polygon(pts, fill=fill, outline=outline)


def draw_pokemon_egg_s0(slug: str) -> Image.Image:
    """Render ultra-crisp 1600x1600 anime cel-shaded Pokémon Egg (NO Pokéball!), downsampled to 800x800 RGBA."""
    S = 1600
    canvas = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    cx, cy = 800.0, 825.0
    rx, ry = 435.0, 545.0

    # Theme palette per egg: (base, shade, pattern1, pattern2, glow_rgb, nest_rgb)
    palettes = {
        "pkm_pikachu":    ((254, 240, 138), (234, 179, 8),   (220, 38, 38),   (38, 34, 30),    (250, 204, 21), (254, 249, 195)),
        "pkm_charmander": ((251, 146, 60),  (194, 65, 12),   (254, 240, 138), (220, 38, 38),   (249, 115, 22), (255, 237, 213)),
        "pkm_bulbasaur":  ((134, 239, 172), (34, 150, 95),   (21, 128, 61),   (236, 72, 153),  (74, 222, 128), (220, 252, 231)),
        "pkm_squirtle":   ((125, 211, 252), (14, 116, 178),  (3, 105, 161),   (224, 242, 254), (56, 189, 248), (224, 242, 254)),
        "pkm_gengar":     ((91, 61, 148),   (49, 31, 88),    (192, 132, 252), (244, 63, 94),   (168, 85, 247), (76, 48, 128)),
        "pkm_azumarill":  ((96, 185, 248),  (28, 125, 205),  (255, 255, 255), (244, 114, 182), (125, 211, 252),(240, 249, 255)),
        "pkm_blissey":    ((251, 190, 216), (226, 128, 168), (255, 255, 255), (236, 72, 153),  (249, 168, 212),(255, 241, 246)),
        "pkm_aggron":     ((203, 213, 225), (100, 116, 139), (51, 65, 85),    (56, 189, 248),  (148, 163, 184),(226, 232, 240)),
        "pkm_swampert":   ((56, 172, 224),  (12, 108, 166),  (249, 115, 22),  (186, 230, 253), (56, 189, 248), (224, 242, 254)),
        "pkm_serperior":  ((52, 182, 122),  (12, 116, 78),   (245, 195, 66),  (190, 18, 60),   (16, 185, 129), (254, 243, 199)),
    }
    base, shade, p1, p2, glow_rgb, nest_rgb = palettes[slug]
    ink = (28, 24, 34, 255)

    # 1. Soft atmospheric aura + ground shadow cushion behind egg
    bg = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    bdr = ImageDraw.Draw(bg)
    if slug == "pkm_gengar":
        # Smooth ethereal purple ghost mist clouds around egg for Dark Mode pop!
        for mx, my, mr, col in (
            (470, 960, 150, (168, 85, 247)), (1130, 940, 145, (168, 85, 247)),
            (540, 620, 115, (192, 132, 252)), (1080, 650, 120, (192, 132, 252)),
            (800, 1140, 220, (147, 51, 234)), (800, 520, 150, (168, 85, 247)),
        ):
            bdr.ellipse([mx - mr, my - mr, mx + mr, my + mr], fill=(*col, 95))
        bg = bg.filter(ImageFilter.GaussianBlur(radius=38))
    else:
        bdr.ellipse([cx - 530, cy - 520, cx + 530, cy + 560], fill=(*glow_rgb, 62))
        bg = bg.filter(ImageFilter.GaussianBlur(radius=48))
    canvas = Image.alpha_composite(canvas, bg)

    # Soft anime ground shadow ellipse beneath egg
    sh = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    ImageDraw.Draw(sh).ellipse([cx - 350, cy + 470, cx + 350, cy + 595], fill=(35, 32, 48, 72))
    sh = sh.filter(ImageFilter.GaussianBlur(radius=16))
    canvas = Image.alpha_composite(canvas, sh)

    # 2. Extra behind-egg ornaments (Blissey little angel wings, Bulbasaur sprouting twin leaf on top!)
    back_orn = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    bod = ImageDraw.Draw(back_orn)
    if slug == "pkm_blissey":
        # Left & Right cute cel-shaded angel wings hugging egg sides
        for side in (-1, 1):
            for k, (dy, ang_s, rw) in enumerate(((-40, 0.35, 220), (35, 0.15, 195), (105, -0.05, 155))):
                wx = cx + side * (410 + k * 8)
                wy = cy + dy
                pts = [
                    (cx + side * 340, wy + 25),
                    (wx + side * rw, wy - 65 * ang_s - 35),
                    (wx + side * (rw * 0.88), wy + 35),
                    (cx + side * 355, wy + 72),
                ]
                bod.polygon(pts, fill=(255, 255, 255, 255), outline=ink)
                bod.line(pts + [pts[0]], fill=ink, width=14, joint="curve")
    elif slug == "pkm_bulbasaur":
        # Cute sprouting emerald twin-leaf bud on top of egg
        for side in (-1, 1):
            pts = [
                (cx, cy - ry + 20),
                (cx + side * 120, cy - ry - 155),
                (cx + side * 245, cy - ry - 90),
                (cx + side * 115, cy - ry + 5),
            ]
            bod.polygon(pts, fill=(34, 197, 94, 255))
            bod.line(pts + [pts[0]], fill=ink, width=14, joint="curve")
            bod.line([(cx, cy - ry + 5), (cx + side * 165, cy - ry - 95)], fill=(21, 128, 61, 255), width=9)
    canvas = Image.alpha_composite(canvas, back_orn)

    # 3. Egg base mask & clipped cel-shaded surface
    egg_pts = _egg_points(cx, cy, rx, ry, n=140)
    mask = Image.new("L", (S, S), 0)
    ImageDraw.Draw(mask).polygon(egg_pts, fill=255)

    egg_layer = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    ed = ImageDraw.Draw(egg_layer)
    ed.polygon(egg_pts, fill=(*base, 255))

    # Anime cel-shading crescent shadow on lower-right
    ed.ellipse([cx - rx * 0.85, cy - ry * 0.65, cx + rx * 1.45, cy + ry * 1.35], fill=(*shade, 145))
    ed.ellipse([cx - rx * 1.10, cy - ry * 1.05, cx + rx * 0.72, cy + ry * 0.78], fill=(*base, 255))

    # 4. Theme-specific crisp vector patterns clipped INSIDE egg!
    if slug == "pkm_pikachu":
        # Red-black lightning bolt band & playful cheek dots
        for bx, by, sc in ((650, 610, 1.0), (960, 770, 0.9), (660, 960, 0.78)):
            pts = [(bx + 55 * sc, by - 120 * sc), (bx - 55 * sc, by + 10 * sc), (bx + 10 * sc, by + 10 * sc),
                   (bx - 65 * sc, by + 135 * sc), (bx + 85 * sc, by - 20 * sc), (bx + 15 * sc, by - 20 * sc)]
            ed.polygon(pts, fill=(*p2, 255))
            ed.line(pts + [pts[0]], fill=(*p1, 255), width=10, joint="curve")
        ed.ellipse([485, 840, 585, 940], fill=(*p1, 235))
        ed.ellipse([1025, 840, 1125, 940], fill=(*p1, 235))

    elif slug == "pkm_charmander":
        # Stylized golden-yellow & crimson flames rising from bottom of egg
        flames = [
            (cx - 260, cy + 420), (cx - 190, cy + 40), (cx - 90, cy + 210),
            (cx + 5, cy - 85), (cx + 105, cy + 195), (cx + 215, cy + 25),
            (cx + 290, cy + 420), (cx + 460, cy + 560), (cx - 460, cy + 560),
        ]
        ed.polygon(flames, fill=(*p2, 235))
        in_flames = [
            (cx - 220, cy + 460), (cx - 175, cy + 160), (cx - 85, cy + 290),
            (cx + 5, cy + 55), (cx + 95, cy + 280), (cx + 195, cy + 145),
            (cx + 250, cy + 460), (cx + 420, cy + 560), (cx - 420, cy + 560),
        ]
        ed.polygon(in_flames, fill=(*p1, 245))
        ed.line(flames[:7], fill=ink, width=10, joint="curve")

    elif slug == "pkm_bulbasaur":
        # Classic Bulbasaur dark-emerald angular spots + subtle pink petal badge
        spots = [
            [(560, 620), (685, 570), (710, 690), (595, 745)],
            [(910, 690), (1055, 650), (1080, 785), (945, 835)],
            [(640, 920), (795, 875), (835, 1020), (675, 1075)],
            [(940, 990), (1075, 955), (1095, 1095), (960, 1135)],
        ]
        for sp in spots:
            ed.polygon(sp, fill=(*p1, 245))
            ed.line(sp + [sp[0]], fill=ink, width=9, joint="curve")
        # Pink petal blossom accent on chest
        for k in range(5):
            a = k * 2 * math.pi / 5 - math.pi / 2
            px, py = 820 + math.cos(a) * 52, 740 + math.sin(a) * 52
            ed.ellipse([px - 38, py - 38, px + 38, py + 38], fill=(*p2, 235), outline=ink, width=6)
        ed.ellipse([788, 708, 852, 772], fill=(254, 240, 138, 255), outline=ink, width=6)

    elif slug == "pkm_squirtle":
        # Geometric turtle-shell hexagonal pattern + glossy water bubbles
        hex_centers = [(800, 790), (590, 920), (1010, 920), (800, 1055)]
        for hx, hy in hex_centers:
            hpts = [(hx + math.cos(math.radians(60 * k + 30)) * 115, hy + math.sin(math.radians(60 * k + 30)) * 105) for k in range(6)]
            ed.polygon(hpts, fill=(*p1, 195))
            ed.line(hpts + [hpts[0]], fill=(*p2, 245), width=14, joint="curve")
            ed.line(hpts + [hpts[0]], fill=ink, width=5, joint="curve")
        for bx, by, br in ((620, 620, 48), (990, 640, 38), (850, 560, 28)):
            ed.ellipse([bx - br, by - br, bx + br, by + br], fill=(*p2, 165), outline=(255, 255, 255, 245), width=8)

    elif slug == "pkm_gengar":
        # Mystic lavender swirls + iconic sly crimson crescent accents
        ed.arc([500, 610, 1100, 1180], 190, 350, fill=(*p1, 240), width=22)
        ed.arc([570, 720, 1030, 1180], 10, 170, fill=(*p1, 220), width=18)
        # Twin glowing crimson Gengar eye-slants motif
        ed.polygon([(605, 760), (755, 825), (630, 860)], fill=(*p2, 255), outline=ink)
        ed.polygon([(995, 760), (845, 825), (970, 860)], fill=(*p2, 255), outline=ink)
        _draw_star_poly(ed, 800, 610, 52, (233, 213, 255, 250))

    elif slug == "pkm_azumarill":
        # White wavy lower belly band + classic Azumarill bubble polka dots + pastel pink shimmer
        wave_pts = [(320, 990)]
        for x in range(320, 1300, 40):
            y = 975 + math.sin((x - 320) * 0.018) * 32
            wave_pts.append((x, y))
        wave_pts.extend([(1300, 1450), (320, 1450)])
        ed.polygon(wave_pts, fill=(*p1, 248))
        ed.line(wave_pts[1:-2], fill=ink, width=10)
        for bx, by, br in ((635, 785, 64), (805, 715, 76), (985, 810, 56), (725, 895, 42), (915, 645, 36)):
            ed.ellipse([bx - br, by - br, bx + br, by + br], fill=(255, 255, 255, 248), outline=(*p2, 210), width=8)
        _draw_star_poly(ed, 940, 1090, 44, (*p2, 235))

    elif slug == "pkm_blissey":
        # Pure white lower shell cradle + crisp pink Pokémon Center cross emblem
        ed.chord([320, 720, 1280, 1430], 0, 180, fill=(*p1, 248))
        ed.line([(340, 1075), (1260, 1075)], fill=ink, width=10)
        # Pokémon Center pink cross badge in center
        ed.ellipse([690, 645, 910, 865], fill=(255, 255, 255, 245), outline=(*p2, 245), width=12)
        ed.rounded_rectangle([770, 685, 830, 825], radius=14, fill=(*p2, 255))
        ed.rounded_rectangle([730, 725, 870, 785], radius=14, fill=(*p2, 255))

    elif slug == "pkm_aggron":
        # Brushed titanium armor plates with diagonal bevels, bolts & glowing ice-blue eye slits
        ed.polygon([(320, 790), (800, 690), (1280, 790), (1280, 1050), (800, 1140), (320, 1050)], fill=(*p1, 245))
        ed.line([(320, 790), (800, 690), (1280, 790)], fill=ink, width=14)
        ed.line([(320, 1050), (800, 1140), (1280, 1050)], fill=ink, width=14)
        ed.line([(800, 280), (800, 1380)], fill=(71, 85, 105, 190), width=10)
        # Metallic rivets + ice-blue glowing core diamond
        for rx_p, ry_p in ((560, 850), (1040, 850), (560, 995), (1040, 995), (650, 580), (950, 580)):
            ed.ellipse([rx_p - 26, ry_p - 26, rx_p + 26, ry_p + 26], fill=(241, 245, 249, 255), outline=ink, width=8)
        ed.polygon([(800, 820), (890, 915), (800, 1010), (710, 915)], fill=(*p2, 255), outline=ink)
        ed.line([(800, 820), (890, 915), (800, 1010), (710, 915), (800, 820)], fill=ink, width=10)

    elif slug == "pkm_swampert":
        # Hoenn Lagoon waves + signature bright orange Swampert cheek-fin chevrons!
        for wy in (960, 1070):
            wpts = [(x, wy + math.sin((x - 320) * 0.02) * 28) for x in range(320, 1300, 30)]
            ed.line(wpts, fill=(*p2, 240), width=22, joint="curve")
        # Twin bright orange cheek-fin chevrons on left & right
        for side in (-1, 1):
            for k in range(2):
                yy = 720 + k * 95
                pts = [(cx + side * 125, yy), (cx + side * 345, yy - 45), (cx + side * 315, yy + 35), (cx + side * 135, yy + 55)]
                ed.polygon(pts, fill=(*p1, 255))
                ed.line(pts + [pts[0]], fill=ink, width=10, joint="curve")
        ed.ellipse([745, 575, 855, 685], fill=(*p1, 245), outline=ink, width=10)

    elif slug == "pkm_serperior":
        # Unova Royalty Art-Nouveau golden filigree scrolls & ruby centerpiece!
        ed.arc([430, 560, 880, 1040], 110, 330, fill=(*p1, 255), width=32)
        ed.arc([720, 560, 1170, 1040], 210, 70, fill=(*p1, 255), width=32)
        ed.arc([510, 830, 1090, 1260], 15, 165, fill=(*p1, 255), width=28)
        # Golden royal collar V-curve
        ed.line([(460, 640), (800, 820), (1140, 640)], fill=(*p1, 255), width=30, joint="curve")
        ed.line([(460, 640), (800, 820), (1140, 640)], fill=ink, width=8, joint="curve")
        # Ruby royal jewel at heart
        rpts = [(800, 735), (865, 820), (800, 905), (735, 820)]
        ed.polygon(rpts, fill=(*p2, 255))
        ed.line(rpts + [rpts[0]], fill=(254, 240, 138, 255), width=10, joint="curve")
        ed.line(rpts + [rpts[0]], fill=ink, width=6, joint="curve")

    # 5. Crisp anime glossy specular highlight on upper-left of egg!
    ed.ellipse([520, 445, 650, 610], fill=(255, 255, 255, 165))
    ed.ellipse([505, 635, 555, 695], fill=(255, 255, 255, 145))

    # Apply egg mask cleanly
    egg_clipped = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    egg_clipped.paste(egg_layer, (0, 0), mask)
    canvas = Image.alpha_composite(canvas, egg_clipped)

    # 6. Crisp anime black ink outer contour around the entire egg!
    ol = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    od = ImageDraw.Draw(ol)
    od.line(egg_pts + [egg_pts[0]], fill=ink, width=20, joint="curve")
    canvas = Image.alpha_composite(canvas, ol)

    return canvas.resize((800, 800), Image.Resampling.LANCZOS)


# ══════════════════════════════════════════════════════════════════════════════
# 3) PER-FORM SURGICAL POLYGON MASKS + EXACT-GRADIENT 4x ULTRA-HD SEGMENTATION
#    Each polygon is normalized (x_frac, y_frac) in [0,1]x[0,1] on the full strip!
# ══════════════════════════════════════════════════════════════════════════════
def _rect(x0: float, x1: float, y0: float = 0.0, y1: float = 1.0) -> list[tuple[float, float]]:
    return [(x0, y0), (x1, y0), (x1, y1), (x0, y1)]


POKEMON_SPECS = [
    {
        "num": 111, "slug": "pkm_pikachu", "label": "#111 Pikachu Electric Pokédex",
        "src": "media_1796230617582_89d9ec0b.png",
        "aura_inner": (254, 240, 138), "aura_outer": (245, 158, 11), "aura_kind": "electric",
        "keep_smoke": False, "interior_holes": True,
        "polys": [
            _rect(0.000, 0.162),
            [(0.154, 0.0), (0.332, 0.0), (0.332, 0.56), (0.298, 0.72), (0.286, 1.0), (0.154, 1.0)],
            [(0.295, 0.0), (0.515, 0.0), (0.542, 0.45), (0.542, 0.72), (0.505, 1.0), (0.285, 1.0), (0.300, 0.68), (0.330, 0.55)],
            [(0.505, 0.0), (0.742, 0.0), (0.728, 0.36), (0.710, 0.46), (0.712, 0.56), (0.730, 0.68), (0.742, 1.0), (0.495, 1.0), (0.518, 0.68), (0.515, 0.44)],
            [(0.722, 0.0), (1.000, 0.0), (1.000, 1.0), (0.735, 1.0), (0.724, 0.66), (0.714, 0.46), (0.732, 0.34)],
        ],
    },
    {
        "num": 112, "slug": "pkm_charmander", "label": "#112 Charmander Volcano Forge",
        "src": "media_1796230617621_e35d3dd6.jpg",
        "aura_inner": (253, 186, 116), "aura_outer": (220, 38, 38), "aura_kind": "fire",
        "keep_smoke": False, "interior_holes": True,
        "polys": [
            [(0.000, 0.0), (0.168, 0.0), (0.160, 0.76), (0.145, 0.86), (0.145, 1.0), (0.000, 1.0)],
            [(0.148, 0.0), (0.312, 0.0), (0.314, 0.72), (0.288, 0.80), (0.292, 1.0), (0.135, 1.0), (0.142, 0.84), (0.158, 0.74)],
            [(0.304, 0.0), (0.468, 0.0), (0.466, 0.66), (0.438, 0.76), (0.440, 1.0), (0.294, 1.0), (0.298, 0.78), (0.312, 0.66)],
            # Form 4 excludes Charizard's teal left wing above/right while keeping 100% of Form 4's tail flame!
            [(0.456, 0.0), (0.594, 0.0), (0.596, 0.44), (0.614, 0.53), (0.664, 0.68), (0.675, 1.0), (0.436, 1.0), (0.444, 0.74), (0.462, 0.64)],
            # Form 5 (Charizard) keeps 100% of its huge left wing while excluding Form 4's orange tail flame below!
            [(0.590, 0.0), (1.000, 0.0), (1.000, 1.0), (0.676, 1.0), (0.672, 0.62), (0.646, 0.50), (0.614, 0.47), (0.590, 0.42)],
        ],
    },
    {
        "num": 113, "slug": "pkm_bulbasaur", "label": "#113 Bulbasaur Botanical Dex",
        "src": "media_1796230617540_9714fec4.jpg",
        "aura_inner": (167, 243, 208), "aura_outer": (236, 72, 153), "aura_kind": "grass",
        "keep_smoke": False, "interior_holes": True,
        "polys": [
            _rect(0.000, 0.142),
            _rect(0.136, 0.284),
            [(0.274, 0.0), (0.462, 0.0), (0.462, 0.52), (0.452, 0.72), (0.452, 1.0), (0.274, 1.0)],
            [(0.446, 0.0), (0.675, 0.0), (0.675, 0.46), (0.686, 0.56), (0.668, 0.68), (0.662, 1.0), (0.446, 1.0)],
            [(0.654, 0.0), (1.000, 0.0), (1.000, 1.0), (0.664, 1.0), (0.664, 0.62), (0.650, 0.46)],
        ],
    },
    {
        "num": 114, "slug": "pkm_squirtle", "label": "#114 Squirtle Hydro Tide",
        "src": "media_1796230617578_1fec7f50.jpg",
        "aura_inner": (186, 230, 253), "aura_outer": (2, 132, 199), "aura_kind": "water",
        "keep_smoke": False, "interior_holes": True,
        "polys": [
            _rect(0.000, 0.144),
            [(0.132, 0.0), (0.296, 0.0), (0.300, 0.72), (0.296, 1.0), (0.132, 1.0)],
            [(0.288, 0.0), (0.472, 0.0), (0.464, 0.58), (0.488, 0.68), (0.488, 0.90), (0.468, 1.0), (0.288, 1.0)],
            [(0.454, 0.0), (0.674, 0.0), (0.674, 0.60), (0.712, 0.66), (0.715, 0.85), (0.688, 1.0), (0.466, 1.0), (0.478, 0.72), (0.454, 0.56)],
            [(0.682, 0.0), (1.000, 0.0), (1.000, 1.0), (0.688, 1.0), (0.686, 0.66), (0.682, 0.50)],
        ],
    },
    {
        "num": 115, "slug": "pkm_gengar", "label": "#115 Gengar Shadow Night",
        "src": "media_1796230617550_ca26e49a.png",
        "aura_inner": (216, 180, 254), "aura_outer": (244, 63, 94), "aura_kind": "ghost",
        "keep_smoke": True, "interior_holes": False,
        "polys": [
            _rect(0.000, 0.180),
            [(0.172, 0.0), (0.365, 0.0), (0.365, 1.0), (0.172, 1.0)],
            [(0.356, 0.0), (0.542, 0.0), (0.542, 0.50), (0.520, 0.62), (0.530, 1.0), (0.356, 1.0)],
            [(0.510, 0.0), (0.754, 0.0), (0.754, 0.36), (0.730, 0.48), (0.736, 1.0), (0.510, 1.0)],
            [(0.724, 0.0), (1.000, 0.0), (1.000, 1.0), (0.732, 1.0), (0.726, 0.44), (0.752, 0.32), (0.752, 0.0)],
        ],
    },
    {
        "num": 116, "slug": "pkm_azumarill", "label": "#116 Azumarill Bubble Fairy",
        "src": "media_1796230617607_177d7bc7.png",
        "aura_inner": (186, 230, 253), "aura_outer": (244, 114, 182), "aura_kind": "fairy",
        "keep_smoke": False, "interior_holes": True,
        "polys": [
            _rect(0.000, 0.124),
            _rect(0.128, 0.250),
            [(0.242, 0.0), (0.432, 0.0), (0.432, 1.0), (0.242, 1.0)],
            [(0.436, 0.0), (0.640, 0.0), (0.640, 1.0), (0.436, 1.0)],
            [(0.635, 0.0), (1.000, 0.0), (1.000, 1.0), (0.650, 1.0), (0.650, 0.62), (0.635, 0.52)],
        ],
    },
    {
        "num": 117, "slug": "pkm_blissey", "label": "#117 Blissey Center Wellness",
        "src": "media_1796230617552_ad73a4eb.png",
        "aura_inner": (254, 243, 199), "aura_outer": (244, 114, 182), "aura_kind": "heal",
        "keep_smoke": False, "interior_holes": True,
        "polys": [
            _rect(0.000, 0.120),
            _rect(0.118, 0.270),
            [(0.264, 0.0), (0.506, 0.0), (0.506, 0.50), (0.494, 0.62), (0.498, 1.0), (0.264, 1.0)],
            [(0.490, 0.0), (0.710, 0.0), (0.710, 1.0), (0.494, 1.0), (0.492, 0.56)],
            _rect(0.704, 1.000),
        ],
    },
    {
        "num": 118, "slug": "pkm_aggron", "label": "#118 Aggron Steel Blueprint",
        "src": "media_1796230617602_d616667d.jpg",
        "aura_inner": (226, 232, 240), "aura_outer": (56, 189, 248), "aura_kind": "steel",
        "keep_smoke": False, "interior_holes": False,
        "polys": [
            [(0.000, 0.75), (0.085, 0.75), (0.086, 0.85), (0.092, 0.91), (0.092, 1.0), (0.000, 1.0)],
            _rect(0.092, 0.228),
            # Form 3 (Lairon): STRICTLY stays below Form 4's overhanging white helmet/jaw! ZERO floating jaw/horn!
            [(0.226, 0.56), (0.372, 0.56), (0.398, 0.67), (0.426, 0.80), (0.426, 1.0), (0.226, 1.0)],
            # Form 4 (Lairon->Aggron): includes ALL of its overhanging helmet/jaw, stops cleanly before Aggron's horns/claws!
            [(0.352, 0.30), (0.570, 0.30), (0.588, 0.50), (0.618, 0.65), (0.665, 0.82), (0.665, 1.0), (0.428, 1.0), (0.428, 0.68), (0.352, 0.62)],
            # Form 5 (Aggron): includes ALL of Aggron's sweeping upper horns & legs, excludes Form 4's tail!
            [(0.558, 0.00), (1.000, 0.00), (1.000, 1.00), (0.648, 1.00), (0.648, 0.76), (0.602, 0.62), (0.580, 0.44), (0.558, 0.32)],
        ],
    },
    {
        "num": 119, "slug": "pkm_swampert", "label": "#119 Swampert Hoenn Lagoon",
        "src": "media_1796230617585_9d0f1bd8.png",
        "aura_inner": (125, 211, 252), "aura_outer": (249, 115, 22), "aura_kind": "lagoon",
        "keep_smoke": False, "interior_holes": True,
        "polys": [
            _rect(0.000, 0.136),
            [(0.128, 0.0), (0.264, 0.0), (0.264, 1.0), (0.128, 1.0)],
            [(0.236, 0.0), (0.430, 0.0), (0.430, 0.56), (0.422, 0.74), (0.426, 1.0), (0.236, 1.0)],
            # Form 4 keeps its full right tail fin while staying clear of Swampert's cheek fin!
            [(0.408, 0.0), (0.602, 0.0), (0.600, 0.46), (0.646, 0.52), (0.646, 0.86), (0.618, 1.0), (0.408, 1.0)],
            # Form 5 (Swampert) keeps its full left cheek-fin & arm, excludes Form 4's tail fin!
            [(0.586, 0.0), (1.000, 0.0), (1.000, 1.0), (0.630, 1.0), (0.638, 0.56), (0.586, 0.50)],
        ],
    },
    {
        "num": 120, "slug": "pkm_serperior", "label": "#120 Serperior Unova Royalty",
        "src": "media_1796230617625_8e279c9a.jpg",
        "aura_inner": (167, 243, 208), "aura_outer": (217, 119, 6), "aura_kind": "royal",
        "keep_smoke": False, "interior_holes": True,
        "polys": [
            [(0.000, 0.55), (0.158, 0.55), (0.158, 1.0), (0.000, 1.0)],
            [(0.128, 0.46), (0.298, 0.46), (0.298, 1.0), (0.162, 1.0), (0.162, 0.70), (0.128, 0.64)],
            [(0.280, 0.36), (0.458, 0.36), (0.458, 1.0), (0.292, 1.0), (0.292, 0.68), (0.280, 0.60)],
            [(0.432, 0.24), (0.618, 0.24), (0.618, 0.56), (0.674, 0.64), (0.674, 1.0), (0.432, 1.0)],
            [(0.598, 0.00), (1.000, 0.00), (1.000, 1.00), (0.672, 1.00), (0.672, 0.74), (0.608, 0.60), (0.598, 0.30)],
        ],
    },
]


def estimate_bg_ramp(rgb: np.ndarray) -> np.ndarray:
    h, w = rgb.shape[:2]
    chroma = np.ptp(rgb.astype(np.int16), axis=2)
    gray = np.mean(rgb.astype(np.float32), axis=2)
    ramp = np.zeros(h, dtype=np.float32)
    for y in range(h):
        vals = [gray[y, x] for x in list(range(0, 12)) + list(range(w - 12, w)) if chroma[y, x] <= 4]
        if vals:
            ramp[y] = float(np.median(vals))
        else:
            lc = gray[y, chroma[y] <= 4]
            ramp[y] = float(np.median(lc)) if len(lc) else 255.0 * (1.0 - y / max(1, h - 1))
    ramp = cv2.GaussianBlur(ramp.reshape(-1, 1), (1, 17), 0).ravel()
    ramp[0] = 255.0
    ramp[-1] = 0.0
    return ramp


def erase_logo_4x(rgb: np.ndarray, bg_ramp: np.ndarray) -> np.ndarray:
    """Erase the top-left IN-PROGRESS POKEMON circular logo cleanly on the 4x upscaled strip."""
    out = rgb.copy()
    h, w = out.shape[:2]
    ly2 = int(h * 0.48)
    lx2 = int(w * 0.14)
    sub = out[:ly2, :lx2].astype(np.float32)
    diff = np.max(np.abs(sub - bg_ramp[:ly2, None, None]), axis=2)
    mask = (diff > 12).astype(np.uint8)
    n_cc, labels, stats, centroids = cv2.connectedComponentsWithStats(mask, connectivity=8)
    erase = np.zeros((ly2, lx2), dtype=np.uint8)
    for i in range(1, n_cc):
        cy = centroids[i][1]
        y_top = stats[i, cv2.CC_STAT_TOP]
        y_bot = y_top + stats[i, cv2.CC_STAT_HEIGHT]
        if y_top < int(h * 0.26) and cy < int(h * 0.34) and y_bot < int(h * 0.45) and stats[i, cv2.CC_STAT_AREA] > 60:
            erase[labels == i] = 1
    erase = cv2.dilate(erase, np.ones((25, 25), np.uint8), iterations=1)
    for y in range(ly2):
        xs = np.where(erase[y] > 0)[0]
        if len(xs):
            v = int(np.clip(round(bg_ramp[y]), 0, 255))
            out[y, xs] = (v, v, v)
    return out


def compute_exact_gradient_alpha_4x(rgb: np.ndarray, bg_ramp: np.ndarray, spec: dict) -> np.ndarray:
    """Ultra-crisp foreground segmentation on 4x RealESRGAN strip (~4096px wide)."""
    h, w = rgb.shape[:2]
    f_rgb = rgb.astype(np.float32)
    gray = np.mean(f_rgb, axis=2)
    chroma = np.ptp(rgb.astype(np.int16), axis=2).astype(np.float32)
    diff_bg = np.max(np.abs(f_rgb - bg_ramp[:, None, None]), axis=2)

    dark_zone = bg_ramp[:, None] < 38.0
    body_for_bottom = (chroma > 11.0) | (gray > 34.0)
    # On 4x image, black ink outline is ~6-8px thick -> 11x11 ellipse protects ink cleanly!
    k_ink = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (13, 13))
    ink_collar = cv2.dilate(body_for_bottom.astype(np.uint8), k_ink, iterations=1) > 0

    tol = np.where(dark_zone, 18.0, 12.5)
    bg_cand = (chroma <= 9.0) & (diff_bg <= tol)
    bg_cand = np.where(dark_zone & ink_collar & (diff_bg > 5.0), False, bg_cand)

    if spec["num"] == 115:
        r, g, b = f_rgb[:, :, 0], f_rgb[:, :, 1], f_rgb[:, :, 2]
        smoke = (b - g > 7.0) & (r - g > 4.0) & (diff_bg > 8.0)
        bg_cand = bg_cand & (~smoke)

    passable = bg_cand.astype(np.uint8) * 255
    _, cc_lbl = cv2.connectedComponents(passable, connectivity=4)
    border_labels = set()
    border_labels.update(cc_lbl[0, :].tolist())
    border_labels.update(cc_lbl[h - 1, :].tolist())
    border_labels.update(cc_lbl[:, 0].tolist())
    border_labels.update(cc_lbl[:, w - 1].tolist())
    border_labels.discard(0)

    bg_mask = np.isin(cc_lbl, list(border_labels)).astype(np.uint8) * 255

    if spec.get("interior_holes", True):
        strict_bg = (chroma <= 6.5) & (diff_bg <= 9.5) & (bg_mask == 0)
        if spec["num"] == 115:
            strict_bg = strict_bg & (~smoke)
        n_h, h_lbl, h_stats, _ = cv2.connectedComponentsWithStats(strict_bg.astype(np.uint8), connectivity=4)
        for i in range(1, n_h):
            if h_stats[i, cv2.CC_STAT_AREA] >= 180:  # scaled for 4x
                ys_i, xs_i = np.where(h_lbl == i)
                if float(np.mean(diff_bg[ys_i, xs_i])) <= 6.5 and float(np.mean(chroma[ys_i, xs_i])) <= 5.0:
                    bg_mask[h_lbl == i] = 255

    if spec["num"] == 118:
        dark_gaps = (chroma <= 5.0) & (gray <= 12.0) & (bg_ramp[:, None] <= 20.0) & (~ink_collar) & (bg_mask == 0)
        bg_mask[dark_gaps] = 255

    # Smooth anti-aliased edge at 4x (3px gentle feather + clean cutoff, 0 halo when downsampled!)
    fg_bin = (bg_mask == 0).astype(np.uint8)
    eroded = cv2.erode(fg_bin, np.ones((5, 5), np.uint8), iterations=1)
    border_fg = (fg_bin == 1) & (eroded == 0)
    alpha = fg_bin.astype(np.float32) * 255.0
    soft_a = np.clip((diff_bg - 6.0) / 18.0, 0.0, 1.0) * 255.0
    soft_a = np.where(dark_zone & ink_collar, 255.0, soft_a)
    alpha = np.where(border_fg & (diff_bg < 24.0) & (chroma < 12.0), np.minimum(alpha, soft_a), alpha)

    if spec["num"] == 115:
        r, g, b = f_rgb[:, :, 0], f_rgb[:, :, 1], f_rgb[:, :, 2]
        smoke_edge = (fg_bin == 1) & (b - g > 6.0) & (diff_bg < 42.0) & (gray > 70.0)
        smoke_a = np.clip((diff_bg - 6.0) / 34.0, 0.15, 1.0) * 255.0
        alpha = np.where(smoke_edge, np.minimum(alpha, smoke_a), alpha)

    # Tiny 1.0px Gaussian blur on alpha at 4x -> buttery smooth anti-aliased edges at 800x800!
    alpha = cv2.GaussianBlur(alpha, (3, 3), 0.7)
    return np.clip(alpha, 0, 255).astype(np.uint8)


def add_elemental_aura_s5(rgba_s5: Image.Image, spec: dict) -> Image.Image:
    """Delicate glowing elemental aura ring behind S5 final evolution (zero overlap on ink lines)."""
    w, h = rgba_s5.size
    inner, outer, kind = spec["aura_inner"], spec["aura_outer"], spec["aura_kind"]
    bg = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    cx, cy = w // 2, h // 2

    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
    dist = np.hypot(xx - cx, yy - cy) / (w * 0.45)
    glow_core = np.clip(1.0 - dist, 0.0, 1.0) ** 1.9
    ring = np.exp(-((dist - 0.80) ** 2) / (2.0 * 0.068 ** 2))
    aura = np.zeros((h, w, 4), dtype=np.uint8)
    mix = np.clip(dist, 0.0, 1.0)
    for c in range(3):
        aura[:, :, c] = np.clip(inner[c] * (1.0 - mix) + outer[c] * mix, 0, 255).astype(np.uint8)
    aura[:, :, 3] = (np.clip(glow_core * 0.26 + ring * 0.36, 0.0, 0.55) * 255.0).astype(np.uint8)
    bg = Image.alpha_composite(bg, Image.fromarray(aura, "RGBA"))

    ov = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    dr = ImageDraw.Draw(ov)
    r_main = int(w * 0.37)
    dr.ellipse([cx - r_main, cy - r_main, cx + r_main, cy + r_main], outline=(*outer, 105), width=3)
    n_pts = 10
    for i in range(n_pts):
        ang = i * (2.0 * math.pi / n_pts) + 0.25
        rad = r_main + (14 if i % 2 == 0 else -10)
        px, py = int(cx + math.cos(ang) * rad), int(cy + math.sin(ang) * rad)
        sz = 10 if i % 2 == 0 else 6
        col = (*inner, 195) if i % 2 == 0 else (*outer, 175)
        _draw_star_poly(dr, px, py, sz, col)
    bg = Image.alpha_composite(bg, ov.filter(ImageFilter.GaussianBlur(radius=0.7)))

    s5_a = np.array(rgba_s5)[:, :, 3]
    char_glow = cv2.GaussianBlur(cv2.dilate(s5_a, np.ones((17, 17), np.uint8), iterations=1), (41, 41), 13.0)
    cg_arr = np.zeros((h, w, 4), dtype=np.uint8)
    cg_arr[:, :, :3] = inner
    cg_arr[:, :, 3] = (char_glow.astype(np.float32) * 0.38).astype(np.uint8)
    bg = Image.alpha_composite(bg, Image.fromarray(cg_arr, "RGBA"))
    return Image.alpha_composite(bg, rgba_s5)


def center_on_800(crop_rgba: np.ndarray, pad_frac: float = 0.07) -> Image.Image:
    a = crop_rgba[:, :, 3]
    ys, xs = np.where(a > 18)
    if len(xs) == 0 or len(ys) == 0:
        return Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    x0, x1 = max(0, int(xs.min()) - 4), min(crop_rgba.shape[1], int(xs.max()) + 5)
    y0, y1 = max(0, int(ys.min()) - 4), min(crop_rgba.shape[0], int(ys.max()) + 5)

    # Premultiplied alpha resize prevents ANY dark/gray halo at semi-transparent boundaries!
    sub = crop_rgba[y0:y1, x0:x1].astype(np.float32)
    af = sub[:, :, 3:4] / 255.0
    pm = np.concatenate([sub[:, :, :3] * af, sub[:, :, 3:4]], axis=2)

    th, tw = sub.shape[:2]
    target = int(round(800 * (1.0 - 2.0 * pad_frac)))
    scale = min(target / max(1, tw), target / max(1, th))
    nw, nh = max(1, int(round(tw * scale))), max(1, int(round(th * scale)))
    interp = cv2.INTER_AREA if scale < 1.0 else cv2.INTER_LANCZOS4
    pm_r = cv2.resize(pm, (nw, nh), interpolation=interp)

    a_out = np.clip(pm_r[:, :, 3:4], 0.0, 255.0)
    rgb_out = np.where(a_out > 1.0, np.clip(pm_r[:, :, :3] / np.maximum(a_out / 255.0, 1e-4), 0.0, 255.0), 0.0)
    rgba_r = np.concatenate([rgb_out, a_out], axis=2).astype(np.uint8)

    pil_r = Image.fromarray(rgba_r, "RGBA")
    # Mild crispness boost ONLY on RGB
    r, g, b, al = pil_r.split()
    rgb_sharp = Image.merge("RGB", (r, g, b)).filter(ImageFilter.UnsharpMask(radius=0.8, percent=45, threshold=2))
    rs, gs, bs = rgb_sharp.split()
    final_fg = Image.merge("RGBA", (rs, gs, bs, al))

    canvas = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    ox = (800 - nw) // 2
    oy = (800 - nh) // 2 + int(round((target - nh) * 0.05))
    oy = max(int(800 * pad_frac * 0.5), min(800 - nh - int(800 * pad_frac * 0.5), oy))
    canvas.paste(final_fg, (ox, oy), final_fg)
    return canvas


def laplacian_sharpness(im: Image.Image) -> float:
    arr = np.array(im)
    gray = cv2.cvtColor(arr[:, :, :3], cv2.COLOR_RGB2GRAY)
    mask = arr[:, :, 3] > 128
    lap = cv2.Laplacian(gray, cv2.CV_64F)
    vals = lap[mask]
    return float(np.var(vals)) if len(vals) > 0 else 0.0


def extract_one_strip_v2(model: RRDBNet | None, spec: dict) -> tuple[list[Image.Image], list[float]]:
    SR_CACHE_DIR.mkdir(parents=True, exist_ok=True)
    cache_p = SR_CACHE_DIR / f"{spec['slug']}_4x.png"
    if cache_p.exists():
        rgb_4x = np.array(Image.open(cache_p).convert("RGB"))
    else:
        t0 = time.time()
        src_rgb = np.array(Image.open(UPLOAD_DIR / spec["src"]).convert("RGB"))
        rgb_4x = upscale_4x_tiled(model, src_rgb, tile=256, pad=16)
        Image.fromarray(rgb_4x, "RGB").save(cache_p)
        print(f"    [4x RealESRGAN] {spec['slug']}: {src_rgb.shape[1]}x{src_rgb.shape[0]} -> {rgb_4x.shape[1]}x{rgb_4x.shape[0]} ({time.time()-t0:.1f}s)")

    h, w = rgb_4x.shape[:2]
    bg_ramp = estimate_bg_ramp(rgb_4x)
    rgb_clean = erase_logo_4x(rgb_4x, bg_ramp)
    master_alpha = compute_exact_gradient_alpha_4x(rgb_clean, bg_ramp, spec)

    forms_800: list[Image.Image] = []
    for k in range(5):
        poly_norm = spec["polys"][k]
        pts = np.array([[int(round(px * w)), int(round(py * h))] for px, py in poly_norm], dtype=np.int32)
        poly_mask = np.zeros((h, w), dtype=np.uint8)
        cv2.fillPoly(poly_mask, [pts], 1)

        seg_a = master_alpha * poly_mask
        ys, xs = np.where(seg_a > 24)
        if len(xs) < 20:
            forms_800.append(Image.new("RGBA", (800, 800), (0, 0, 0, 0)))
            continue
        bx0, bx1 = max(0, int(xs.min()) - 8), min(w, int(xs.max()) + 9)
        by0, by1 = max(0, int(ys.min()) - 8), min(h, int(ys.max()) + 9)
        c_rgb = rgb_clean[by0:by1, bx0:bx1].copy()
        c_a = seg_a[by0:by1, bx0:bx1].copy()

        # STRICT CONNECTED-COMPONENTS CLEANUP:
        # Guarantee 0% floating neighbor fragments (jaws, horns, wings, ears, paws)!
        bin_m = (c_a > 28).astype(np.uint8)
        n_cc, lbls, stats, centroids = cv2.connectedComponentsWithStats(bin_m, connectivity=8)
        if n_cc > 2:
            areas = [stats[i, cv2.CC_STAT_AREA] for i in range(1, n_cc)]
            main_idx = 1 + int(np.argmax(areas))
            max_a = areas[main_idx - 1]
            mcx, mcy = centroids[main_idx]
            cw = bx1 - bx0
            for i in range(1, n_cc):
                if i == main_idx:
                    continue
                ai = stats[i, cv2.CC_STAT_AREA]
                xi = stats[i, cv2.CC_STAT_LEFT]
                xr_i = xi + stats[i, cv2.CC_STAT_WIDTH]
                near_cut = (xi <= 16) or (xr_i >= cw - 16)

                if spec["keep_smoke"] and k in (0, 1, 2):
                    # On #115 Gastly/Haunter: keep floating hands (large) & purple mist droplets near body,
                    # drop any cut-edge stray neighbor piece!
                    ys_c, xs_c = np.where(lbls == i)
                    mean_bg = float(np.mean(c_rgb[ys_c, xs_c, 2].astype(float) - c_rgb[ys_c, xs_c, 1].astype(float)))
                    is_purple_mist = (mean_bg > 8.0) and (not near_cut)
                    is_haunter_hand = (ai >= max_a * 0.04) and (not near_cut)
                    if not (is_purple_mist or is_haunter_hand):
                        c_a[lbls == i] = 0
                elif spec["num"] == 116 and k in (2, 4):
                    # Marill/Azumarill blue tail ball (might be separated by 1px if black zigzag is thin)
                    if near_cut or ai < max_a * 0.05:
                        c_a[lbls == i] = 0
                else:
                    # STRICT SINGLE-BODY RULE: delete ALL disconnected floating pieces!
                    c_a[lbls == i] = 0

        forms_800.append(center_on_800(np.dstack([c_rgb, c_a]), pad_frac=0.07))

    s0 = draw_pokemon_egg_s0(spec["slug"])
    stages = [s0, forms_800[0], forms_800[1], forms_800[2], forms_800[3], add_elemental_aura_s5(forms_800[4], spec)]
    sharps = [laplacian_sharpness(im) for im in stages]

    out_dir = ASSETS_DIR / spec["slug"]
    out_dir.mkdir(parents=True, exist_ok=True)
    for idx, img in enumerate(stages):
        img.save(out_dir / f"stage_{idx}.png", optimize=True)
    return stages, sharps


def build_contact_sheet_v2(all_rows: list[tuple[dict, list[Image.Image], list[float]]]):
    """High-res v2 Contact Sheet: 230x230px per sprite on crisp light neutral white/gray bg!"""
    tile, pad, lbl_w, header_h, cols = 230, 12, 260, 68, 6
    total_w = lbl_w + cols * (tile + pad) + pad
    total_h = header_h + len(all_rows) * (tile + pad) + 48

    sheet = Image.new("RGB", (total_w, total_h), (244, 246, 250))
    dr = ImageDraw.Draw(sheet)
    try:
        f_title = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 24)
        f_sub = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 15)
        f_lbl = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 16)
        f_sm = ImageFont.truetype(r"C:\Windows\Fonts\segoeui.ttf", 13)
    except Exception:
        f_title = f_sub = f_lbl = f_sm = ImageFont.load_default()

    dr.rectangle([0, 0, total_w, header_h - 4], fill=(24, 28, 42))
    dr.text((18, 10), "POKEMON v5.1 FIX — 4x RealESRGAN_x4plus_anime_6B + EGG S0 + CLEAN CUTS (230x230px VERIFICATION)", fill=(255, 245, 214), font=f_title)
    st_names = ["S0 (0% Pokémon Egg)", "S1 (1-24%)", "S2 (25-49%)", "S3 (50-74%)", "S4 (75-99%)", "S5 (100% + Aura)"]
    for c_i, sn in enumerate(st_names):
        dr.text((lbl_w + c_i * (tile + pad) + 18, 42), sn, fill=(190, 210, 245), font=f_sub)

    for r_i, (spec, stages, sharps) in enumerate(all_rows):
        y = header_h + r_i * (tile + pad)
        is_dark = (spec["num"] == 115)
        dr.text((14, y + 72), spec["label"], fill=(24, 30, 46), font=f_lbl)
        dr.text((14, y + 98), f"slug: {spec['slug']}", fill=(90, 102, 122), font=f_sm)
        dr.text((14, y + 120), f"avg sharp: {sum(sharps[1:])/5:.0f}", fill=(16, 120, 80), font=f_sm)
        for c_i, st_im in enumerate(stages):
            x = lbl_w + c_i * (tile + pad)
            # Use dark card background for #115 Gengar so Dark Mode clarity is directly verified, crisp white/light-gray for others!
            bg_col = (28, 23, 52, 255) if is_dark else ((252, 252, 254, 255) if c_i % 2 == 0 else (238, 241, 246, 255))
            cell_bg = Image.new("RGBA", (tile, tile), bg_col)
            cell_bg.alpha_composite(st_im.resize((tile, tile), Image.Resampling.LANCZOS))
            sheet.paste(cell_bg.convert("RGB"), (x, y))
            dr.rectangle([x, y, x + tile - 1, y + tile - 1], outline=(203, 213, 225), width=2)

    dr.text((18, total_h - 32),
            "Artwork: In-Progress Pokémon (inprogresspokemon.tumblr.com) • Upscaled 4x via RealESRGAN_x4plus_anime_6B • Fan-made phi thương mại",
            fill=(71, 85, 105), font=f_sm)

    PREVIEWS_DIR.mkdir(parents=True, exist_ok=True)
    out_p = PREVIEWS_DIR / "assets_contact_sheet_pokemon_111_120_v2.jpg"
    sheet.save(out_p, quality=94, optimize=True)
    print(f"✓ Saved High-Res v2 Contact Sheet: {out_p} ({out_p.stat().st_size:,} B, {sheet.size})")


def main():
    need_sr = any(not (SR_CACHE_DIR / f"{s['slug']}_4x.png").exists() for s in POKEMON_SPECS)
    model = load_esrgan_anime() if need_sr else None
    all_rows = []
    for spec in POKEMON_SPECS:
        stages, sharps = extract_one_strip_v2(model, spec)
        all_rows.append((spec, stages, sharps))
        print(f"  ✓ #{spec['num']} {spec['slug']:16s} -> 6/6 800x800 RGBA (sharp S0..S5: {[int(v) for v in sharps]})")
    build_contact_sheet_v2(all_rows)
    print("ALL 60 ULTRA-HD POKÉMON SPRITES v2 (#111-#120) READY FOR VISUAL INSPECTION!")


if __name__ == "__main__":
    main()
