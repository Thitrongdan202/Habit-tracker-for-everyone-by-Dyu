"""
generate_pokemon_borders_and_gifs.py — Bespoke Pokémon Decorative Border PNGs (#111-#120)
& Animated Evolution Preview GIFs (10 individual <= 250 KB + 1 master showcase GIF).

All borders are drawn 2x supersampled with Pillow RGBA and LANCZOS downsampled for ultra-crisp edges,
designed to anchor on empty banner & Hero frame corners with ZERO overlap on text or checkboxes!
"""
from __future__ import annotations

import math
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont

ROOT = Path(__file__).resolve().parent.parent
ASSETS_DIR = ROOT / "assets"
BORDER_DIR = ASSETS_DIR / "_pokemon_borders"
GIF_DIR = ASSETS_DIR / "previews" / "pokemon"

PKM_THEMES = [
    ("111_pikachu",    "pkm_pikachu",    "#111 Pikachu Electric Pokédex",    (255, 251, 235), (220, 38, 38),   (250, 204, 21),  (41, 37, 36),    "electric"),
    ("112_charmander", "pkm_charmander", "#112 Charmander Volcano Forge",    (255, 247, 237), (234, 88, 12),   (185, 28, 28),   (59, 26, 13),    "fire"),
    ("113_bulbasaur",  "pkm_bulbasaur",  "#113 Bulbasaur Botanical Dex",     (243, 250, 245), (21, 128, 61),   (236, 72, 153),  (20, 51, 33),    "grass"),
    ("114_squirtle",   "pkm_squirtle",   "#114 Squirtle Hydro Tide",         (240, 249, 255), (3, 105, 161),   (14, 165, 233),  (12, 45, 72),    "water"),
    ("115_gengar",     "pkm_gengar",     "#115 Gengar Shadow Night (Dark)",  (21, 18, 38),    (168, 85, 247),  (244, 63, 94),   (248, 247, 255), "ghost"),
    ("116_azumarill",  "pkm_azumarill",  "#116 Azumarill Bubble Fairy",      (240, 249, 255), (2, 132, 199),   (244, 114, 182), (22, 54, 80),    "fairy"),
    ("117_blissey",    "pkm_blissey",    "#117 Blissey Center Wellness",     (255, 249, 251), (236, 72, 153),  (251, 113, 133), (74, 29, 51),    "heal"),
    ("118_aggron",     "pkm_aggron",     "#118 Aggron Steel Blueprint",      (241, 245, 249), (71, 85, 105),   (56, 189, 248),  (30, 41, 59),    "steel"),
    ("119_swampert",   "pkm_swampert",   "#119 Swampert Hoenn Lagoon",       (240, 249, 255), (2, 132, 199),   (249, 115, 22),  (30, 41, 59),    "lagoon"),
    ("120_serperior",  "pkm_serperior",  "#120 Serperior Unova Royalty",     (255, 251, 235), (4, 120, 87),    (217, 119, 6),   (19, 46, 36),    "royal"),
]


def _draw_bolt(dr: ImageDraw.ImageDraw, x: int, y: int, s: float, fill, outline=None):
    pts = [
        (x + 0.35 * s, y), (x - 0.15 * s, y + 0.48 * s), (x + 0.12 * s, y + 0.48 * s),
        (x - 0.25 * s, y + 1.0 * s), (x + 0.42 * s, y + 0.40 * s), (x + 0.12 * s, y + 0.40 * s),
    ]
    dr.polygon(pts, fill=fill, outline=outline)


def _draw_leaf(dr: ImageDraw.ImageDraw, cx: int, cy: int, rx: float, ry: float, ang_deg: float, fill, vein):
    pts = []
    ang = math.radians(ang_deg)
    ca, sa = math.cos(ang), math.sin(ang)
    for i in range(18):
        t = i / 18.0 * 2.0 * math.pi
        lx = rx * math.cos(t)
        ly = ry * math.sin(t) * (0.65 + 0.35 * abs(math.sin(t)))
        pts.append((cx + lx * ca - ly * sa, cy + lx * sa + ly * ca))
    dr.polygon(pts, fill=fill)
    dr.line([(cx - rx * 0.7 * ca, cy - rx * 0.7 * sa), (cx + rx * 0.7 * ca, cy + rx * 0.7 * sa)], fill=vein, width=2)


def _draw_flower(dr: ImageDraw.ImageDraw, cx: int, cy: int, r: int, petal_col, center_col):
    for k in range(5):
        a = k * 2.0 * math.pi / 5.0 - math.pi / 2
        px = cx + math.cos(a) * r * 0.62
        py = cy + math.sin(a) * r * 0.62
        pr = r * 0.48
        dr.ellipse([px - pr, py - pr, px + pr, py + pr], fill=petal_col)
    cr = r * 0.34
    dr.ellipse([cx - cr, cy - cr, cx + cr, cy + cr], fill=center_col)


def _draw_star(dr: ImageDraw.ImageDraw, cx: float, cy: float, r: float, fill):
    pts = []
    for k in range(8):
        a = k * math.pi / 4.0
        rad = r if k % 2 == 0 else r * 0.34
        pts.append((cx + math.cos(a) * rad, cy + math.sin(a) * rad))
    dr.polygon(pts, fill=fill)


def make_theme_borders(slug: str, pri: tuple, sec: tuple, kind: str):
    """Draw 3 bespoke supersampled PNG RGBA decorations: banner_tl, banner_tr, hero_frame."""
    BORDER_DIR.mkdir(parents=True, exist_ok=True)
    # 1) Banner Top-Left (680x240 -> 340x120)
    W, H = 680, 240
    im_tl = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    dr = ImageDraw.Draw(im_tl)

    if kind == "electric":
        # Pokédex LED housing + 3 glowing LEDs + electric zigzag border rail
        dr.rounded_rectangle([14, 14, 330, 82], radius=24, fill=(*pri, 235), outline=(255, 255, 255, 220), width=4)
        # Main blue camera lens LED
        dr.ellipse([28, 22, 74, 68], fill=(56, 189, 248, 255), outline=(255, 255, 255, 255), width=5)
        dr.ellipse([38, 30, 50, 42], fill=(224, 242, 254, 235))
        # 3 small Pokédex LEDs (Red, Yellow, Green)
        for idx, c in enumerate(((239, 68, 68), (250, 204, 21), (34, 197, 94))):
            cx = 98 + idx * 30
            dr.ellipse([cx - 10, 32, cx + 10, 52], fill=(*c, 255), outline=(255, 255, 255, 220), width=2)
        # Zigzag electric bolt strip
        zz = [(205, 48), (235, 32), (255, 58), (285, 34), (312, 54)]
        dr.line(zz, fill=(*sec, 255), width=6)
        _draw_bolt(dr, 355, 16, 62, (*sec, 250), outline=(146, 64, 14, 230))
        _draw_bolt(dr, 38, 100, 46, (*sec, 210))

    elif kind == "fire":
        # Volcano Forge corner scales + Fire-type HP bar trim + flame tongues
        dr.rounded_rectangle([14, 16, 360, 56], radius=16, fill=(45, 20, 12, 225), outline=(*pri, 245), width=4)
        dr.rounded_rectangle([24, 25, 270, 47], radius=10, fill=(*pri, 245))
        dr.rounded_rectangle([24, 25, 190, 36], radius=6, fill=(253, 186, 116, 220))
        # Dragon scale scallops below bar
        for k in range(5):
            sx = 26 + k * 54
            dr.pieslice([sx, 50, sx + 56, 98], 0, 180, fill=(*sec, 190), outline=(254, 215, 170, 210), width=2)
        # Flame tips
        for fx, fy, sc in ((385, 16, 1.0), (425, 26, 0.72), (34, 110, 0.85)):
            pts = [(fx, fy + 58 * sc), (fx - 20 * sc, fy + 34 * sc), (fx - 6 * sc, fy),
                   (fx + 10 * sc, fy + 24 * sc), (fx + 22 * sc, fy + 10 * sc), (fx + 18 * sc, fy + 58 * sc)]
            dr.polygon(pts, fill=(*pri, 235))
            in_pts = [(fx, fy + 52 * sc), (fx - 8 * sc, fy + 34 * sc), (fx, fy + 18 * sc), (fx + 10 * sc, fy + 38 * sc)]
            dr.polygon(in_pts, fill=(254, 240, 138, 240))

    elif kind == "grass":
        # Botanical vines curling along top & left edge + lush leaves + pink Venusaur blossoms
        dr.line([(16, 210), (24, 120), (42, 48), (110, 26), (220, 22), (350, 28), (440, 20)], fill=(*pri, 235), width=9)
        for lx, ly, ang in ((42, 150, -45), (58, 92, -25), (105, 42, 20), (180, 32, -15), (275, 36, 18), (370, 32, -12)):
            _draw_leaf(dr, lx, ly, 34, 15, ang, (*pri, 235), (187, 247, 208, 220))
        _draw_flower(dr, 52, 46, 30, (*sec, 245), (254, 240, 138, 255))
        _draw_flower(dr, 232, 34, 22, (*sec, 235), (254, 240, 138, 255))
        _draw_flower(dr, 32, 195, 20, (*sec, 220), (254, 240, 138, 255))

    elif kind == "water":
        # Cresting hydro waves + geometric turtle-shell corner shield + sparkling water droplets
        for k in range(6):
            wx = 18 + k * 62
            dr.arc([wx, 18, wx + 76, 76], 180, 360, fill=(*pri, 230), width=7)
            dr.arc([wx + 12, 34, wx + 78, 86], 180, 360, fill=(*sec, 205), width=5)
        # Turtle shell hex emblem at top-left
        hex_pts = [(54, 20), (88, 38), (88, 76), (54, 94), (20, 76), (20, 38)]
        dr.polygon(hex_pts, fill=(*pri, 235), outline=(224, 242, 254, 245), width=4)
        dr.polygon([(54, 34), (74, 45), (74, 69), (54, 80), (34, 69), (34, 45)], outline=(*sec, 240), width=3)
        for bx, by, br in ((115, 70, 12), (146, 56, 9), (44, 132, 14), (32, 168, 9), (410, 44, 11)):
            dr.ellipse([bx - br, by - br, bx + br, by + br], fill=(186, 230, 253, 180), outline=(*sec, 240), width=3)

    elif kind == "ghost":
        # Spectral swirling purple mist clouds + glowing neon Lavender frame corner
        ov = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        od = ImageDraw.Draw(ov)
        for mx, my, mr, col in (
            (55, 58, 52, pri), (125, 42, 38, pri), (195, 34, 30, sec),
            (40, 130, 40, pri), (88, 95, 28, sec), (265, 28, 24, pri),
        ):
            od.ellipse([mx - mr, my - mr, mx + mr, my + mr], fill=(*col, 95))
        ov = ov.filter(ImageFilter.GaussianBlur(radius=14))
        im_tl = Image.alpha_composite(im_tl, ov)
        dr = ImageDraw.Draw(im_tl)
        # Crisp neon L-frame corner
        dr.line([(18, 195), (18, 18), (370, 18)], fill=(*pri, 245), width=6)
        dr.line([(32, 165), (32, 32), (310, 32)], fill=(*sec, 210), width=3)
        # Glowing crimson-eye sparkle accents
        for sx, sy, sr in ((72, 66, 14), (160, 46, 10), (48, 145, 10)):
            _draw_star(dr, sx, sy, sr, (248, 247, 255, 235))

    elif kind == "fairy":
        # Iridescent glossy Aqua-Pink bubble garland curving around top-left corner
        bubbles = [
            (48, 48, 34, pri), (102, 36, 24, sec), (148, 44, 28, pri), (200, 34, 20, sec),
            (246, 40, 24, pri), (296, 32, 16, sec), (340, 36, 18, pri),
            (38, 108, 24, sec), (46, 158, 18, pri), (34, 198, 13, sec),
        ]
        for bx, by, br, col in bubbles:
            dr.ellipse([bx - br, by - br, bx + br, by + br], fill=(*col, 110), outline=(*col, 240), width=4)
            dr.ellipse([bx - br * 0.55, by - br * 0.55, bx - br * 0.12, by - br * 0.12], fill=(255, 255, 255, 235))
        for sx, sy in ((80, 74), (176, 62), (76, 138)):
            _draw_star(dr, sx, sy, 11, (254, 240, 138, 240))

    elif kind == "heal":
        # Pokémon Center pink cross medallion + delicate angel wing plumes
        # Angel wing feathers sweeping right from medallion
        for k in range(5):
            ang = -18 + k * 10
            _draw_leaf(dr, 128 + k * 46, 42 + k * 4, 40 - k * 3, 14, ang, (255, 255, 255, 235), (*pri, 180))
        # Medallion circle + crisp pink healing cross
        dr.ellipse([18, 18, 102, 102], fill=(255, 255, 255, 245), outline=(*pri, 245), width=5)
        dr.rounded_rectangle([49, 34, 71, 86], radius=6, fill=(*pri, 250))
        dr.rounded_rectangle([34, 49, 86, 71], radius=6, fill=(*pri, 250))
        # Tiny vertical wing accents along left
        for k in range(3):
            _draw_leaf(dr, 44, 132 + k * 34, 24, 10, 75, (*sec, 195), (255, 255, 255, 210))

    elif kind == "steel":
        # 45-degree beveled Titanium armor corner plate with rivets + cyan blueprint ticks
        plate = [(14, 195), (14, 48), (48, 14), (410, 14), (390, 48), (64, 48), (48, 64), (48, 180)]
        dr.polygon(plate, fill=(*pri, 238), outline=(30, 41, 59, 245), width=4)
        # Metallic inner bevel line
        dr.line([(26, 175), (26, 54), (54, 26), (382, 26)], fill=(226, 232, 240, 225), width=3)
        # Rivets
        for rx, ry in ((56, 32), (120, 32), (200, 32), (280, 32), (355, 32), (32, 95), (32, 152)):
            dr.ellipse([rx - 6, ry - 6, rx + 6, ry + 6], fill=(203, 213, 225, 255), outline=(30, 41, 59, 255), width=2)
        # Cyan ice-eye blueprint ruler ticks
        for tx in range(70, 390, 22):
            th = 12 if (tx - 70) % 44 == 0 else 6
            dr.line([(tx, 52), (tx, 52 + th)], fill=(*sec, 240), width=3)

    elif kind == "lagoon":
        # Hoenn Explorer topographic contour arcs + orange Swampert cheek-fin blades
        for r in (65, 98, 132, 168):
            dr.arc([14 - r // 3, 14 - r // 3, 14 + r, 14 + r], 0, 95, fill=(*pri, 205), width=4)
        # Orange cheek-fin triple spikes pointing right & down
        for k, (fx, fy, dx, dy) in enumerate(((120, 24, 54, 12), (112, 48, 46, 22), (96, 70, 38, 30))):
            dr.polygon([(fx, fy), (fx + dx, fy + dy), (fx + 4, fy + 16)], fill=(*sec, 245), outline=(124, 45, 18, 220))
        # Compass rose badge
        dr.ellipse([22, 22, 82, 82], fill=(255, 255, 255, 235), outline=(*pri, 245), width=4)
        _draw_star(dr, 52, 52, 22, (*sec, 245))
        dr.line([(190, 26), (410, 26)], fill=(*pri, 210), width=5)

    elif kind == "royal":
        # Unova Royalty Art-Nouveau Golden Filigree + Curling Emerald Leaf Collar (Boss #120!)
        dr.line([(20, 200), (20, 26), (430, 26)], fill=(*sec, 245), width=7)
        dr.line([(34, 170), (34, 40), (370, 40)], fill=(*pri, 230), width=4)
        # Golden Art-Nouveau curl scrolls
        dr.arc([24, 24, 118, 118], 160, 355, fill=(*sec, 250), width=7)
        dr.arc([110, 14, 198, 92], 180, 360, fill=(*sec, 240), width=6)
        # Emerald leaf collar flourishes
        for lx, ly, ang in ((92, 52, 15), (168, 48, -10), (255, 42, 12), (340, 38, -8), (48, 125, 78)):
            _draw_leaf(dr, lx, ly, 36, 14, ang, (*pri, 240), (254, 243, 199, 235))
        # Ruby jewel centerpiece at corner
        dr.polygon([(52, 28), (68, 46), (52, 64), (36, 46)], fill=(190, 18, 60, 250), outline=(254, 240, 138, 255))

    # Downsample 2x -> 340x120 LANCZOS
    tl_out = im_tl.resize((340, 120), Image.Resampling.LANCZOS)
    tl_out.save(BORDER_DIR / f"{slug}_banner_tl.png", optimize=True)

    # 2) Banner Top-Right = crisp horizontal mirror of TL
    tr_out = tl_out.transpose(Image.Transpose.FLIP_LEFT_RIGHT)
    tr_out.save(BORDER_DIR / f"{slug}_banner_tr.png", optimize=True)

    # 3) Hero Open-Center Frame (720x720 -> 360x360) with matching corner trims (center 100% transparent!)
    S = 720
    hf = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    hd = ImageDraw.Draw(hf)
    # Thin outer double frame
    hd.rounded_rectangle([14, 14, S - 14, S - 14], radius=34, outline=(*pri, 215), width=8)
    hd.rounded_rectangle([28, 28, S - 28, S - 28], radius=26, outline=(*sec, 175), width=4)
    # Corner accents on all 4 corners (open center stays 100% clear for Pokémon Hero!)
    corners = [(48, 48), (S - 48, 48), (48, S - 48), (S - 48, S - 48)]
    for cx, cy in corners:
        if kind == "electric":
            hd.ellipse([cx - 22, cy - 22, cx + 22, cy + 22], fill=(*sec, 235), outline=(*pri, 245), width=4)
            _draw_star(hd, cx, cy, 13, (255, 255, 255, 245))
        elif kind == "steel":
            hd.polygon([(cx, cy - 22), (cx + 22, cy), (cx, cy + 22), (cx - 22, cy)], fill=(*pri, 240), outline=(*sec, 245))
            hd.ellipse([cx - 7, cy - 7, cx + 7, cy + 7], fill=(*sec, 250))
        elif kind == "heal":
            hd.ellipse([cx - 22, cy - 22, cx + 22, cy + 22], fill=(255, 255, 255, 240), outline=(*pri, 245), width=4)
            hd.rectangle([cx - 5, cy - 13, cx + 5, cy + 13], fill=(*pri, 245))
            hd.rectangle([cx - 13, cy - 5, cx + 13, cy + 5], fill=(*pri, 245))
        elif kind in ("grass", "royal"):
            hd.ellipse([cx - 20, cy - 20, cx + 20, cy + 20], fill=(*sec, 230), outline=(*pri, 245), width=4)
            _draw_star(hd, cx, cy, 14, (255, 251, 235, 245))
        else:
            hd.ellipse([cx - 18, cy - 18, cx + 18, cy + 18], fill=(*sec, 215), outline=(*pri, 245), width=4)
            hd.ellipse([cx - 7, cy - 7, cx + 7, cy + 7], fill=(255, 255, 255, 230))
    hf.resize((360, 360), Image.Resampling.LANCZOS).save(BORDER_DIR / f"{slug}_hero_frame.png", optimize=True)


def build_single_pokemon_gif(out_name: str, slug: str, title: str, bg_rgb: tuple, pri: tuple, sec: tuple, ink: tuple, kind: str) -> Path:
    """Create <= 250 KB animated evolution GIF showing S0 (Silhouette) -> S5 (Ultimate + elemental sparks)."""
    GIF_DIR.mkdir(parents=True, exist_ok=True)
    W, H = 300, 340
    stages = [Image.open(ASSETS_DIR / slug / f"stage_{k}.png").convert("RGBA") for k in range(6)]
    hero_frame = Image.open(BORDER_DIR / f"{slug}_hero_frame.png").convert("RGBA").resize((226, 226), Image.Resampling.LANCZOS)
    pcts = [0, 20, 45, 70, 90, 100]
    st_labels = [
        "0% — Who's That Pokémon?",
        "20% — Stage 1 Awakened!",
        "45% — Stage 2 Evolving...",
        "70% — Stage 3 Growing Strong!",
        "90% — Stage 4 Almost Max!",
        "100% — FINAL EVOLUTION MAX!",
    ]
    try:
        f_title = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 14)
        f_sub = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 12)
    except Exception:
        f_title = f_sub = ImageFont.load_default()

    frames: list[Image.Image] = []
    durations: list[int] = []

    def _render_frame(st_idx: int, bounce_dy: int = 0, spark_phase: int = -1) -> Image.Image:
        im = Image.new("RGBA", (W, H), (*bg_rgb, 255))
        dr = ImageDraw.Draw(im)
        # Top header pill
        dr.rounded_rectangle([10, 8, W - 10, 36], radius=10, fill=(*pri, 255))
        dr.text((18, 13), title[:34], fill=(255, 255, 255), font=f_title)
        # Hero card backdrop
        card_bg = (34, 28, 61, 255) if kind == "ghost" else (255, 255, 255, 235)
        dr.rounded_rectangle([37, 46, 263, 272], radius=18, fill=card_bg)
        # Sprite centered
        sp = stages[st_idx].resize((202, 202), Image.Resampling.LANCZOS)
        im.alpha_composite(sp, (49, 58 + bounce_dy))
        im.alpha_composite(hero_frame, (37, 46))

        # Elemental spark burst on S5 celebration frames!
        if spark_phase >= 0:
            sd = ImageDraw.Draw(im)
            for k in range(8):
                ang = k * math.pi / 4.0 + spark_phase * 0.35
                rad = 72 + spark_phase * 14
                px = int(150 + math.cos(ang) * rad)
                py = int(159 + math.sin(ang) * rad)
                col = (*sec, 240) if k % 2 == 0 else (*pri, 230)
                _draw_star(sd, px, py, 9 - spark_phase, col)

        # Progress bar & stage label
        dr.rounded_rectangle([18, 282, W - 18, 298], radius=8, fill=(226, 232, 240) if kind != "ghost" else (55, 48, 92))
        fill_w = int((W - 36) * pcts[st_idx] / 100.0)
        if fill_w > 6:
            dr.rounded_rectangle([18, 282, 18 + fill_w, 298], radius=8, fill=(*sec, 255) if st_idx == 5 else (*pri, 255))
        dr.text((18, 306), st_labels[st_idx], fill=ink, font=f_sub)
        return im.convert("RGB")

    for st_idx in range(5):
        frames.append(_render_frame(st_idx, bounce_dy=0))
        durations.append(550)
        frames.append(_render_frame(st_idx, bounce_dy=-5))
        durations.append(180)
    # Stage 5 Final Evolution celebration loop (4 sparkling frames!)
    for ph, dy in ((0, -7), (1, 0), (2, -5), (3, 0)):
        frames.append(_render_frame(5, bounce_dy=dy, spark_phase=ph))
        durations.append(320 if ph < 3 else 900)

    out_path = GIF_DIR / f"{out_name}.gif"
    # Quantize nicely and enforce <= 250 KB
    for colors in (128, 96, 64):
        pal_frames = [f.quantize(colors=colors, method=Image.Quantize.MEDIANCUT, dither=Image.Dither.NONE) for f in frames]
        pal_frames[0].save(out_path, save_all=True, append_images=pal_frames[1:], duration=durations, loop=0, optimize=True)
        if out_path.stat().st_size <= 250 * 1024:
            break
    return out_path


def build_master_showcase_gif() -> Path:
    """Create 1 master 2x5 showcase GIF cycling all 10 Pokémon (#111-#120) from S0 -> S5 simultaneously!"""
    W, H = 960, 490
    tile = 166
    pad = 16
    start_x = (W - (5 * tile + 4 * pad)) // 2
    start_y = 68

    all_sprites = [
        [Image.open(ASSETS_DIR / slug / f"stage_{k}.png").convert("RGBA").resize((132, 132), Image.Resampling.LANCZOS) for k in range(6)]
        for _, slug, *_ in PKM_THEMES
    ]
    try:
        f_h1 = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 22)
        f_sub = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 13)
        f_cap = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 12)
    except Exception:
        f_h1 = f_sub = f_cap = ImageFont.load_default()

    pcts = [0, 20, 45, 70, 90, 100]
    frames = []
    durations = []
    for st_idx in range(6):
        im = Image.new("RGBA", (W, H), (22, 24, 38, 255))
        dr = ImageDraw.Draw(im)
        dr.rounded_rectangle([14, 10, W - 14, 54], radius=14, fill=(38, 42, 68, 255), outline=(250, 204, 21, 210), width=2)
        dr.text((28, 19), f"POKEMON EVOLUTION FINAL (#111-#120)  •  STAGE S{st_idx} ({pcts[st_idx]}%)", fill=(255, 247, 214), font=f_h1)
        dr.text((W - 265, 24), "120 Templates Milestone v5.1", fill=(148, 197, 255), font=f_sub)

        for idx, (out_name, slug, title, bg_rgb, pri, sec, ink, kind) in enumerate(PKM_THEMES):
            r, c = divmod(idx, 5)
            x = start_x + c * (tile + pad)
            y = start_y + r * (tile + 34)
            dr.rounded_rectangle([x, y, x + tile, y + tile + 22], radius=14, fill=(*bg_rgb, 255), outline=(*pri, 235), width=3)
            im.alpha_composite(all_sprites[idx][st_idx], (x + 17, y + 10))
            short = title.split(" ", 1)[1].split(" ")[0]
            badge_col = (*sec, 255) if st_idx == 5 else (*pri, 255)
            dr.rounded_rectangle([x + 8, y + tile - 6, x + tile - 8, y + tile + 16], radius=7, fill=badge_col)
            dr.text((x + 16, y + tile - 3), f"#{111+idx} {short}", fill=(255, 255, 255), font=f_cap)

        dr.text((24, H - 24),
                "Artwork: In-Progress Pokémon (inprogresspokemon.tumblr.com) • Fan-made phi thương mại • © 2026 Dyu",
                fill=(180, 192, 216), font=f_cap)
        frames.append(im.convert("RGB").quantize(colors=128, method=Image.Quantize.MEDIANCUT, dither=Image.Dither.NONE))
        durations.append(750 if st_idx < 5 else 1600)

    out_p = GIF_DIR / "pokemon_final_111_120_preview.gif"
    frames[0].save(out_p, save_all=True, append_images=frames[1:], duration=durations, loop=0, optimize=True)
    return out_p


def main():
    print("=== 1) GENERATING 10 UNIQUE POKEMON BORDER SETS (30 PNG RGBA) ===")
    for out_name, slug, title, bg_rgb, pri, sec, ink, kind in PKM_THEMES:
        make_theme_borders(slug, pri, sec, kind)
        print(f"  ✓ {slug}: banner_tl + banner_tr + hero_frame")

    print("\n=== 2) GENERATING 10 EVOLUTION GIFs (<= 250 KB EACH) + 1 MASTER SHOWCASE GIF ===")
    for out_name, slug, title, bg_rgb, pri, sec, ink, kind in PKM_THEMES:
        gp = build_single_pokemon_gif(out_name, slug, title, bg_rgb, pri, sec, ink, kind)
        sz_kb = gp.stat().st_size / 1024.0
        print(f"  ✓ {gp.name:22s} {sz_kb:6.1f} KB ({'OK' if sz_kb <= 250 else 'OVER!'})")
        assert sz_kb <= 250.0, f"{gp.name} exceeded 250 KB ({sz_kb:.1f} KB)!"

    mp = build_master_showcase_gif()
    print(f"  ★ MASTER: {mp.name} ({mp.stat().st_size / 1024.0:.1f} KB)")


if __name__ == "__main__":
    main()
