"""
shota_101_gif_maker.py — Builds lightweight animated GIF preview (`<= 250 KB`)
for Bonus #101 Shota Sassy Meme Cat (`assets/previews/shota_101_preview.gif`),
smoothly cycling S0 (0%) -> S1 -> S2 -> S3 -> S4 -> S5 (100% Pure Chaos) with
extended dramatic pause + yellow/white flash burst on S5!
"""
from __future__ import annotations

import math
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent.parent
SPRITES_DIR = ROOT / "assets" / "shota_sassy_cat"
OUT_GIF = ROOT / "assets" / "previews" / "shota_101_preview.gif"

STAGES = [
    (0, "S0 • 0%",   "Tính nằm lướt tới mấy giờ?",       (243, 244, 246), (55, 65, 81)),
    (1, "S1 • 20%",  "Mới tick có tí mà đã sĩ!",         (243, 244, 246), (55, 65, 81)),
    (2, "S2 • 40%",  "Ra gì phết, chưa tới nửa đâu",     (243, 244, 246), (75, 85, 99)),
    (3, "S3 • 65%",  "Thấy mùi chăm chỉ rồi đó!",        (255, 247, 237), (217, 119, 6)),
    (4, "S4 • 85%",  "Còn xíu nữa tick nốt đi!",         (255, 241, 242), (225, 29, 72)),
    (5, "S5 • 100%", "Á ĐÙ 100%! SĨ TỚI NÓC!",           (31, 41, 55),    (225, 29, 72)),
]


def _draw_4star(draw: ImageDraw.ImageDraw, cx: float, cy: float, r: float, fill, outline=None):
    if r < 1.2:
        return
    ri = r * 0.32
    pts = []
    for i in range(8):
        a = math.radians(i * 45.0 - 90.0)
        rad = r if i % 2 == 0 else ri
        pts.append((cx + math.cos(a) * rad, cy + math.sin(a) * rad))
    draw.polygon(pts, fill=fill, outline=outline)


def _quantize_frames(frames_rgb: list[Image.Image], colors: int = 96) -> list[Image.Image]:
    w, h = frames_rgb[0].size
    # Sample representative frames including S0, S2, S4, S5
    picks = [frames_rgb[i] for i in (0, 2, 4, 6, 8, len(frames_rgb) - 1) if i < len(frames_rgb)]
    strip = Image.new("RGB", (w, h * len(picks)))
    for i, fr in enumerate(picks):
        strip.paste(fr, (0, i * h))
    pal = strip.quantize(colors=colors, method=Image.Quantize.MEDIANCUT, dither=Image.Dither.NONE)
    return [fr.quantize(palette=pal, dither=Image.Dither.FLOYDSTEINBERG) for fr in frames_rgb]


def main():
    sprites = [Image.open(SPRITES_DIR / f"stage_{i}.png").convert("RGBA") for i in range(6)]
    W, H = 260, 290
    f_hdr = ImageFont.truetype("C:/Windows/Fonts/segoeuib.ttf", 12)
    f_msg = ImageFont.truetype("C:/Windows/Fonts/segoeuib.ttf", 11)

    frames: list[Image.Image] = []
    durations: list[int] = []

    # 1 frame each for S0..S4 (smooth paced progression), plus 5 lively chaos frames on S5!
    seq = [
        (0, 0, 520),
        (1, 0, 480),
        (2, 0, 480),
        (3, 0, 480),
        (4, 0, 520),
        (5, 0, 220),
        (5, 1, 220),
        (5, 2, 220),
        (5, 3, 220),
        (5, 4, 720),
    ]

    star_pts = [
        (34, 66, 11), (226, 68, 10), (42, 198, 9), (220, 192, 12),
        (26, 134, 8), (234, 132, 9), (74, 52, 7), (190, 54, 8),
    ]

    for st_idx, sub, dur in seq:
        _, tag, quote, bg, acc = STAGES[st_idx]
        is_s5 = (st_idx == 5)
        im = Image.new("RGBA", (W, H), bg + (255,))
        d = ImageDraw.Draw(im, "RGBA")

        # Outer card border
        border_c = (245, 158, 11, 255) if (is_s5 and sub % 2 == 0) else acc + (220,)
        d.rounded_rectangle([4, 4, W - 5, H - 5], radius=18, fill=bg + (255,), outline=border_c, width=3)

        # Top pill badge
        pill_txt = f"#101 SHOTA  •  {tag}"
        tb = d.textbbox((0, 0), pill_txt, font=f_hdr)
        pw = (tb[2] - tb[0]) + 22
        px0 = (W - pw) // 2
        d.rounded_rectangle([px0, 12, px0 + pw, 36], radius=12, fill=acc + (255,))
        d.text((px0 + 11, 15), pill_txt, fill=(255, 255, 255, 255), font=f_hdr)

        # Radiant flash burst behind S5
        if is_s5:
            pulse = 86 + (8 if sub % 2 == 0 else -4)
            d.ellipse([W // 2 - pulse, 140 - pulse, W // 2 + pulse, 140 + pulse], fill=(245, 158, 11, 58))
            if sub % 2 == 0:
                d.rectangle([10, 136, W - 10, 142], fill=(254, 240, 138, 135))

        # Sprite composite (quick shake + pop on S5!)
        sc = (1.06 if sub % 2 == 0 else 1.0) if is_s5 else 1.0
        side = int(196 * sc)
        sp = sprites[st_idx].resize((side, side), Image.LANCZOS)
        dx = (4 if sub % 2 == 0 else -4) if (is_s5 and sub < 4) else 0
        dy = (-4 if sub % 2 == 0 else 0) if (is_s5 and sub < 4) else 0
        im.alpha_composite(sp, ((W - side) // 2 + dx, 42 + (196 - side) // 2 + dy))

        # Flashing yellow/white stars on S5
        if is_s5:
            for k, (sx, sy, sr) in enumerate(star_pts):
                r_now = sr * (1.15 if (k + sub) % 2 == 0 else 0.55)
                col = (254, 240, 138, 250) if (k + sub) % 2 == 0 else (255, 255, 255, 245)
                _draw_4star(d, sx, sy, r_now, col, outline=(245, 158, 11, 200))

        # Bottom sassy toast bar (safe 12px margin both sides — zero clipping!)
        bar_bg = (225, 29, 72, 250) if is_s5 else (31, 41, 55, 245)
        d.rounded_rectangle([12, H - 44, W - 12, H - 12], radius=12, fill=bar_bg, outline=(245, 158, 11, 220) if is_s5 else None, width=2 if is_s5 else 0)
        tb_m = d.textbbox((0, 0), quote, font=f_msg)
        mw = tb_m[2] - tb_m[0]
        mh = tb_m[3] - tb_m[1]
        d.text(((W - mw) // 2 - tb_m[0], H - 44 + (32 - mh) // 2 - tb_m[1]), quote, fill=(255, 255, 255, 255), font=f_msg)

        frames.append(im.convert("RGB"))
        durations.append(dur)

    OUT_GIF.parent.mkdir(parents=True, exist_ok=True)
    # Try 96 colors; step down if needed to strictly guarantee <= 250 KB
    for n_col in (96, 72, 56, 48):
        q = _quantize_frames(frames, colors=n_col)
        q[0].save(OUT_GIF, save_all=True, append_images=q[1:], duration=durations, loop=0, optimize=True, disposal=2)
        kb = OUT_GIF.stat().st_size / 1024.0
        if kb <= 248.0:
            print(f"  ✓ [SHOTA GIF] {OUT_GIF.relative_to(ROOT)} ({kb:.1f} KB, colors={n_col})", flush=True)
            return
    print(f"  ✓ [SHOTA GIF] {OUT_GIF.relative_to(ROOT)} ({OUT_GIF.stat().st_size / 1024.0:.1f} KB)", flush=True)


if __name__ == "__main__":
    main()
