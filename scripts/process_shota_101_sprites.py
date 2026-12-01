"""
process_shota_101_sprites.py — Cuts & chroma-keys the 6 Shota Sassy Meme Cat sprites (#101)
from `assets/raw_101/grid.png` (or fallback uploaded source), removes gray grid dividers &
bottom dark caption bars, applies smooth fur despill & preserves S5 starburst + laser glow,
outputs 6 normalized 500x500 RGBA PNGs into `assets/shota_sassy_cat/stage_0..5.png`, and
builds `previews/assets_contact_sheet_101_shota.jpg`.
"""
from __future__ import annotations

import sys
from pathlib import Path
import numpy as np
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent.parent
RAW_DIR = ROOT / "assets" / "raw_101"
OUT_DIR = ROOT / "assets" / "shota_sassy_cat"
CONTACT_OUT = ROOT / "previews" / "assets_contact_sheet_101_shota.jpg"

UPLOADED_FALLBACK = Path(
    r"C:\Users\thitr\.gemini\antigravity\brain\b0a27be6-6fdd-42d5-82d0-34023ae2cffc\.user_uploaded\media_1796024992014_e235f35c.jpg"
)

STAGE_META = [
    ("S0 (0%)", "Deadpan"),
    ("S1 (1–24%)", "Suspicious"),
    ("S2 (25–49%)", "Smug"),
    ("S3 (50–74%)", "Unhinged"),
    ("S4 (75–99%)", "Out of Control"),
    ("S5 (100% MAX)", "Pure Chaos"),
]


def _find_grid_source() -> Path:
    for p in (RAW_DIR / "grid.png", RAW_DIR / "grid.jpg", UPLOADED_FALLBACK):
        if p.exists():
            return p
    raise FileNotFoundError("Could not find assets/raw_101/grid.png or uploaded grid source!")


def _detect_split_lines(arr: np.ndarray) -> tuple[list[tuple[int, int]], list[tuple[int, int]]]:
    """Detect exact 2x3 cell bounds, stripping gray divider borders."""
    H, W, _ = arr.shape
    # Horizontal split near H/2: look for high-brightness low-saturation gray band
    r, g, b = arr[:, :, 0].astype(float), arr[:, :, 1].astype(float), arr[:, :, 2].astype(float)
    sat = np.maximum(np.maximum(r, g), b) - np.minimum(np.minimum(r, g), b)
    lum = (r + g + b) / 3.0
    is_gray = (sat < 18) & (lum > 140)

    mid_y_band = is_gray[H // 2 - 20 : H // 2 + 20, :].mean(axis=1)
    y_split = (H // 2 - 20) + int(np.argmax(mid_y_band))

    c1_band = is_gray[:, W // 3 - 20 : W // 3 + 20].mean(axis=0)
    x_s1 = (W // 3 - 20) + int(np.argmax(c1_band))

    c2_band = is_gray[:, (2 * W) // 3 - 20 : (2 * W) // 3 + 20].mean(axis=0)
    x_s2 = ((2 * W) // 3 - 20) + int(np.argmax(c2_band))

    pad = 5
    rows = [(pad, y_split - pad), (y_split + pad, H - pad)]
    cols = [(pad, x_s1 - pad), (x_s1 + pad, x_s2 - pad), (x_s2 + pad, W - pad)]
    return rows, cols


def _crop_caption_bar(cell_rgb: np.ndarray) -> np.ndarray:
    """Remove dark semi-transparent caption bar at bottom of each cell."""
    h, w, _ = cell_rgb.shape
    # Sample bottom 25% of cell: caption bar has noticeably darker green on left/right edges
    # Compare row luminance on left 12% + right 12% margin (normally pure green or caption bar)
    r = cell_rgb[:, :, 0].astype(float)
    g = cell_rgb[:, :, 1].astype(float)
    b = cell_rgb[:, :, 2].astype(float)
    lum = (r + g + b) / 3.0
    edge_lum = np.concatenate([lum[:, : max(8, w // 10)], lum[:, -max(8, w // 10) :]], axis=1).mean(axis=1)
    # Normal green background luminance is around ~80-95; darkened caption bar drops sharply by >= 18
    ref_lum = float(np.median(edge_lum[int(h * 0.15) : int(h * 0.55)]))
    cut_y = int(h * 0.865)
    for y in range(int(h * 0.72), h):
        if edge_lum[y] < ref_lum - 16.0:
            cut_y = max(int(h * 0.72), y - 2)
            break
    return cell_rgb[:cut_y, :, :]


def _chroma_key_cat(cell_rgb: np.ndarray, is_s5: bool = False) -> Image.Image:
    """Chroma-key green screen with smooth fur despill & S5 starburst/laser glow preservation."""
    arr = cell_rgb.astype(np.float32)
    h, w, _ = arr.shape
    r, g, b = arr[:, :, 0], arr[:, :, 1], arr[:, :, 2]

    # Estimate exact local green-screen color from top corners
    corners = np.concatenate([
        arr[:20, :20].reshape(-1, 3),
        arr[:20, -20:].reshape(-1, 3),
    ], axis=0)
    # Filter to green-dominant pixels only
    c_mask = (corners[:, 1] - np.maximum(corners[:, 0], corners[:, 2])) > 55
    if c_mask.any():
        bg_r, bg_g, bg_b = np.median(corners[c_mask], axis=0)
    else:
        bg_r, bg_g, bg_b = 5.0, 170.0, 72.0

    # Green dominance score: positive on green screen, near 0 or negative on cat fur/pink/black
    max_rb = np.maximum(r, b)
    g_dom = g - max_rb

    if is_s5:
        # S5 has bright white starburst (left) + diagonal rays + horizontal laser beam (right)
        # blended additively/alpha over green screen!
        # Any pixel where cat subject exists has low g_dom; any pixel where white light is over green
        # has elevated R & B relative to pure green background (bg_r ~ 5, bg_b ~ 72).
        # Compute background distance in (R, B) and green-key alpha separately!
        # 1) Standard opaque subject alpha (cat body/face/ears/mouth)
        subj_alpha = np.clip((48.0 - g_dom) / 34.0, 0.0, 1.0)

        # 2) White-light glow alpha over green screen:
        # Pure green screen has R ~ bg_r (0..18). White light raises R linearly toward 255!
        # Also check min(R, B) boost so pure green stays 0 while white rays stay smooth & bright.
        glow_r = np.clip((r - (bg_r + 16.0)) / max(1.0, (235.0 - (bg_r + 16.0))), 0.0, 1.0)
        # Boost mid-glow visibility slightly with gamma 0.72 so radial rays & laser stay vivid on white Excel cards!
        glow_alpha = np.power(glow_r, 0.72)
        # Only count as glow where pixel is actually bright (G >= 150) so dark noise isn't picked up
        glow_alpha = np.where((g >= 145.0) & (r > bg_r + 16.0), glow_alpha, 0.0)

        alpha = np.maximum(subj_alpha, glow_alpha)

        # Despill:
        # - On ANY green-dominant pixel with glow (g_dom > 8 & glow_alpha > 0.01):
        #   replace green-tinted ray color smoothly with pure radiant white -> warm gold!
        #   Core (glow_r high) = pure white (255,255,255); outer rays = warm flash gold (255,220,90)
        #   so starburst + laser pop vividly on BOTH white Excel sheets and dark headers!
        spill = np.maximum(0.0, g - max_rb)
        out_r = np.clip(r + spill * 0.14 * (1.0 - np.clip((subj_alpha - 0.85) / 0.15, 0.0, 1.0)), 0.0, 255.0)
        out_g = np.where(g_dom > 5.0, np.minimum(g, max_rb + 3.0), g)
        out_b = np.clip(b + spill * 0.10 * (1.0 - np.clip((subj_alpha - 0.85) / 0.15, 0.0, 1.0)), 0.0, 255.0)

        glow_mix = np.clip((g_dom - 6.0) / 18.0, 0.0, 1.0) * np.where(glow_alpha > 0.01, 1.0, 0.0)
        halo_t = np.clip(1.0 - glow_r * 1.15, 0.0, 1.0)
        glow_col_r = 255.0
        glow_col_g = 255.0 - 32.0 * halo_t
        glow_col_b = 255.0 - 155.0 * halo_t
        out_r = out_r * (1.0 - glow_mix) + glow_col_r * glow_mix
        out_g = out_g * (1.0 - glow_mix) + glow_col_g * glow_mix
        out_b = out_b * (1.0 - glow_mix) + glow_col_b * glow_mix

        # Clean any tiny corner watermark dot in bottom-right of S5 (y > 88%, x > 88%)
        corner_y = int(h * 0.88)
        corner_x = int(w * 0.88)
        alpha[corner_y:, corner_x:] = np.where(
            subj_alpha[corner_y:, corner_x:] > 0.7,
            alpha[corner_y:, corner_x:],
            0.0,
        )
    else:
        # S0..S4: crisp green-screen removal + gentle anti-aliased fur edge + fur despill
        # Green screen has g_dom ~ 80..115; cat white/gray/pink/black has g_dom <= ~14
        alpha = np.clip((52.0 - g_dom) / 34.0, 0.0, 1.0)
        # Clean stray faint green noise (< 0.06)
        alpha = np.where(alpha < 0.06, 0.0, alpha)

        # Smooth despill on fur edges (neutralizes green reflection on white fur!)
        # Push excess G down to avg/max of (R, B) and slightly brighten neutralized fur edges
        spill = np.maximum(0.0, g - max_rb)
        out_r = np.clip(r + spill * 0.14 * (1.0 - np.clip((alpha - 0.85) / 0.15, 0.0, 1.0)), 0.0, 255.0)
        out_g = np.where(g_dom > 5.0, np.minimum(g, max_rb + 4.0), g)
        out_b = np.clip(b + spill * 0.10 * (1.0 - np.clip((alpha - 0.85) / 0.15, 0.0, 1.0)), 0.0, 255.0)

    rgba = np.stack([
        np.clip(out_r, 0, 255).astype(np.uint8),
        np.clip(out_g, 0, 255).astype(np.uint8),
        np.clip(out_b, 0, 255).astype(np.uint8),
        np.clip(alpha * 255.0, 0, 255).astype(np.uint8),
    ], axis=-1)

    # Remove tiny isolated specks (< 25 px) via simple morphological/bbox cleanup on S0..S4
    if not is_s5:
        a_bin = rgba[:, :, 3] > 24
        # Keep rows/cols that have meaningful support
        ys = np.where(a_bin.sum(axis=1) > 2)[0]
        xs = np.where(a_bin.sum(axis=0) > 2)[0]
        if len(ys) and len(xs):
            rgba = rgba[ys[0] : ys[-1] + 1, xs[0] : xs[-1] + 1]
    else:
        a_bin = rgba[:, :, 3] > 18
        ys = np.where(a_bin.any(axis=1))[0]
        xs = np.where(a_bin.any(axis=0))[0]
        if len(ys) and len(xs):
            rgba = rgba[ys[0] : ys[-1] + 1, xs[0] : xs[-1] + 1]

    return Image.fromarray(rgba, "RGBA")


def _process_s5_original(path: Path) -> Image.Image:
    """If assets/raw_101/s5_original.jpg exists (on black bg), convert black bg to alpha preserving glow."""
    im = Image.open(path).convert("RGB")
    arr = np.asarray(im, dtype=np.float32)
    lum = np.max(arr, axis=2)
    # Remove any small bottom-right Gemini star watermark (bottom 10%, right 10%)
    h, w, _ = arr.shape
    alpha = np.clip((lum - 10.0) / 28.0, 0.0, 1.0)
    alpha[int(h * 0.88) :, int(w * 0.88) :] = 0.0
    rgba = np.dstack([arr.astype(np.uint8), (alpha * 255).astype(np.uint8)])
    a_bin = rgba[:, :, 3] > 16
    ys = np.where(a_bin.any(axis=1))[0]
    xs = np.where(a_bin.any(axis=0))[0]
    if len(ys) and len(xs):
        rgba = rgba[ys[0] : ys[-1] + 1, xs[0] : xs[-1] + 1]
    return Image.fromarray(rgba, "RGBA")


def _normalize_500(im: Image.Image, pad_ratio: float = 0.08) -> Image.Image:
    """Fit RGBA sprite cleanly into 500x500 canvas with ~8-10% padding, bottom-weighted nicely."""
    S = 500
    max_side = int(round(S * (1.0 - 2.0 * pad_ratio)))
    w, h = im.size
    scale = min(max_side / max(1, w), max_side / max(1, h))
    nw, nh = max(1, int(round(w * scale))), max(1, int(round(h * scale)))
    resized = im.resize((nw, nh), Image.LANCZOS)
    canvas = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    ox = (S - nw) // 2
    # Slightly bottom-anchored (leave ~6% bottom margin so cat bust sits naturally in cell!)
    oy = min(S - nh - int(S * 0.05), max(int(S * 0.06), (S - nh) // 2 + int(S * 0.03)))
    canvas.alpha_composite(resized, (ox, oy))
    return canvas


def _build_contact_sheet(sprites: list[Image.Image], out_path: Path):
    """Build crisp 2x3 verification contact sheet on checkerboard + dark card header."""
    CW, CH = 320, 355
    PAD = 18
    HDR = 62
    W = PAD * 4 + CW * 3
    H = HDR + PAD * 3 + CH * 2
    sheet = Image.new("RGB", (W, H), (243, 244, 246))
    d = ImageDraw.Draw(sheet)

    f_hdr = ImageFont.truetype("C:/Windows/Fonts/segoeuib.ttf", 22)
    f_sub = ImageFont.truetype("C:/Windows/Fonts/segoeui.ttf", 13)
    f_lbl = ImageFont.truetype("C:/Windows/Fonts/segoeuib.ttf", 14)

    # Dark charcoal header matching Shota palette (#1F2937 + #E11D48 accent)
    d.rectangle([0, 0, W, HDR], fill=(31, 41, 55))
    d.rectangle([0, HDR - 4, W, HDR], fill=(225, 29, 72))
    d.text((22, 11), "#101 SHOTA SASSY MEME CAT — 6-STAGE SPRITES (500x500 RGBA)", fill=(255, 255, 255), font=f_hdr)
    d.text((22, 39), "Chroma-Keyed + Fur Despill + S5 Starburst & Laser Preserved • Transparent PNG Check", fill=(245, 158, 11), font=f_sub)

    for idx, sp in enumerate(sprites):
        row = idx // 3
        col = idx % 3
        x0 = PAD + col * (CW + PAD)
        y0 = HDR + PAD + row * (CH + PAD)

        # Card frame
        d.rounded_rectangle([x0, y0, x0 + CW, y0 + CH], radius=14, fill=(255, 255, 255), outline=(209, 213, 219), width=2)
        # Subtle alpha checkerboard behind sprite (280x280)
        bx0, by0, bsz = x0 + 20, y0 + 14, 280
        tile = 14
        for ty in range(0, bsz, tile):
            for tx in range(0, bsz, tile):
                c = (242, 244, 247) if ((tx // tile + ty // tile) % 2 == 0) else (228, 232, 238)
                d.rectangle([bx0 + tx, by0 + ty, min(bx0 + bsz, bx0 + tx + tile), min(by0 + bsz, by0 + ty + tile)], fill=c)
        # Dark strip on S5 card half-background? No, keep clean medium-slate tint on S5 so white rays pop visually!
        if idx == 5:
            d.rectangle([bx0, by0, bx0 + bsz, by0 + bsz], fill=(55, 65, 81))

        thumb = sp.resize((bsz, bsz), Image.LANCZOS)
        sheet.paste(thumb, (bx0, by0), thumb)

        # Footer label bar
        tag, mood = STAGE_META[idx]
        bar_col = (225, 29, 72) if idx == 5 else (31, 41, 55)
        d.rounded_rectangle([x0 + 10, y0 + CH - 46, x0 + CW - 10, y0 + CH - 10], radius=10, fill=bar_col)
        lbl = f"{tag}  •  {mood}"
        tb = d.textbbox((0, 0), lbl, font=f_lbl)
        d.text((x0 + (CW - (tb[2] - tb[0])) // 2, y0 + CH - 37), lbl, fill=(255, 255, 255), font=f_lbl)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(out_path, quality=93, optimize=True)


def main():
    src = _find_grid_source()
    print(f"Processing Shota #101 grid from: {src}", flush=True)
    im = Image.open(src).convert("RGB")
    arr = np.asarray(im)
    rows, cols = _detect_split_lines(arr)
    print(f"  Grid size: {im.size}, rows={rows}, cols={cols}", flush=True)

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    sprites: list[Image.Image] = []
    # Measure consistent caption-bar cut height from S3 & S4 (same bottom row as S5!)
    ref_cut_h = _crop_caption_bar(arr[rows[1][0]:rows[1][1], cols[1][0]:cols[1][1], :]).shape[0]
    idx = 0
    for r0, r1 in rows:
        for c0, c1 in cols:
            if idx == 5 and (RAW_DIR / "s5_original.jpg").exists():
                print("  Using priority s5_original.jpg for Stage 5!", flush=True)
                cut = _process_s5_original(RAW_DIR / "s5_original.jpg")
            else:
                cell = arr[r0:r1, c0:c1, :]
                cell_clean = cell[:ref_cut_h, :, :] if idx == 5 else _crop_caption_bar(cell)
                cut = _chroma_key_cat(cell_clean, is_s5=(idx == 5))
            sp = _normalize_500(cut, pad_ratio=0.07)
            out_p = OUT_DIR / f"stage_{idx}.png"
            sp.save(out_p, optimize=True)
            sprites.append(sp)
            print(f"  ✓ {out_p.relative_to(ROOT)} ({out_p.stat().st_size // 1024} KB, raw_crop={cut.size})", flush=True)
            idx += 1

    _build_contact_sheet(sprites, CONTACT_OUT)
    print(f"  ✓ Contact sheet: {CONTACT_OUT.relative_to(ROOT)} ({CONTACT_OUT.stat().st_size // 1024} KB)", flush=True)


if __name__ == "__main__":
    main()
