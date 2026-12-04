"""
fetch_pokemon_official_111_120.py — Official PokéAPI HD Artwork + 10 Specialty Poké Balls (#111-#120)

Replaces the old Tumblr strip crops and eggs with:
  - S0 (0%): 10 Official Specialty Poké Balls (native 1280x1280 RGBA from Bulbagarden Archives Gen VIII official renders)
  - S1 for #116-#120: Opening/Summoning Specialty Poké Ball (cracked/tilted lid + radiant white-gold core + elemental energy rays)
  - S1..S5 Pokémon forms: 100% Official Pokémon Artwork (`sprites.other["official-artwork"]`, fallback `home`) via PokéAPI
  - Upscaled cleanly with RealESRGAN_x4plus_anime_6B (alpha-safe RGB bleed -> RRDBNet 4x -> LANCZOS 800x800 RGBA, 7% uniform padding)
  - Exports high-res verification contact sheet: previews/assets_contact_sheet_pokemon_111_120_v3.jpg
"""
from __future__ import annotations

import json
import math
import os
import tempfile
import urllib.parse
import urllib.request
from pathlib import Path

import cv2
import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont
import torch
import torch.nn as nn
import torch.nn.functional as F

ROOT = Path(__file__).resolve().parent.parent
ASSETS_DIR = ROOT / "assets"
PREVIEWS_DIR = ROOT / "previews"
CACHE_DIR = Path(tempfile.gettempdir()) / "pkm_official_cache"
MODEL_PATH = Path(tempfile.gettempdir()) / "RealESRGAN_x4plus_anime_6B.pth"
MODEL_URL = "https://github.com/xinntao/Real-ESRGAN/releases/download/v0.2.2.4/RealESRGAN_x4plus_anime_6B.pth"

UA_HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) HabitTracker2026/5.1"}


# ══════════════════════════════════════════════════════════════════════════════
# 1) PURE-PYTORCH RRDBNet (RealESRGAN_x4plus_anime_6B, 6 RRDB blocks, 4x)
# ══════════════════════════════════════════════════════════════════════════════
class ResidualDenseBlock(nn.Module):
    def __init__(self, nf: int = 64, gc: int = 32):
        super().__init__()
        self.conv1 = nn.Conv2d(nf, gc, 3, 1, 1)
        self.conv2 = nn.Conv2d(nf + gc, gc, 3, 1, 1)
        self.conv3 = nn.Conv2d(nf + 2 * gc, gc, 3, 1, 1)
        self.conv4 = nn.Conv2d(nf + 3 * gc, gc, 3, 1, 1)
        self.conv5 = nn.Conv2d(nf + 4 * gc, nf, 3, 1, 1)
        self.lrelu = nn.LeakyReLU(negative_slope=0.2, inplace=True)

    def forward(self, x):
        x1 = self.lrelu(self.conv1(x))
        x2 = self.lrelu(self.conv2(torch.cat((x, x1), 1)))
        x3 = self.lrelu(self.conv3(torch.cat((x, x1, x2), 1)))
        x4 = self.lrelu(self.conv4(torch.cat((x, x1, x2, x3), 1)))
        x5 = self.conv5(torch.cat((x, x1, x2, x3, x4), 1))
        return x5 * 0.2 + x


class RRDB(nn.Module):
    def __init__(self, nf: int = 64, gc: int = 32):
        super().__init__()
        self.rdb1 = ResidualDenseBlock(nf, gc)
        self.rdb2 = ResidualDenseBlock(nf, gc)
        self.rdb3 = ResidualDenseBlock(nf, gc)

    def forward(self, x):
        out = self.rdb1(x)
        out = self.rdb2(out)
        out = self.rdb3(out)
        return out * 0.2 + x


class RRDBNet(nn.Module):
    def __init__(self, num_in_ch: int = 3, num_out_ch: int = 3, num_feat: int = 64, num_block: int = 6, num_grow_ch: int = 32):
        super().__init__()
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


_SR_MODEL: RRDBNet | None = None


def get_sr_model() -> RRDBNet:
    global _SR_MODEL
    if _SR_MODEL is not None:
        return _SR_MODEL
    if not MODEL_PATH.exists() or MODEL_PATH.stat().st_size < 10_000_000:
        print(f"Downloading RealESRGAN_x4plus_anime_6B.pth (~17.9 MB) to {MODEL_PATH}...", flush=True)
        req = urllib.request.Request(MODEL_URL, headers=UA_HEADERS)
        with urllib.request.urlopen(req, timeout=60) as resp, open(MODEL_PATH, "wb") as f:
            f.write(resp.read())
    torch.set_num_threads(min(8, os.cpu_count() or 4))
    model = RRDBNet(num_block=6)
    ckpt = torch.load(str(MODEL_PATH), map_location="cpu", weights_only=True)
    sd = ckpt.get("params_ema", ckpt.get("params", ckpt))
    model.load_state_dict(sd, strict=True)
    model.eval()
    _SR_MODEL = model
    return model


def _bleed_rgb_into_transparent(rgba: np.ndarray, iters: int = 8) -> np.ndarray:
    """Bleed foreground edge RGB outward into transparent pixels so 4x SR has ZERO dark/white halo."""
    rgb = rgba[:, :, :3].copy()
    alpha = rgba[:, :, 3]
    known = (alpha > 20).astype(np.uint8)
    kernel = np.ones((3, 3), np.uint8)
    for _ in range(iters):
        dil_known = cv2.dilate(known, kernel, iterations=1)
        ring = (dil_known == 1) & (known == 0)
        if not np.any(ring):
            break
        # Weighted average of known neighbors using normalized box filter
        k_f = known.astype(np.float32)
        denom = cv2.blur(k_f, (3, 3))
        for c in range(3):
            num = cv2.blur(rgb[:, :, c].astype(np.float32) * k_f, (3, 3))
            vals = np.where(denom > 1e-5, num / np.maximum(denom, 1e-5), rgb[:, :, c])
            rgb[:, :, c][ring] = np.clip(vals[ring], 0, 255).astype(np.uint8)
        known = dil_known
    return rgb


@torch.no_grad()
def sr4x_rgba_tiled(im: Image.Image, tile: int = 256, pad: int = 16) -> Image.Image:
    """Run RealESRGAN_x4plus_anime_6B on tight-cropped RGBA sprite (alpha-bleed safe, zero halos)."""
    rgba = np.array(im.convert("RGBA"))
    rgb = _bleed_rgb_into_transparent(rgba, iters=10)
    alpha = rgba[:, :, 3]

    h, w = rgb.shape[:2]
    model = get_sr_model()
    out_rgb = np.zeros((h * 4, w * 4, 3), dtype=np.uint8)

    for y in range(0, h, tile):
        for x in range(0, w, tile):
            y0, x0 = max(0, y - pad), max(0, x - pad)
            y1, x1 = min(h, y + tile + pad), min(w, x + tile + pad)
            crop = rgb[y0:y1, x0:x1]
            t = torch.from_numpy(crop.astype(np.float32) / 255.0).permute(2, 0, 1).unsqueeze(0)
            pred = model(t).squeeze(0).clamp(0.0, 1.0).permute(1, 2, 0).numpy()
            pred_u8 = (pred * 255.0 + 0.5).astype(np.uint8)

            oy0 = (y - y0) * 4
            ox0 = (x - x0) * 4
            th = (min(h, y + tile) - y) * 4
            tw = (min(w, x + tile) - x) * 4
            out_rgb[y * 4 : y * 4 + th, x * 4 : x * 4 + tw] = pred_u8[oy0 : oy0 + th, ox0 : ox0 + tw]

    # Crisp anti-aliased 4x alpha (LANCZOS + mild edge sharpening)
    a_up = np.array(Image.fromarray(alpha, mode="L").resize((w * 4, h * 4), Image.Resampling.LANCZOS))
    a_up = np.where(a_up < 8, 0, a_up).astype(np.uint8)
    return Image.fromarray(np.dstack([out_rgb, a_up]), mode="RGBA")


# ══════════════════════════════════════════════════════════════════════════════
# 2) POKÉAPI & BULBAGARDEN OFFICIAL ASSET DOWNLOADERS
# ══════════════════════════════════════════════════════════════════════════════
def _http_get_json(url: str) -> dict:
    req = urllib.request.Request(url, headers=UA_HEADERS)
    with urllib.request.urlopen(req, timeout=25) as resp:
        return json.loads(resp.read().decode("utf-8"))


def _download_file(url: str, dest: Path) -> Path:
    dest.parent.mkdir(parents=True, exist_ok=True)
    if dest.exists() and dest.stat().st_size > 500:
        return dest
    req = urllib.request.Request(url, headers=UA_HEADERS)
    with urllib.request.urlopen(req, timeout=30) as resp:
        data = resp.read()
    dest.write_bytes(data)
    return dest


def fetch_specialty_ball_hd(ball_slug: str) -> tuple[Image.Image, dict]:
    """
    Fetch official HD Specialty Poké Ball PNG (>= 200px, native 1280x1280 Gen VIII official render)
    from Bulbagarden Archives (`File:{Ball}_VIII.png`), falling back to PokeAPI dream-world if needed.
    """
    ball_title = ball_slug.replace("-", " ").title()  # e.g. "Fast Ball"
    cache_png = CACHE_DIR / "balls" / f"{ball_slug}.png"
    cache_meta = CACHE_DIR / "balls" / f"{ball_slug}.json"
    if cache_png.exists() and cache_meta.exists():
        meta = json.loads(cache_meta.read_text(encoding="utf-8"))
        return Image.open(cache_png).convert("RGBA"), meta

    candidates = [
        f"File:{ball_title} VIII.png",
        f"File:{ball_title} battle 3DS.png",
        f"File:Dream {ball_title} Sprite.png",
    ]
    api = (
        "https://archives.bulbagarden.net/w/api.php?action=query&prop=imageinfo&iiprop=url|size&format=json&titles="
        + urllib.parse.quote("|".join(candidates))
    )
    data = _http_get_json(api)
    pages = list(data.get("query", {}).get("pages", {}).values())
    # Rank by candidate priority and resolution >= 200
    best = None
    for cand in candidates:
        for pg in pages:
            if pg.get("title", "").lower() == cand.lower() and "imageinfo" in pg:
                ii = pg["imageinfo"][0]
                if ii.get("width", 0) >= 200:
                    best = (cand, ii["url"], ii["width"], ii["height"], "Bulbagarden Archives Official Gen VIII Render")
                    break
        if best:
            break

    if not best:
        # Fallback to PokeAPI dream-world
        dw_url = f"https://raw.githubusercontent.com/PokeAPI/sprites/master/sprites/items/dream-world/{ball_slug}.png"
        _download_file(dw_url, cache_png)
        im = Image.open(cache_png).convert("RGBA")
        meta = {"source": "PokeAPI/sprites dream-world", "url": dw_url, "orig_w": im.width, "orig_h": im.height}
    else:
        title, url, w, h, src_name = best
        _download_file(url, cache_png)
        im = Image.open(cache_png).convert("RGBA")
        meta = {"source": f"{src_name} ({title})", "url": url, "orig_w": im.width, "orig_h": im.height}

    cache_meta.write_text(json.dumps(meta, indent=2), encoding="utf-8")
    return im, meta


def fetch_pokeapi_official(slug: str, shiny: bool = False) -> tuple[Image.Image, dict]:
    """Fetch official-artwork PNG from https://pokeapi.co/api/v2/pokemon/{slug} (fallback to home)."""
    tag = f"{slug}{'_shiny' if shiny else ''}"
    cache_png = CACHE_DIR / "pokemon" / f"{tag}.png"
    cache_meta = CACHE_DIR / "pokemon" / f"{tag}.json"
    if cache_png.exists() and cache_meta.exists():
        meta = json.loads(cache_meta.read_text(encoding="utf-8"))
        return Image.open(cache_png).convert("RGBA"), meta

    api_url = f"https://pokeapi.co/api/v2/pokemon/{slug}"
    data = _http_get_json(api_url)
    other = data.get("sprites", {}).get("other", {})
    key = "front_shiny" if shiny else "front_default"

    oa = other.get("official-artwork", {})
    hm = other.get("home", {})
    img_url = oa.get(key) or hm.get(key) or oa.get("front_default") or hm.get("front_default")
    src_kind = "official-artwork" if img_url == oa.get(key) else ("home" if img_url == hm.get(key) else "official-artwork-default")
    if not img_url:
        raise RuntimeError(f"No official-artwork or home sprite found for {slug} (shiny={shiny})")

    _download_file(img_url, cache_png)
    im = Image.open(cache_png).convert("RGBA")
    meta = {"slug": slug, "shiny": shiny, "source": f"PokéAPI {src_kind}", "url": img_url, "orig_w": im.width, "orig_h": im.height}
    cache_meta.write_text(json.dumps(meta, indent=2), encoding="utf-8")
    return im, meta


# ══════════════════════════════════════════════════════════════════════════════
# 3) IMAGE NORMALIZATION, OPENING POKE BALL S1 & ELEMENTAL AURA S5
# ══════════════════════════════════════════════════════════════════════════════
def tight_crop_rgba(im: Image.Image, pad_px: int = 8) -> Image.Image:
    arr = np.array(im.convert("RGBA"))
    ys, xs = np.where(arr[:, :, 3] > 10)
    if len(xs) == 0:
        return im.convert("RGBA")
    y0, y1 = max(0, int(ys.min()) - pad_px), min(arr.shape[0], int(ys.max()) + 1 + pad_px)
    x0, x1 = max(0, int(xs.min()) - pad_px), min(arr.shape[1], int(xs.max()) + 1 + pad_px)
    return im.crop((x0, y0, x1, y1))


def fit_on_800(im: Image.Image, pad_frac: float = 0.075, dark_rim: bool = False) -> Image.Image:
    """Place tight-cropped RGBA artwork centered on 800x800 RGBA with uniform 6-8% padding."""
    cropped = tight_crop_rgba(im, pad_px=4)
    target = int(800 * (1.0 - 2.0 * pad_frac))
    scale = min(target / max(1, cropped.width), target / max(1, cropped.height))
    nw = max(1, int(round(cropped.width * scale)))
    nh = max(1, int(round(cropped.height * scale)))
    resized = cropped.resize((nw, nh), Image.Resampling.LANCZOS)

    canvas = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    ox = (800 - nw) // 2
    oy = (800 - nh) // 2

    # Optional subtle luminous rim behind #115 Gengar dark forms so they glow nicely on Dark Mode
    if dark_rim:
        a = resized.split()[3]
        glow = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
        g_alpha = Image.new("L", (800, 800), 0)
        g_alpha.paste(a, (ox, oy))
        g_alpha = g_alpha.filter(ImageFilter.MaxFilter(11)).filter(ImageFilter.GaussianBlur(radius=14))
        g_arr = np.array(g_alpha, dtype=np.float32) * 0.48
        g_rgba = np.zeros((800, 800, 4), dtype=np.uint8)
        g_rgba[:, :, 0] = 192
        g_rgba[:, :, 1] = 132
        g_rgba[:, :, 2] = 252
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


def make_summoning_ball_s1(ball_hd: Image.Image, inner_rgb: tuple, outer_rgb: tuple, kind: str) -> Image.Image:
    """
    Create Stage S1 (Opening / Summoning Poké Ball) for #116-#120 from the exact official HD ball:
    - Splits the HD Poké Ball cleanly across its middle equator band
    - Gently lifts & tilts the upper lid open (~9 deg) so the Poké Ball silhouette remains 100% recognizable
    - Radiates a luminous white-gold summoning core + themed elemental rays & sparkles out from the seam!
    """
    cropped = tight_crop_rgba(ball_hd, pad_px=4)
    # Resize ball to ~560px so there is generous room for the lifted lid & summoning rays inside 800x800
    bsize = 540
    scale = min(bsize / cropped.width, bsize / cropped.height)
    bw, bh = int(round(cropped.width * scale)), int(round(cropped.height * scale))
    b = cropped.resize((bw, bh), Image.Resampling.LANCZOS)

    mid = int(bh * 0.495)
    top_half = b.crop((0, 0, bw, mid))
    bot_half = b.crop((0, mid, bw, bh))

    canvas = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    cx, cy = 400, 415

    # 1) Soft radiant outer aura behind the ball
    aura = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    ad = ImageDraw.Draw(aura)
    ad.ellipse([cx - 340, cy - 340, cx + 340, cy + 340], fill=(*outer_rgb, 68))
    ad.ellipse([cx - 255, cy - 255, cx + 255, cy + 255], fill=(*inner_rgb, 110))
    ad.ellipse([cx - 175, cy - 175, cx + 175, cy + 175], fill=(255, 253, 235, 165))
    aura = aura.filter(ImageFilter.GaussianBlur(radius=38))
    canvas = Image.alpha_composite(canvas, aura)

    # 2) Elemental summoning light beams fanning out from the equatorial seam!
    rays = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    rd = ImageDraw.Draw(rays)
    beam_angles = [-155, -130, -108, -82, -55, -28, -10, 14, 168]
    for idx, deg in enumerate(beam_angles):
        ang = math.radians(deg)
        length = 345 if idx % 2 == 0 else 285
        spread = 0.085 if idx % 2 == 0 else 0.055
        col = (255, 252, 224, 175) if idx % 2 == 0 else (*outer_rgb, 135)
        pts = [
            (cx, cy - 10),
            (cx + math.cos(ang - spread) * length, cy - 10 + math.sin(ang - spread) * length),
            (cx + math.cos(ang + spread) * length, cy - 10 + math.sin(ang + spread) * length),
        ]
        rd.polygon(pts, fill=col)
    rays = rays.filter(ImageFilter.GaussianBlur(radius=9))
    canvas = Image.alpha_composite(canvas, rays)

    # 3) Bottom half of official Poké Ball (slightly shifted down +16px)
    bx0 = cx - bw // 2
    by0 = cy - bh // 2
    canvas.alpha_composite(bot_half, (bx0, by0 + mid + 18))

    # 4) Brilliant white-gold energy core inside the open seam!
    seam = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    sd = ImageDraw.Draw(seam)
    sd.ellipse([cx - int(bw * 0.48), cy - 42, cx + int(bw * 0.48), cy + 56], fill=(*inner_rgb, 215))
    sd.ellipse([cx - int(bw * 0.42), cy - 28, cx + int(bw * 0.42), cy + 40], fill=(255, 254, 232, 245))
    seam = seam.filter(ImageFilter.GaussianBlur(radius=14))
    canvas = Image.alpha_composite(canvas, seam)

    # 5) Upper lid lifted up (-24px) & tilted gently open (+9 deg around right hinge)
    lid_canvas = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    lid_canvas.alpha_composite(top_half, (bx0, by0 - 22))
    lid_rot = lid_canvas.rotate(9.5, resample=Image.Resampling.BICUBIC, center=(bx0 + int(bw * 0.85), cy - 6))
    canvas = Image.alpha_composite(canvas, lid_rot)

    # 6) Crisp foreground seam gleam + energy sparkles rising out of the opening!
    fg = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    fd = ImageDraw.Draw(fg)
    fd.line([(cx - int(bw * 0.44), cy + 8), (cx + int(bw * 0.40), cy - 18)], fill=(255, 255, 255, 225), width=14)
    fg = fg.filter(ImageFilter.GaussianBlur(radius=6))
    canvas = Image.alpha_composite(canvas, fg)

    sp = Image.new("RGBA", (800, 800), (0, 0, 0, 0))
    spd = ImageDraw.Draw(sp)
    spark_coords = [
        (210, 290, 26, (255, 254, 230, 245)),
        (585, 245, 22, (*outer_rgb, 240)),
        (320, 145, 20, (*inner_rgb, 245)),
        (485, 165, 28, (255, 254, 230, 245)),
        (165, 420, 18, (*outer_rgb, 235)),
        (635, 390, 19, (*inner_rgb, 235)),
        (395, 405, 32, (255, 255, 255, 245)),
    ]
    for sx, sy, sr, scol in spark_coords:
        _draw_sparkle(spd, sx, sy, sr, scol)
    # Extra bubbles for fairy/lagoon
    if kind in ("fairy", "lagoon"):
        for bx, by, br in ((230, 210, 22), (560, 195, 18), (620, 320, 15), (185, 345, 16)):
            spd.ellipse([bx - br, by - br, bx + br, by + br], fill=(*inner_rgb, 145), outline=(255, 255, 255, 235), width=4)
    canvas = Image.alpha_composite(canvas, sp)
    return canvas


def add_s5_elemental_aura(sprite_800: Image.Image, inner_rgb: tuple, outer_rgb: tuple, kind: str) -> Image.Image:
    """Composite a clean, vivid elemental celebration aura BEHIND the 800x800 S5 official Pokémon artwork."""
    S = 800
    bg = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    dr = ImageDraw.Draw(bg)
    cx, cy = 400, 405

    # Soft multi-layer radial glow
    alpha_o = 105 if kind != "ghost" else 140
    alpha_i = 155 if kind != "ghost" else 175
    dr.ellipse([cx - 355, cy - 355, cx + 355, cy + 355], fill=(*outer_rgb, alpha_o))
    dr.ellipse([cx - 265, cy - 265, cx + 265, cy + 265], fill=(*inner_rgb, alpha_i))
    bg = bg.filter(ImageFilter.GaussianBlur(radius=42))

    # Special Blissey (#117) luminous healing halo & delicate angel wings behind Blissey!
    if kind == "heal":
        wings = Image.new("RGBA", (S, S), (0, 0, 0, 0))
        wd = ImageDraw.Draw(wings)
        # Radiant golden-pink double healing ring
        wd.ellipse([105, 105, 695, 695], outline=(*outer_rgb, 195), width=10)
        wd.ellipse([130, 130, 670, 670], outline=(254, 240, 138, 220), width=6)
        # Delicate stylized luminous wings fanning out left & right
        for side in (-1, 1):
            for k, (ang_deg, length, w_f) in enumerate(((26, 330, 48), (12, 355, 44), (-4, 330, 40), (-20, 290, 34))):
                a = math.radians(ang_deg)
                x0 = cx + side * 120
                y0 = cy - 10 + k * 24
                x1 = cx + side * (120 + math.cos(a) * length * 0.72)
                y1 = y0 - math.sin(a) * length * 0.72
                pts = [
                    (x0, y0),
                    (x0 + side * length * 0.45, y0 - w_f * 0.9 - k * 8),
                    (x1 + side * 45, y1 - 12),
                    (x0 + side * length * 0.55, y0 + w_f * 0.55),
                ]
                wd.polygon(pts, fill=(255, 250, 245, 215), outline=(*outer_rgb, 195))
        wings = wings.filter(ImageFilter.GaussianBlur(radius=2))
        bg = Image.alpha_composite(bg, wings)

    # Crisp elemental accent ring & particles around perimeter
    dec = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    dd = ImageDraw.Draw(dec)
    ring_a = 185 if kind != "ghost" else 225
    dd.ellipse([90, 90, 710, 710], outline=(*outer_rgb, ring_a), width=8)
    dd.ellipse([112, 112, 688, 688], outline=(*inner_rgb, 165), width=4)

    for k in range(10):
        ang = k * (2 * math.pi / 10.0) - 0.25
        rad = 330 if k % 2 == 0 else 305
        px = cx + math.cos(ang) * rad
        py = cy + math.sin(ang) * rad
        col = (255, 253, 232, 235) if k % 2 == 0 else (*outer_rgb, 235)
        if kind in ("fairy", "water", "lagoon") and k % 2 == 1:
            r_b = 18
            dd.ellipse([px - r_b, py - r_b, px + r_b, py + r_b], fill=(*inner_rgb, 150), outline=(255, 255, 255, 235), width=4)
        else:
            _draw_sparkle(dd, px, py, 22 if k % 2 == 0 else 16, col)

    bg = Image.alpha_composite(bg, dec)
    # Composite official Pokémon sprite ON TOP (100% crisp & unobstructed!)
    return Image.alpha_composite(bg, sprite_800)


# ══════════════════════════════════════════════════════════════════════════════
# 4) EXACT 10-THEME OFFICIAL EVOLUTION MAPPING (#111-#120)
# ══════════════════════════════════════════════════════════════════════════════
POKEMON_OFFICIAL_SPECS = [
    {
        "num": 111, "slug": "pkm_pikachu", "label": "#111 Pikachu Electric Pokédex",
        "ball": "fast-ball", "ball_name": "Fast Ball",
        "aura_inner": (254, 240, 138), "aura_outer": (245, 158, 11), "kind": "electric", "dark": False,
        "stages": [
            ("ball", "fast-ball", False),
            ("poke", "pichu", False),
            ("poke", "pikachu", False),
            ("poke", "raichu", False),
            ("poke", "raichu-alola", False),
            ("poke", "pikachu-gmax", False),
        ],
    },
    {
        "num": 112, "slug": "pkm_charmander", "label": "#112 Charmander Volcano Forge",
        "ball": "repeat-ball", "ball_name": "Repeat Ball",
        "aura_inner": (253, 186, 116), "aura_outer": (220, 38, 38), "kind": "fire", "dark": False,
        "stages": [
            ("ball", "repeat-ball", False),
            ("poke", "charmander", False),
            ("poke", "charmeleon", False),
            ("poke", "charizard", False),
            ("poke", "charizard-mega-x", False),
            ("poke", "charizard-gmax", False),
        ],
    },
    {
        "num": 113, "slug": "pkm_bulbasaur", "label": "#113 Bulbasaur Botanical Dex",
        "ball": "friend-ball", "ball_name": "Friend Ball",
        "aura_inner": (167, 243, 208), "aura_outer": (22, 163, 74), "kind": "grass", "dark": False,
        "stages": [
            ("ball", "friend-ball", False),
            ("poke", "bulbasaur", False),
            ("poke", "ivysaur", False),
            ("poke", "venusaur", False),
            ("poke", "venusaur-mega", False),
            ("poke", "venusaur-gmax", False),
        ],
    },
    {
        "num": 114, "slug": "pkm_squirtle", "label": "#114 Squirtle Hydro Tide",
        "ball": "dive-ball", "ball_name": "Dive Ball",
        "aura_inner": (186, 230, 253), "aura_outer": (2, 132, 199), "kind": "water", "dark": False,
        "stages": [
            ("ball", "dive-ball", False),
            ("poke", "squirtle", False),
            ("poke", "wartortle", False),
            ("poke", "blastoise", False),
            ("poke", "blastoise-mega", False),
            ("poke", "blastoise-gmax", False),
        ],
    },
    {
        "num": 115, "slug": "pkm_gengar", "label": "#115 Gengar Shadow Night (Dark)",
        "ball": "master-ball", "ball_name": "Master Ball",
        "aura_inner": (216, 180, 254), "aura_outer": (168, 85, 247), "kind": "ghost", "dark": True,
        "stages": [
            ("ball", "master-ball", False),
            ("poke", "gastly", False),
            ("poke", "haunter", False),
            ("poke", "gengar", False),
            ("poke", "gengar-mega", False),
            ("poke", "gengar-gmax", False),
        ],
    },
    {
        "num": 116, "slug": "pkm_azumarill", "label": "#116 Azumarill Bubble Fairy",
        "ball": "love-ball", "ball_name": "Love Ball",
        "aura_inner": (251, 207, 232), "aura_outer": (244, 114, 182), "kind": "fairy", "dark": False,
        "stages": [
            ("ball", "love-ball", False),
            ("ball_open", "love-ball", False),
            ("poke", "azurill", False),
            ("poke", "marill", False),
            ("poke", "azumarill", False),
            ("poke", "azumarill", True),  # front_shiny lemon-yellow!
        ],
    },
    {
        "num": 117, "slug": "pkm_blissey", "label": "#117 Blissey Center Wellness",
        "ball": "heal-ball", "ball_name": "Heal Ball",
        "aura_inner": (254, 243, 199), "aura_outer": (244, 114, 182), "kind": "heal", "dark": False,
        "stages": [
            ("ball", "heal-ball", False),
            ("ball_open", "heal-ball", False),
            ("poke", "happiny", False),
            ("poke", "chansey", False),
            ("poke", "blissey", False),
            ("poke", "blissey", False),  # + healing halo & luminous angel wings!
        ],
    },
    {
        "num": 118, "slug": "pkm_aggron", "label": "#118 Aggron Steel Blueprint",
        "ball": "heavy-ball", "ball_name": "Heavy Ball",
        "aura_inner": (226, 232, 240), "aura_outer": (56, 189, 248), "kind": "steel", "dark": False,
        "stages": [
            ("ball", "heavy-ball", False),
            ("ball_open", "heavy-ball", False),
            ("poke", "aron", False),
            ("poke", "lairon", False),
            ("poke", "aggron", False),
            ("poke", "aggron-mega", False),
        ],
    },
    {
        "num": 119, "slug": "pkm_swampert", "label": "#119 Swampert Hoenn Lagoon",
        "ball": "lure-ball", "ball_name": "Lure Ball",
        "aura_inner": (125, 211, 252), "aura_outer": (249, 115, 22), "kind": "lagoon", "dark": False,
        "stages": [
            ("ball", "lure-ball", False),
            ("ball_open", "lure-ball", False),
            ("poke", "mudkip", False),
            ("poke", "marshtomp", False),
            ("poke", "swampert", False),
            ("poke", "swampert-mega", False),
        ],
    },
    {
        "num": 120, "slug": "pkm_serperior", "label": "#120 Serperior Unova Royalty",
        "ball": "luxury-ball", "ball_name": "Luxury Ball",
        "aura_inner": (167, 243, 208), "aura_outer": (217, 119, 6), "kind": "royal", "dark": False,
        "stages": [
            ("ball", "luxury-ball", False),
            ("ball_open", "luxury-ball", False),
            ("poke", "snivy", False),
            ("poke", "servine", False),
            ("poke", "serperior", False),
            ("poke", "serperior", True),  # front_shiny deep emerald!
        ],
    },
]


def _sharpness(im: Image.Image) -> float:
    g = np.array(im.convert("L"), dtype=np.float32)
    return float(cv2.Laplacian(g, cv2.CV_32F).var())


def build_contact_sheet_v3(report_rows: list[dict]) -> Path:
    """Render high-res verification contact sheet (10 rows x 6 stages, 230x230px per tile)."""
    PREVIEWS_DIR.mkdir(parents=True, exist_ok=True)
    tile = 230
    label_w = 290
    pad = 12
    hdr_h = 74
    ftr_h = 44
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

    # Header bar
    dr.rectangle([0, 0, W, hdr_h], fill=(20, 24, 42))
    dr.text((18, 12), "POKÉMON v5.1 OFFICIAL HD — POKÉAPI OFFICIAL ARTWORK + 10 SPECIALTY POKÉ BALLS (v3)", fill=(255, 247, 214), font=f_h1)
    col_hdrs = ["S0 (0% Poké Ball)", "S1 (1-24%)", "S2 (25-49%)", "S3 (50-74%)", "S4 (75-99%)", "S5 (100% MAX + Aura)"]
    for c, ch in enumerate(col_hdrs):
        cx = label_w + pad + c * (tile + pad) + 12
        dr.text((cx, 48), ch, fill=(186, 230, 253), font=f_col)

    for r, row in enumerate(report_rows):
        y = hdr_h + pad + r * (tile + pad)
        is_dark = row["dark"]
        # Row label box
        dr.rounded_rectangle([10, y, label_w - 6, y + tile], radius=10, fill=(255, 255, 255), outline=(203, 213, 225), width=2)
        dr.text((22, y + 18), row["label"], fill=(15, 23, 42), font=f_row)
        dr.text((22, y + 44), f"S0 Ball: {row['ball_name']} ({row['ball_dim']})", fill=(3, 105, 161), font=f_sub)
        dr.text((22, y + 66), f"Pokémon orig: {row['min_poke_dim']}–{row['max_poke_dim']}px", fill=(21, 128, 61), font=f_sub)
        dr.text((22, y + 88), f"Upscale: RealESRGAN_x4plus_anime_6B", fill=(71, 85, 105), font=f_sub)
        dr.text((22, y + 110), f"Avg sharpness: {row['avg_sharp']:.0f}", fill=(100, 116, 139), font=f_sub)
        dr.text((22, y + 136), "Forms S1→S5:", fill=(51, 65, 85), font=f_sub)
        forms_str = " → ".join(row["stage_tags"][1:])
        # Wrap forms_str cleanly
        if len(forms_str) > 36:
            p1 = " → ".join(row["stage_tags"][1:4])
            p2 = "→ " + " → ".join(row["stage_tags"][4:])
            dr.text((22, y + 156), p1, fill=(71, 85, 105), font=f_sub)
            dr.text((22, y + 174), p2, fill=(71, 85, 105), font=f_sub)
        else:
            dr.text((22, y + 156), forms_str, fill=(71, 85, 105), font=f_sub)

        for c in range(6):
            x = label_w + pad + c * (tile + pad)
            bg_c = (21, 18, 38) if is_dark else (255, 255, 255)
            ol_c = (139, 92, 246) if is_dark else (203, 213, 225)
            dr.rounded_rectangle([x, y, x + tile, y + tile], radius=10, fill=bg_c, outline=ol_c, width=2)
            sp = Image.open(ASSETS_DIR / row["slug"] / f"stage_{c}.png").convert("RGBA").resize((tile - 16, tile - 16), Image.Resampling.LANCZOS)
            tile_im = Image.new("RGBA", (tile, tile), (*bg_c, 255))
            tile_im.alpha_composite(sp, (8, 8))
            sheet.paste(tile_im.convert("RGB"), (x + 2, y + 2))
            # Tiny caption at bottom of tile
            cap_col = (216, 180, 254) if is_dark else (100, 116, 139)
            dr.text((x + 8, y + tile - 18), row["tile_caps"][c], fill=cap_col, font=f_sub)

    dr.text(
        (18, H - 28),
        "Artwork: Official Pokémon Artwork & Specialty Poké Balls via PokéAPI (pokeapi.co / PokeAPI/sprites) & Bulbagarden Gen VIII • Fan-made phi thương mại (Pokémon © Nintendo / Creatures Inc. / GAME FREAK)",
        fill=(71, 85, 105),
        font=f_sub,
    )
    out_jpg = PREVIEWS_DIR / "assets_contact_sheet_pokemon_111_120_v3.jpg"
    sheet.save(out_jpg, quality=93, optimize=True)
    return out_jpg


def main():
    sr_cache = CACHE_DIR / "sr_poke"
    sr_cache.mkdir(parents=True, exist_ok=True)
    report_rows = []
    manifest = {"balls": {}, "pokemon": {}}

    for spec in POKEMON_OFFICIAL_SPECS:
        slug = spec["slug"]
        out_dir = ASSETS_DIR / slug
        out_dir.mkdir(parents=True, exist_ok=True)

        ball_im, ball_meta = fetch_specialty_ball_hd(spec["ball"])
        manifest["balls"][spec["ball"]] = ball_meta
        # If ball is < 800px, upscale with RealESRGAN; if already >= 800px (1280x1280 Gen VIII!), LANCZOS directly for maximum crispness!
        if min(ball_im.width, ball_im.height) < 800:
            ball_sr = sr4x_rgba_tiled(tight_crop_rgba(ball_im, pad_px=4))
        else:
            ball_sr = ball_im

        sharps = []
        poke_dims = []
        stage_tags = []
        tile_caps = []

        for st_idx, (kind_s, target, shiny) in enumerate(spec["stages"]):
            if kind_s == "ball":
                im800 = fit_on_800(ball_sr, pad_frac=0.11, dark_rim=spec["dark"])
                stage_tags.append(spec["ball_name"])
                tile_caps.append(f"{spec['ball_name']} ({ball_meta['orig_w']}px)")
            elif kind_s == "ball_open":
                im800 = make_summoning_ball_s1(ball_sr, spec["aura_inner"], spec["aura_outer"], spec["kind"])
                stage_tags.append("Summon!")
                tile_caps.append(f"{spec['ball_name']} Open")
            else:
                pk_raw, pk_meta = fetch_pokeapi_official(target, shiny=shiny)
                key_tag = f"{target}{'_shiny' if shiny else ''}"
                manifest["pokemon"][key_tag] = pk_meta
                poke_dims.append(min(pk_raw.width, pk_raw.height))

                sr_file = sr_cache / f"{key_tag}_sr.png"
                if sr_file.exists():
                    pk_sr = Image.open(sr_file).convert("RGBA")
                else:
                    pk_tight = tight_crop_rgba(pk_raw, pad_px=6)
                    pk_sr = sr4x_rgba_tiled(pk_tight, tile=256, pad=16)
                    pk_sr.save(sr_file)

                pad_f = 0.085 if st_idx == 5 else 0.070
                im800 = fit_on_800(pk_sr, pad_frac=pad_f, dark_rim=spec["dark"])
                if st_idx == 5:
                    im800 = add_s5_elemental_aura(im800, spec["aura_inner"], spec["aura_outer"], spec["kind"])

                short_lbl = target.replace("-mega-x", " Mega-X").replace("-mega", " Mega").replace("-gmax", " G-Max").replace("-alola", " Alola").title()
                if shiny:
                    short_lbl += " Shiny"
                stage_tags.append(short_lbl)
                tile_caps.append(f"{short_lbl} ({pk_meta['orig_w']}px)")

            im800.save(out_dir / f"stage_{st_idx}.png", optimize=True)
            sharps.append(_sharpness(im800))

        row_info = {
            "num": spec["num"],
            "slug": slug,
            "label": spec["label"],
            "ball_name": spec["ball_name"],
            "ball_dim": f"{ball_meta['orig_w']}x{ball_meta['orig_h']}",
            "min_poke_dim": min(poke_dims),
            "max_poke_dim": max(poke_dims),
            "avg_sharp": sum(sharps) / len(sharps),
            "dark": spec["dark"],
            "stage_tags": stage_tags,
            "tile_caps": tile_caps,
        }
        report_rows.append(row_info)
        print(
            f"  ✓ #{spec['num']} {slug:14s} | Ball={row_info['ball_dim']:9s} | "
            f"Poké={row_info['min_poke_dim']}..{row_info['max_poke_dim']}px | "
            f"sharp={[int(s) for s in sharps]}",
            flush=True,
        )

    sheet_path = build_contact_sheet_v3(report_rows)
    (CACHE_DIR / "manifest_v3.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
    print(f"\n✓ Saved v3 Contact Sheet: {sheet_path} ({sheet_path.stat().st_size:,} B)", flush=True)
    print("ALL 60 OFFICIAL POKÉAPI HD SPRITES + 10 SPECIALTY POKÉ BALLS READY FOR VISUAL INSPECTION!", flush=True)


if __name__ == "__main__":
    main()
