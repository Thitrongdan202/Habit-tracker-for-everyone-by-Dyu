"""
prep_v2_audio_and_art.py — Synthesize genuine cozy Focus audio loop (`cozy_focus_loop.wav`),
fetch Lucide media icons (`skip-back`, `skip-forward`), and generate rounded-corner editorial cards
+ smooth pastel linear gradient bars for Version 2 Editorial Focus Studio (#121-#130).
"""
from __future__ import annotations

import argparse
import math
import struct
import sys
import urllib.request
import wave
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter

V2_DIR = Path(__file__).resolve().parent
ROOT = V2_DIR.parent.parent
sys.path.insert(0, str(V2_DIR))

from editorial_tokens import EDITORIAL_ANIMALS, EditorialAnimal, verify_editorial_contrast, blend_hex
from svg_rasterizer import render_lucide_svg

ASSETS_ED = ROOT / "assets" / "editorial_animals_121_130"
SVG_DIR = V2_DIR / "lucide_svg"
ICONS_DIR = V2_DIR / "rendered_icons"
CARDS_DIR = V2_DIR / "rendered_cards"
AUDIO_DIR = ROOT / "templates_v2" / "audio"

LUCIDE_RAW = "https://raw.githubusercontent.com/lucide-icons/lucide/main/icons/{name}.svg"
EXTRA_ICONS = ["skip-back", "skip-forward", "play", "pause", "rotate-ccw", "folder-open", "music", "sparkles", "clock", "maximize-2", "book-open", "check", "target", "layout-grid", "volume-2"]


def _hex_rgb(h: str) -> tuple[int, int, int]:
    s = h.lstrip("#")
    return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)


def synthesize_cozy_focus_loop(out_wav: Path) -> Path:
    """Synthesize a genuinely soothing Ambient Rhodes / Music-Box chord loop:
    Cmaj7 -> Am7 -> Fmaj7 -> G6 (~64 BPM, 11.2s seamless circular loop, 22050Hz 16-bit mono, ~494 KB).
    Zero harsh beeps — warm electric-piano harmonics + delicate celesta arpeggio + circular reverb wrap.
    """
    out_wav.parent.mkdir(parents=True, exist_ok=True)
    sr = 22050
    chord_dur = 2.8  # 4 chords * 2.8s = 11.2s -> ~493.9 KB (inside 350-500 KB target!)
    total_dur = chord_dur * 4.0
    n_samples = int(round(sr * total_dur))
    buf = [0.0] * n_samples

    # 4 dreamy major-7 / 6 voicings (Hz): (bass, chord_tones, gentle_arpeggio_notes)
    # Cmaj7 (C3, E4, G4, B4, D5) -> Am7 (A2, E4, G4, C5, E5) -> Fmaj7 (F2, C4, E4, A4, C5) -> G6 (G2, D4, E4, B4, D5)
    chords = [
        (130.81, (261.63, 329.63, 392.00, 493.88), (523.25, 659.25, 783.99, 987.77, 783.99)),  # Cmaj7
        (110.00, (220.00, 329.63, 392.00, 523.25), (659.25, 523.25, 783.99, 659.25, 587.33)),  # Am7
        ( 87.31, (261.63, 329.63, 440.00, 523.25), (523.25, 659.25, 880.00, 783.99, 659.25)),  # Fmaj7
        ( 98.00, (246.94, 293.66, 329.63, 493.88), (587.33, 659.25, 783.99, 659.25, 587.33)),  # G6
    ]

    def add_rhodes(t_start: float, freq: float, dur: float, amp: float):
        i0 = int(t_start * sr)
        length = int(dur * sr)
        w = 2.0 * math.pi * freq
        for k in range(length):
            t = k / sr
            # Soft felt attack (22ms) + warm Rhodes exponential decay + subtle slow tremolo
            att = min(1.0, t / 0.022)
            env = att * math.exp(-t * 1.15) * (1.0 - max(0.0, (t - (dur - 0.25)) / 0.25))
            if env <= 1e-5:
                continue
            trem = 1.0 + 0.045 * math.sin(2.0 * math.pi * 3.1 * t)
            # Warm electric piano: rich fundamental + gentle 2nd harmonic + tiny tine bell on attack
            bell = math.exp(-t * 9.0) * 0.14 * math.sin(3.0 * w * t)
            val = (
                0.78 * math.sin(w * t)
                + 0.19 * math.sin(2.0 * w * t) * math.exp(-t * 1.6)
                + bell
            ) * env * trem * amp
            buf[(i0 + k) % n_samples] += val

    def add_musicbox(t_start: float, freq: float, dur: float, amp: float):
        i0 = int(t_start * sr)
        length = int(dur * sr)
        w = 2.0 * math.pi * freq
        for k in range(length):
            t = k / sr
            att = min(1.0, t / 0.010)
            env = att * math.exp(-t * 2.3)
            if env <= 1e-5:
                continue
            val = (
                0.85 * math.sin(w * t)
                + 0.12 * math.sin(2.0 * w * t) * math.exp(-t * 3.5)
                + 0.03 * math.sin(4.0 * w * t) * math.exp(-t * 7.0)
            ) * env * amp
            buf[(i0 + k) % n_samples] += val

    def add_warm_pad(t_start: float, freq: float, dur: float, amp: float):
        i0 = int(t_start * sr)
        length = int(dur * sr)
        w = 2.0 * math.pi * freq
        for k in range(length):
            t = k / sr
            # Smooth raised-cosine swell envelope
            u = t / dur
            env = math.sin(math.pi * u) ** 1.25
            val = (0.82 * math.sin(w * t) + 0.18 * math.sin(2.0 * w * t)) * env * amp
            buf[(i0 + k) % n_samples] += val

    for ci, (bass, tones, arp) in enumerate(chords):
        t0 = ci * chord_dur
        # Warm breathing bass pad spanning slightly across chord boundary for lush glue
        add_warm_pad(t0, bass, chord_dur + 0.45, 0.22)
        add_warm_pad(t0, bass * 2.0, chord_dur + 0.35, 0.10)
        # Gently rolled Rhodes chord (35ms arpeggio roll like human fingers)
        for ti, f in enumerate(tones):
            add_rhodes(t0 + ti * 0.038, f, chord_dur + 0.55, 0.155)
        # Soft mid-bar ghost chord pulse at beat 3
        add_rhodes(t0 + 1.40, tones[1], 1.5, 0.075)
        add_rhodes(t0 + 1.44, tones[3], 1.5, 0.070)
        # Delicate music-box melody droplets spaced lazily across the 2.8s bar
        arp_offsets = (0.35, 0.90, 1.45, 1.95, 2.38)
        for off, nf in zip(arp_offsets, arp):
            add_musicbox(t0 + off, nf, 1.35, 0.072)

    # Subtle circular multi-tap studio reverb (wraps seamlessly around loop boundary!)
    taps = ((int(0.11 * sr), 0.22), (int(0.23 * sr), 0.15), (int(0.37 * sr), 0.10))
    wet = list(buf)
    for delay, gain in taps:
        for i in range(n_samples):
            wet[i] += buf[(i - delay) % n_samples] * gain

    # Gentle 1-pole low-pass warmth filter (~4.5 kHz rolloff) to keep audio velvety & cozy
    alpha = 0.58
    prev = wet[-1]
    for i in range(n_samples):
        prev = prev + alpha * (wet[i] - prev)
        wet[i] = prev

    # Normalize cleanly to warm -3.5 dB peak (0.68) with zero clipping
    peak = max(abs(x) for x in wet) or 1.0
    scale = (0.68 * 32767.0) / peak
    pcm = bytearray()
    for x in wet:
        s16 = max(-32767, min(32767, int(round(x * scale))))
        pcm.extend(struct.pack("<h", s16))

    with wave.open(str(out_wav), "wb") as wf:
        wf.setnchannels(1)
        wf.setsampwidth(2)
        wf.setframerate(sr)
        wf.writeframes(bytes(pcm))

    print(f"  ✓ Synthesized chill audio: {out_wav} ({out_wav.stat().st_size:,} B, {total_dur:.1f}s @ {sr}Hz mono 16-bit)", flush=True)
    return out_wav


def ensure_extra_lucide_svgs():
    SVG_DIR.mkdir(parents=True, exist_ok=True)
    for ic in ("skip-back", "skip-forward"):
        dst = SVG_DIR / f"{ic}.svg"
        if dst.exists() and dst.stat().st_size > 40:
            continue
        url = LUCIDE_RAW.format(name=ic)
        req = urllib.request.Request(url, headers={"User-Agent": "HabitStudioV2/1.0"})
        with urllib.request.urlopen(req, timeout=20) as resp:
            dst.write_text(resp.read().decode("utf-8"), encoding="utf-8")
        print(f"  ✓ Downloaded Lucide icon: {ic}.svg", flush=True)


def render_icons_for(a: EditorialAnimal):
    out_d = ICONS_DIR / a.folder
    out_d.mkdir(parents=True, exist_ok=True)
    variants = {
        "primary": a.primary_dark,
        "secondary": a.secondary_dark,
        "ink": a.ink,
        "white": "#FFFFFF",
    }
    for ic in EXTRA_ICONS:
        svg_p = SVG_DIR / f"{ic}.svg"
        if not svg_p.exists():
            continue
        for vname, col in variants.items():
            render_lucide_svg(svg_p, col, size=72, stroke_width=1.9).save(out_d / f"{ic}_{vname}.png", optimize=True)


def _rounded_card_png(src_img: Image.Image, target_size: tuple[int, int], radius: int, border_hex: str | None = None) -> Image.Image:
    """Center-crop to target aspect ratio and bake crisp 2x supersampled anti-aliased rounded corners."""
    tw, th = target_size
    sw, sh = src_img.size
    src_ratio = sw / sh
    tgt_ratio = tw / th
    if src_ratio > tgt_ratio:
        nw = int(round(sh * tgt_ratio))
        x0 = (sw - nw) // 2
        cropped = src_img.crop((x0, 0, x0 + nw, sh))
    else:
        nh = int(round(sw / tgt_ratio))
        y0 = (sh - nh) // 2
        cropped = src_img.crop((0, y0, sw, y0 + nh))
    base = cropped.convert("RGBA").resize((tw, th), Image.Resampling.LANCZOS)

    # 2x supersampled rounded mask
    mask_hi = Image.new("L", (tw * 2, th * 2), 0)
    md = ImageDraw.Draw(mask_hi)
    md.rounded_rectangle([0, 0, tw * 2 - 1, th * 2 - 1], radius=radius * 2, fill=255)
    mask = mask_hi.resize((tw, th), Image.Resampling.LANCZOS)

    out = Image.new("RGBA", (tw, th), (0, 0, 0, 0))
    out.paste(base, (0, 0), mask)

    if border_hex:
        r, g, b = _hex_rgb(border_hex)
        ov_hi = Image.new("RGBA", (tw * 2, th * 2), (0, 0, 0, 0))
        od = ImageDraw.Draw(ov_hi)
        od.rounded_rectangle([2, 2, tw * 2 - 3, th * 2 - 3], radius=radius * 2, outline=(r, g, b, 220), width=4)
        out = Image.alpha_composite(out, ov_hi.resize((tw, th), Image.Resampling.LANCZOS))
    return out


def _linear_gradient_bar(size: tuple[int, int], c1_hex: str, c2_hex: str, radius: int = 16) -> Image.Image:
    w, h = size
    r1, g1, b1 = _hex_rgb(c1_hex)
    r2, g2, b2 = _hex_rgb(c2_hex)
    grad = Image.new("RGBA", (w, h))
    px = grad.load()
    for x in range(w):
        t = x / max(1, w - 1)
        # Smooth ease curve so mid blend feels velvety
        t = t * t * (3.0 - 2.0 * t)
        col = (
            int(round(r1 + (r2 - r1) * t)),
            int(round(g1 + (g2 - g1) * t)),
            int(round(b1 + (b2 - b1) * t)),
            255,
        )
        for y in range(h):
            px[x, y] = col

    mask_hi = Image.new("L", (w * 2, h * 2), 0)
    ImageDraw.Draw(mask_hi).rounded_rectangle([0, 0, w * 2 - 1, h * 2 - 1], radius=radius * 2, fill=255)
    mask = mask_hi.resize((w, h), Image.Resampling.LANCZOS)
    out = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    out.paste(grad, (0, 0), mask)
    return out


def _mascot_pastel_aura(a: EditorialAnimal, size: int = 440) -> Image.Image:
    """Subtle circular ice-to-lavender pastel disc behind Hero Mascot for magazine depth."""
    r1, g1, b1 = _hex_rgb(a.tint)
    r2, g2, b2 = _hex_rgb(a.secondary_tint)
    br, bg, bb = _hex_rgb(a.border)
    im = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    cx, cy = size / 2.0, size / 2.0
    rad = size * 0.46
    px = im.load()
    for y in range(size):
        for x in range(size):
            dx, dy = x - cx, y - cy
            d = math.hypot(dx, dy)
            if d <= rad:
                t = (x / size) * 0.65 + (y / size) * 0.35
                # Smooth edge feather over last 4px
                alpha = 255 if d < rad - 4 else int(max(0, min(255, (rad - d) / 4.0 * 255)))
                px[x, y] = (
                    int(round(r1 + (r2 - r1) * t)),
                    int(round(g1 + (g2 - g1) * t)),
                    int(round(b1 + (b2 - b1) * t)),
                    alpha,
                )
    # Delicate hairline ring
    ring_hi = Image.new("RGBA", (size * 2, size * 2), (0, 0, 0, 0))
    pad = int(size * 0.08)
    ImageDraw.Draw(ring_hi).ellipse([pad, pad, size * 2 - pad, size * 2 - pad], outline=(br, bg, bb, 150), width=3)
    return Image.alpha_composite(im, ring_hi.resize((size, size), Image.Resampling.LANCZOS))


def render_cards_for(a: EditorialAnimal):
    adir = ASSETS_ED / a.folder
    out_d = CARDS_DIR / a.folder
    out_d.mkdir(parents=True, exist_ok=True)

    with Image.open(adir / "mood_vignette_1.png") as v1:
        _rounded_card_png(v1, (320, 320), radius=34, border_hex=a.secondary_border).save(out_d / "album_cover.png", optimize=True)
        _rounded_card_png(v1, (600, 400), radius=26, border_hex=a.border).save(out_d / "mood_card_1.png", optimize=True)
    with Image.open(adir / "mood_vignette_2.png") as v2:
        _rounded_card_png(v2, (600, 400), radius=26, border_hex=a.secondary_border).save(out_d / "mood_card_2.png", optimize=True)

    # Soft Airy Pastel Top Nav Gradient Bar + Card Header Gradient Strip
    _linear_gradient_bar((1800, 56), a.nav_soft_start, a.nav_soft_end, radius=14).save(out_d / "top_nav_grad.png", optimize=True)
    _linear_gradient_bar((900, 48), a.hdr_band_pri, a.hdr_band_sec, radius=10).save(out_d / "card_hdr_grad.png", optimize=True)
    _mascot_pastel_aura(a, 440).save(out_d / "mascot_aura.png", optimize=True)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--only", nargs="*", type=int, default=None)
    args = ap.parse_args()

    rep = verify_editorial_contrast()
    print(f"✓ 4-layer contrast audit PASSED for all {len(rep)} animals (min ink/tint={min(r['ink_tint'] for r in rep)}:1)", flush=True)

    synthesize_cozy_focus_loop(AUDIO_DIR / "cozy_focus_loop.wav")
    ensure_extra_lucide_svgs()

    targets = [a for a in EDITORIAL_ANIMALS if (not args.only or a.num in args.only)]
    for a in targets:
        render_icons_for(a)
        render_cards_for(a)
        print(f"  ✓ Rendered 4-layer icons + rounded editorial cards for #{a.num} {a.en_title}", flush=True)


if __name__ == "__main__":
    main()
