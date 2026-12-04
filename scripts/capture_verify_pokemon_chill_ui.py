"""
capture_verify_pokemon_chill_ui.py — Capture LIVE visible Excel window screenshots (PrintWindow)
of 4 signature Cozy Ghibli Pokémon themes to verify brightness, serenity & Floating-Card contrast
on par with #102 Chiikawa Cloud:
  - #111 Pikachu (Chill Sunshine Meadow)
  - #115 Gengar (Lo-fi Lavender Starry Window — Dark Chill)
  - #119 Swampert (Turquoise Lagoon & Lotus)
  - #120 Serperior (Emerald Conservatory Garden)

Saves high-res 2x2 verification sheet to `previews/assets_verify_pokemon_chill_ui.jpg`.
Operates strictly on `%TEMP%` copies, restores Excel UI chrome, quits cleanly (`0` EXCEL.EXE).
"""
from __future__ import annotations

import ctypes
import gc
import shutil
import tempfile
import time
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
import pythoncom
import win32com.client as win32
import win32gui
import win32ui

ROOT = Path(__file__).resolve().parent.parent
PRO_DIR = ROOT / "templates" / "pro_macro"
OUT_PATH = ROOT / "previews" / "assets_verify_pokemon_chill_ui.jpg"
HIDDEN_SHEETS = {"_Calc", "_Database", "_Assets", "_History"}

TARGETS = [
    (111, "111_Pokemon_Pikachu_Electric_Pokedex_Pro.xlsm",  "#111 PIKACHU  •  Chill Sunshine Meadow + Pokédex Crimson Cards",  (220, 68, 55)),
    (115, "115_Pokemon_Gengar_Shadow_Night_Pro.xlsm",       "#115 GENGAR  •  Lo-fi Lavender Starry Window (Dark Chill)",       (109, 40, 217)),
    (119, "119_Pokemon_Swampert_Hoenn_Lagoon_Pro.xlsm",     "#119 SWAMPERT  •  Turquoise Lagoon & Lotus (Zero Muddy Gray!)",   (13, 148, 152)),
    (120, "120_Pokemon_Serperior_Unova_Royalty_Pro.xlsm",   "#120 SERPERIOR  •  Emerald Conservatory Garden + Royal Double",   (16, 128, 88)),
]


def _grab_window_printwindow(hwnd: int) -> Image.Image:
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass

    l, t, r, b = win32gui.GetWindowRect(hwnd)
    w, h = max(1, r - l), max(1, b - t)

    hwnd_dc = win32gui.GetWindowDC(hwnd)
    mfc_dc = win32ui.CreateDCFromHandle(hwnd_dc)
    save_dc = mfc_dc.CreateCompatibleDC()
    bmp = win32ui.CreateBitmap()
    bmp.CreateCompatibleBitmap(mfc_dc, w, h)
    save_dc.SelectObject(bmp)

    res = ctypes.windll.user32.PrintWindow(hwnd, save_dc.GetSafeHdc(), 2)
    if not res:
        ctypes.windll.user32.PrintWindow(hwnd, save_dc.GetSafeHdc(), 0)

    bmp_info = bmp.GetInfo()
    bmp_str = bmp.GetBitmapBits(True)
    im = Image.frombuffer("RGB", (bmp_info["bmWidth"], bmp_info["bmHeight"]), bmp_str, "raw", "BGRX", 0, 1)

    win32gui.DeleteObject(bmp.GetHandle())
    save_dc.DeleteDC()
    mfc_dc.DeleteDC()
    win32gui.ReleaseDC(hwnd, hwnd_dc)

    cl, ct, cr, cb = win32gui.GetClientRect(hwnd)
    sx, sy = win32gui.ClientToScreen(hwnd, (0, 0))
    crop_l = max(0, sx - l) + 4
    crop_t = max(0, sy - t) + 28
    crop_r = min(w, crop_l + (cr - cl) - 12)
    crop_b = min(h, (sy - t) + (cb - ct) - 12)
    if crop_r > crop_l + 200 and crop_b > crop_t + 200:
        im = im.crop((crop_l, crop_t, crop_r, crop_b))
    return im


def _capture_one(num: int, fname: str, tmp_dir: Path) -> tuple[str, Image.Image]:
    src = PRO_DIR / fname
    assert src.exists(), f"Missing {src}"
    dst = tmp_dir / fname
    shutil.copy2(src, dst)

    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = True
    xl.DisplayAlerts = False
    try:
        xl.WindowState = -4143
        xl.Left = 10
        xl.Top = 10
        xl.Width = 1440
        xl.Height = 880
        xl.DisplayFormulaBar = False
        xl.DisplayStatusBar = False
        try:
            xl.ExecuteExcel4Macro('SHOW.TOOLBAR("Ribbon",False)')
        except Exception:
            pass

        wb = xl.Workbooks.Open(str(dst.resolve()), ReadOnly=True)
        try:
            vis = [ws for ws in wb.Worksheets if ws.Name not in HIDDEN_SHEETS and ws.Visible == -1]
            ws_m = vis[1]  # Monthly Tracker
            ws_m.Activate()
            ws_m.Range("A1").Select()

            win = xl.ActiveWindow
            win.DisplayHeadings = False
            win.DisplayGridlines = False
            win.DisplayWorkbookTabs = False
            win.DisplayHorizontalScrollBar = False
            win.DisplayVerticalScrollBar = False
            win.Zoom = 60
            win.ScrollRow = 1
            win.ScrollColumn = 1

            hwnd = int(xl.Hwnd)
            xl.ScreenUpdating = True
            time.sleep(1.3)
            try:
                win32gui.UpdateWindow(hwnd)
            except Exception:
                pass
            time.sleep(0.5)

            im = _grab_window_printwindow(hwnd)
            sname = ws_m.Name
        finally:
            wb.Close(SaveChanges=False)
    finally:
        try:
            xl.ExecuteExcel4Macro('SHOW.TOOLBAR("Ribbon",True)')
        except Exception:
            pass
        try:
            xl.DisplayFormulaBar = True
            xl.DisplayStatusBar = True
        except Exception:
            pass
        xl.Quit()
        del xl
        gc.collect()
        time.sleep(0.4)
    return sname, im


def main():
    pythoncom.CoInitialize()
    tmp_dir = Path(tempfile.mkdtemp(prefix="v50_pkm_chill_cap_"))
    shots: list[tuple[str, tuple[int, int, int], Image.Image]] = []
    try:
        for num, fname, label, badge_rgb in TARGETS:
            sname, im = _capture_one(num, fname, tmp_dir)
            shots.append((label, badge_rgb, im))
            print(f"  ✓ Captured #{num} ({sname}): {im.size[0]}×{im.size[1]} px", flush=True)
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

    CW, CH = 1360, 810
    PAD = 28
    HDR_H = 104
    BAR_H = 44
    W = PAD * 3 + CW * 2
    H = HDR_H + PAD * 3 + (CH + BAR_H) * 2
    canvas = Image.new("RGB", (W, H), (24, 34, 54))
    dr = ImageDraw.Draw(canvas)

    try:
        f_hdr = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 34)
        f_sub = ImageFont.truetype(r"C:\Windows\Fonts\segoeui.ttf", 19)
        f_lbl = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 21)
    except Exception:
        f_hdr = f_sub = f_lbl = ImageFont.load_default()

    dr.rectangle([0, 0, W, HDR_H], fill=(15, 23, 42))
    dr.text((PAD, 20), "v5.0 COZY GHIBLI POKÉMON LIVE EXCEL UI  •  #111 / #115 / #119 / #120", fill=(248, 250, 252), font=f_hdr)
    dr.text(
        (PAD, 66),
        "Live Excel renders: Bright Pastel Ghibli Seamless Blurred Wallpapers • Floating Cards • Bespoke Borders • Crisp Checkboxes",
        fill=(186, 200, 220),
        font=f_sub,
    )

    for idx, (label, badge_rgb, im) in enumerate(shots):
        col, row = idx % 2, idx // 2
        x0 = PAD + col * (CW + PAD)
        y0 = HDR_H + PAD + row * (CH + BAR_H + PAD)

        dr.rounded_rectangle([x0 - 2, y0 - 2, x0 + CW + 2, y0 + BAR_H + CH + 2], radius=12, fill=(30, 41, 59), outline=badge_rgb, width=3)
        dr.rectangle([x0, y0, x0 + CW, y0 + BAR_H], fill=badge_rgb)
        dr.text((x0 + 16, y0 + 10), label, fill=(255, 255, 255), font=f_lbl)

        scale = min(CW / im.width, CH / im.height)
        nw, nh = int(round(im.width * scale)), int(round(im.height * scale))
        im_r = im.resize((nw, nh), Image.Resampling.LANCZOS)
        canvas.paste(im_r, (x0 + (CW - nw) // 2, y0 + BAR_H + (CH - nh) // 2))

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(OUT_PATH, quality=93, optimize=True)
    print(f"\n✓ Saved live Ghibli Chill UI verification sheet: {OUT_PATH} ({OUT_PATH.stat().st_size:,} B)", flush=True)


if __name__ == "__main__":
    main()
