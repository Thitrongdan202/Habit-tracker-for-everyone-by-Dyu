"""
capture_verify_pokemon_wallpapers.py — Capture live Microsoft Excel COM screenshots of
3 representative Pokémon v5.0 templates (#111 Pikachu, #115 Gengar Dark Mode, #120 Serperior)
showing BOTH:
  - Left: `📖 Hướng Dẫn` (B1:G14) with the new 1800x360 HD Banner & compact corners
  - Right: Monthly Tracker (B1:P25) with the new soft-blended HD Sheet Background Wallpaper
Assembles cleanly into `previews/assets_verify_pokemon_wallpapers.jpg` for visual review!
Runs strictly on isolated %TEMP% copies and guarantees 0 EXCEL.EXE left running.
"""
from __future__ import annotations

import gc
import shutil
import tempfile
import time
from pathlib import Path

import pythoncom
import win32com.client as win32
from PIL import Image, ImageDraw, ImageFont, ImageGrab

ROOT = Path(__file__).resolve().parent.parent
PRO_DIR = ROOT / "templates" / "pro_macro"
PREVIEWS_DIR = ROOT / "previews"
GUIDE_SHEET = "📖 Hướng Dẫn"

TARGETS = [
    (111, "111_Pokemon_Pikachu_Electric_Pokedex_Pro.xlsm",  "#111 Pikachu Electric Pokédex (Light Theme)"),
    (115, "115_Pokemon_Gengar_Shadow_Night_Pro.xlsm",       "#115 Gengar Shadow Night (DARK MODE)"),
    (120, "120_Pokemon_Serperior_Unova_Royalty_Pro.xlsm",   "#120 Serperior Unova Royalty (BOSS #120)"),
]


def _grab_range(xl, ws, addr: str) -> Image.Image:
    ws.Activate()
    xl.ActiveWindow.DisplayGridlines = False
    ws.Range("A1").Select()
    time.sleep(0.18)
    for _ in range(5):
        try:
            ws.Range(addr).CopyPicture(Appearance=1, Format=2)
            time.sleep(0.28)
            im = ImageGrab.grabclipboard()
            if isinstance(im, Image.Image):
                return im.convert("RGB")
        except Exception:
            time.sleep(0.3)
    raise RuntimeError(f"Failed CopyPicture for {ws.Name}!{addr}")


def main():
    pythoncom.CoInitialize()
    tmp_dir = Path(tempfile.mkdtemp(prefix="verify_pkm_wp_"))
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        xl.AutomationSecurity = 1
    except Exception:
        pass

    panels = []
    try:
        for num, fname, title in TARGETS:
            src = PRO_DIR / fname
            dst = tmp_dir / fname
            shutil.copy2(src, dst)
            wb = xl.Workbooks.Open(str(dst))
            try:
                ws_g = wb.Worksheets(GUIDE_SHEET)
                ws_tr = next(
                    ws for ws in wb.Worksheets
                    if ws.Name not in ("_Calc", "_Database", "_Assets", GUIDE_SHEET, "📝 Nhiệm Vụ Ngày", "🏆 Tổng Kết & Thành Tựu Năm")
                    and "Mục Tiêu" not in ws.Name and ws.Visible == -1
                )
                im_g = _grab_range(xl, ws_g, "B1:G14")
                im_t = _grab_range(xl, ws_tr, "B1:Q25")
                panels.append((title, im_g, im_t))
                print(f"  ✓ Captured #{num}: Guide={im_g.size}, Monthly={im_t.size}", flush=True)
            finally:
                wb.Close(SaveChanges=False)
    finally:
        xl.Quit()
        del xl
        gc.collect()
        shutil.rmtree(tmp_dir, ignore_errors=True)

    # Compose crisp high-res verification sheet
    pad = 18
    cell_w = 820
    cell_h = 520
    hdr_h = 62
    row_hdr = 34
    W = 2 * cell_w + 3 * pad
    H = hdr_h + len(panels) * (row_hdr + cell_h + pad) + pad

    canvas = Image.new("RGB", (W, H), (242, 245, 250))
    dr = ImageDraw.Draw(canvas)
    try:
        f_h1 = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 22)
        f_row = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 15)
    except Exception:
        f_h1 = f_row = ImageFont.load_default()

    dr.rectangle([0, 0, W, hdr_h], fill=(18, 22, 38))
    dr.text((18, 16), "LIVE EXCEL WALLPAPER & BANNER VERIFICATION (#111 PIKACHU, #115 GENGAR DARK, #120 SERPERIOR)", fill=(255, 247, 214), font=f_h1)

    for idx, (title, im_g, im_t) in enumerate(panels):
        y = hdr_h + pad + idx * (row_hdr + cell_h + pad)
        dr.text((pad, y + 6), f"{title}  —  Left: 📖 Hướng Dẫn (HD Banner 1800×360)  |  Right: Monthly Tracker (Soft Sheet Wallpaper)", fill=(15, 23, 42), font=f_row)
        y_img = y + row_hdr
        for c_i, im in enumerate((im_g, im_t)):
            x = pad + c_i * (cell_w + pad)
            sc = min(cell_w / im.width, cell_h / im.height)
            nw, nh = int(im.width * sc), int(im.height * sc)
            res = im.resize((nw, nh), Image.Resampling.LANCZOS)
            dr.rectangle([x, y_img, x + cell_w, y_img + cell_h], fill=(255, 255, 255), outline=(148, 163, 184), width=2)
            canvas.paste(res, (x + (cell_w - nw) // 2, y_img + (cell_h - nh) // 2))

    out_p = PREVIEWS_DIR / "assets_verify_pokemon_wallpapers.jpg"
    canvas.save(out_p, quality=92, optimize=True)
    print(f"✓ Saved Live Excel Wallpaper Verification: {out_p} ({out_p.stat().st_size:,} B)", flush=True)


if __name__ == "__main__":
    main()
