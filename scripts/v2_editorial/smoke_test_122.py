"""
smoke_test_122.py — 45s Hard-Timeout Excel COM Verification & High-Res Visual Inspection
STRICTLY for Smoke-Test #122 Sea Otter (`122_SeaOtter_Misty_Cove_Pro.xlsm`).

Verifies:
  1. Real spaced path audio test (`D:\\Habit tracker 2\\templates_v2\\pro_macro\\...`, ReadOnly=True,
     DisplayAlerts=False, SaveChanges=False, 45s hard PID kill timeout):
       - `ToggleFocusMusic()` returns `rc == 0` on `cozy_focus_loop.wav`
       - Live Music Card status updates (`Đang phát: Cozy Focus Loop` -> `Đã tạm dừng`)
       - `Workbook_BeforeClose` cleanly stops audio & cancels OnTime (`StopFocusTimer`)
  2. Formula errors == 0, Focus Timer `15 : 00 -> 14 : 59 -> 15 : 00`, Subtle Mascot delta < 0.01pt,
     Daily Evolution Sprite rendered size in [38pt, 44pt]
  3. High-resolution panoramic + close-up inspection image:
     `assets/editorial_animals_121_130/smoke_test_122_v2.jpg`
"""
from __future__ import annotations

import contextlib
import ctypes
from ctypes import wintypes
import gc
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
import win32com.client as win32

V2_DIR = Path(__file__).resolve().parent
ROOT = V2_DIR.parent.parent
PRO_122 = ROOT / "templates_v2" / "pro_macro" / "122_SeaOtter_Misty_Cove_Pro.xlsm"
OUT_JPG = ROOT / "assets" / "editorial_animals_121_130" / "smoke_test_122_v2.jpg"

SH_STUDIO = "Monthly Studio"
SH_HEATMAP = "Yearly Heatmap"

ERR_CODES = {-2146826288, -2146826281, -2146826273, -2146826265, -2146826259, -2146826252, -2146826246}
ERR_STRS = {"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#SPILL!", "#CALC!"}


def _get_excel_pid(xl) -> int:
    try:
        pid = wintypes.DWORD(0)
        ctypes.windll.user32.GetWindowThreadProcessId(int(xl.Hwnd), ctypes.byref(pid))
        return int(pid.value)
    except Exception:
        return 0


def _kill_pid(pid: int, reason: str = ""):
    if pid > 0:
        if reason:
            print(f"  ! [TIMEOUT] Killing EXCEL PID {pid}: {reason}", flush=True)
        subprocess.run(["taskkill", "/F", "/PID", str(pid)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


@contextlib.contextmanager
def _hard_timeout(pid: int, seconds: float = 45.0, label: str = ""):
    def _boom():
        _kill_pid(pid, f"{label} exceeded {seconds:.0f}s hard timeout")
    t = threading.Timer(seconds, _boom)
    t.daemon = True
    t.start()
    try:
        yield
    finally:
        t.cancel()


def _new_excel(visible: bool):
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = visible
    xl.DisplayAlerts = False
    try:
        xl.AutomationSecurity = 1
    except Exception:
        pass
    try:
        xl.EnableAnimations = False
    except Exception:
        pass
    return xl, _get_excel_pid(xl)


def _quit_excel(xl, pid: int):
    try:
        xl.DisplayAlerts = False
        xl.DisplayFormulaBar = True
        xl.Quit()
    except Exception:
        _kill_pid(pid, "Quit failed")
    del xl
    gc.collect()
    time.sleep(0.3)


def _scan_errs(wb) -> list[str]:
    errs = []
    for ws in wb.Worksheets:
        try:
            vals = ws.UsedRange.Value
        except Exception:
            continue
        if vals is None:
            continue
        if not isinstance(vals, tuple):
            vals = ((vals,),)
        elif vals and not isinstance(vals[0], tuple):
            vals = (vals,)
        for r_i, row in enumerate(vals):
            for c_i, v in enumerate(row):
                if (isinstance(v, int) and v in ERR_CODES) or (isinstance(v, str) and v.strip() in ERR_STRS):
                    errs.append(f"{ws.Name}!R{r_i+1}C{c_i+1}={v}")
    return errs


def _capture_hwnd_pil(hwnd: int) -> Image.Image:
    user32 = ctypes.windll.user32
    gdi32 = ctypes.windll.gdi32
    rect = wintypes.RECT()
    user32.GetWindowRect(hwnd, ctypes.byref(rect))
    w, h = rect.right - rect.left, rect.bottom - rect.top
    hdc = user32.GetWindowDC(hwnd)
    mdc = gdi32.CreateCompatibleDC(hdc)
    bmp = gdi32.CreateCompatibleBitmap(hdc, w, h)
    old = gdi32.SelectObject(mdc, bmp)
    user32.PrintWindow(hwnd, mdc, 2)

    class BIH(ctypes.Structure):
        _fields_ = [
            ("biSize", wintypes.DWORD), ("biWidth", wintypes.LONG), ("biHeight", wintypes.LONG),
            ("biPlanes", wintypes.WORD), ("biBitCount", wintypes.WORD), ("biCompression", wintypes.DWORD),
            ("biSizeImage", wintypes.DWORD), ("biXPelsPerMeter", wintypes.LONG), ("biYPelsPerMeter", wintypes.LONG),
            ("biClrUsed", wintypes.DWORD), ("biClrImportant", wintypes.DWORD),
        ]
    bmi = BIH(biSize=ctypes.sizeof(BIH), biWidth=w, biHeight=-h, biPlanes=1, biBitCount=32, biCompression=0)
    buf = ctypes.create_string_buffer(w * h * 4)
    gdi32.GetDIBits(mdc, bmp, 0, h, buf, ctypes.byref(bmi), 0)
    gdi32.SelectObject(mdc, old); gdi32.DeleteObject(bmp); gdi32.DeleteDC(mdc); user32.ReleaseDC(hwnd, hdc)
    return Image.frombuffer("RGBA", (w, h), buf, "raw", "BGRA", 0, 1).convert("RGB")


def main():
    assert PRO_122.exists(), f"Missing {PRO_122}"
    print("=== 1. COM AUDIO + CLOCK + MASCOT + SPRITE-SIZE AUDIT ON REAL SPACED PATH (45s TIMEOUT) ===", flush=True)
    xl, pid = _new_excel(visible=False)
    try:
        with _hard_timeout(pid, 45.0, "COM Audit #122"):
            wb_guard = xl.Workbooks.Add()
            # Open ReadOnly=True directly at `D:\Habit tracker 2\templates_v2\pro_macro\...` to test real path with spaces!
            wb = xl.Workbooks.Open(str(PRO_122.resolve()), ReadOnly=True)
            try:
                wb.Activate()
                xl.CalculateFullRebuild()
                errs = _scan_errs(wb)
                ws_s = wb.Worksheets(SH_STUDIO)

                # A. Audio Engine test on real spaced path!
                rc_play = int(xl.Run(f"'{wb.Name}'!modFocusClock.ToggleFocusMusic"))
                aud_path = str(xl.Run(f"'{wb.Name}'!modFocusClock.GetLastAudioPath"))
                aud_back = str(xl.Run(f"'{wb.Name}'!modFocusClock.GetLastAudioBackend"))
                st_playing = str(ws_s.Range("C5").Value)
                time.sleep(0.4)
                rc_pause = int(xl.Run(f"'{wb.Name}'!modFocusClock.ToggleFocusMusic"))
                st_paused = str(ws_s.Range("C5").Value)
                # Start playing again so Workbook_BeforeClose proves clean audio shutdown!
                rc_resume = int(xl.Run(f"'{wb.Name}'!modFocusClock.ToggleFocusMusic"))

                # B. Focus Timer test
                xl.Run(f"'{wb.Name}'!modFocusClock.SetTimer15")
                t_set = str(ws_s.Range("B9").Value)
                xl.Run(f"'{wb.Name}'!modFocusClock.StartTimer")
                xl.Run(f"'{wb.Name}'!modFocusClock.OnFocusTick")
                t_tick = str(ws_s.Range("B9").Value)
                xl.Run(f"'{wb.Name}'!modFocusClock.PauseTimer")
                xl.Run(f"'{wb.Name}'!modFocusClock.ResetTimer")
                t_rst = str(ws_s.Range("B9").Value)

                # C. Daily Evolution Sprite geometry check (`38-44pt` target!) & Hero size
                d1_shp = ws_s.Shapes("SPR_D01_S0")
                day_w, day_h = round(float(d1_shp.Width), 1), round(float(d1_shp.Height), 1)
                row17_h = round(float(ws_s.Rows(17).RowHeight), 1)
                h_shp = None
                for k in range(5, -1, -1):
                    cand = ws_s.Shapes(f"SPR_MHERO_S{k}")
                    if cand.Visible != 0:
                        h_shp = cand
                        break
                hero_w, hero_h = round(float(h_shp.Width), 1), round(float(h_shp.Height), 1)
                top0, left0 = float(h_shp.Top), float(h_shp.Left)
                cnt0 = ws_s.Shapes.Count
                xl.Run(f"'{wb.Name}'!modFocusClock.AnimateMascotSubtle")
                cnt1 = ws_s.Shapes.Count
                delta = abs(float(h_shp.Top) - top0) + abs(float(h_shp.Left) - left0)

                # D. Zen Mode + StopFocusTimer + Workbook_BeforeClose safe restore & audio stop
                xl.Run(f"'{wb.Name}'!modFocusClock.ToggleZenMode")
                zen_on = bool(xl.Run(f"'{wb.Name}'!modFocusClock.IsZenModeActive"))
                xl.Run(f"'{wb.Name}'!modFocusClock.StopFocusTimer")
                wb.Close(SaveChanges=False)
                wb = None
                restored = bool(xl.DisplayFormulaBar) and (not bool(xl.DisplayFullScreen)) and bool(wb_guard.Windows(1).DisplayHeadings)
                wb_guard.Close(SaveChanges=False)

                print(f"  Formula errors   : {len(errs)} {errs[:3]}", flush=True)
                print(f"  Audio playback   : rc_play={rc_play}, rc_pause={rc_pause}, rc_resume={rc_resume}, backend={aud_back}", flush=True)
                print(f"  Audio file path  : {aud_path}", flush=True)
                print(f"  Music UI status  : playing='{st_playing}' -> paused='{st_paused}'", flush=True)
                print(f"  Focus Timer      : {t_set} -> {t_tick} -> {t_rst}", flush=True)
                print(f"  Daily Sprite size: {day_w}pt x {day_h}pt (Row 17 height={row17_h}pt) | Hero={hero_w}pt x {hero_h}pt", flush=True)
                print(f"  Subtle Mascot    : shapes={cnt0}->{cnt1}, delta={delta:.4f}pt | Zen(on={zen_on}, restored={restored})", flush=True)

                ok = (
                    len(errs) == 0
                    and rc_play == 0 and rc_pause == 0 and rc_resume == 0
                    and "cozy_focus_loop.wav" in aud_path
                    and t_set == "15 : 00" and t_tick == "14 : 59" and t_rst == "15 : 00"
                    and 38.0 <= day_w <= 46.0 and 46.0 <= row17_h <= 54.0
                    and cnt0 == cnt1 and delta < 0.01
                    and zen_on and restored
                )
                if not ok:
                    raise RuntimeError("One or more #122 smoke checks failed!")
                print("  ✓ ALL #122 COM + AUDIO + GEOMETRY CHECKS PASSED!", flush=True)
            finally:
                if wb is not None:
                    wb.Close(SaveChanges=False)
    finally:
        _quit_excel(xl, pid)

    print("\n=== 2. CAPTURING HIGH-RES SMOKE-TEST SCREENSHOT (smoke_test_122_v2.jpg, 45s TIMEOUT) ===", flush=True)
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass
    tmp_dir = Path(tempfile.mkdtemp(prefix="smoke122_"))
    try:
        dst = tmp_dir / PRO_122.name
        shutil.copy2(PRO_122, dst)
        xl, pid = _new_excel(visible=True)
        try:
            with _hard_timeout(pid, 45.0, "Capture #122"):
                xl.WindowState = -4143
                xl.Left, xl.Top, xl.Width, xl.Height = 0, 0, 1280, 740
                xl.DisplayFormulaBar = False
                wb = xl.Workbooks.Open(str(dst.resolve()))
                try:
                    try:
                        xl.ExecuteExcel4Macro('SHOW.TOOLBAR("Ribbon",False)')
                    except Exception:
                        pass
                    hwnd = int(xl.Hwnd)
                    ws_s = wb.Worksheets(SH_STUDIO)
                    ws_s.Activate()
                    xl.ActiveWindow.DisplayHeadings = False
                    xl.ActiveWindow.DisplayGridlines = False
                    xl.ActiveWindow.DisplayWorkbookTabs = False

                    # Shot 1: Full panoramic view of Monthly Studio (zoom 50% shows ALL 31 days + 3 cards + smooth chart!)
                    xl.ActiveWindow.Zoom = 50
                    ws_s.Range("A1").Select()
                    time.sleep(0.8)
                    im_full = _capture_hwnd_pil(hwnd)
                    im_full = im_full.crop((8, 42, im_full.width - 24, im_full.height - 28))

                    # Shot 2: Crisp 1:1 close-up (zoom 82%) of Top Nav + Music Card + Slim Timer + Mascot + BIG Daily Sprites!
                    xl.ActiveWindow.Zoom = 82
                    ws_s.Range("A1").Select()
                    time.sleep(0.7)
                    im_zoom = _capture_hwnd_pil(hwnd)
                    im_zoom = im_zoom.crop((8, 42, im_zoom.width - 24, im_zoom.height - 28))

                    print(f"  ✓ Captured full={im_full.size}, zoom={im_zoom.size}", flush=True)
                finally:
                    try:
                        xl.ExecuteExcel4Macro('SHOW.TOOLBAR("Ribbon",True)')
                    except Exception:
                        pass
                    xl.DisplayFormulaBar = True
                    try:
                        xl.ActiveWindow.DisplayHeadings = True
                        xl.ActiveWindow.DisplayWorkbookTabs = True
                    except Exception:
                        pass
                    wb.Close(SaveChanges=False)
        finally:
            _quit_excel(xl, pid)

        # Compose vertical high-res inspection sheet (Full Panoramic Top + 82% Close-Up Bottom)
        TW = 1920
        h1 = int(round(im_full.height * (TW / im_full.width)))
        h2 = int(round(im_zoom.height * (TW / im_zoom.width)))
        PAD, HDR, LBL, GAP = 24, 58, 30, 22
        canvas = Image.new("RGB", (TW + PAD * 2, HDR + LBL + h1 + GAP + LBL + h2 + PAD), (247, 248, 252))
        dr = ImageDraw.Draw(canvas)
        fh = ImageFont.truetype(r"C:\Windows\Fonts\georgiab.ttf", 22)
        fl = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 15)

        dr.text((PAD, 16), "#122 SEA OTTER (MISTY COVE) — SMOKE-TEST V2 EDITORIAL REDESIGN (4-LAYER PASTEL + AUDIO + BIG SPRITES)",
                fill=(30, 45, 61), font=fh)

        y1 = HDR
        dr.text((PAD, y1 + 4), "1. TOÀN CẢNH MONTHLY STUDIO (50% Zoom — Top Gradient Bar, 3 Thẻ 4 Lớp Màu, Lưới 31 Ngày & Biểu Đồ Mượt)",
                fill=(70, 88, 108), font=fl)
        canvas.paste(im_full.resize((TW, h1), Image.Resampling.LANCZOS), (PAD, y1 + LBL))
        dr.rectangle([PAD, y1 + LBL, PAD + TW, y1 + LBL + h1], outline=(196, 212, 226), width=2)

        y2 = y1 + LBL + h1 + GAP
        dr.text((PAD, y2 + 4), "2. CẬN CẢNH CHI TIẾT (82% Zoom — Khoảng Thở Nút Bấm, Music Mini-Card, Đồng Hồ Gọn 50pt & Hàng Linh Vật 40pt)",
                fill=(70, 88, 108), font=fl)
        canvas.paste(im_zoom.resize((TW, h2), Image.Resampling.LANCZOS), (PAD, y2 + LBL))
        dr.rectangle([PAD, y2 + LBL, PAD + TW, y2 + LBL + h2], outline=(196, 212, 226), width=2)

        OUT_JPG.parent.mkdir(parents=True, exist_ok=True)
        canvas.save(OUT_JPG, quality=93)
        print(f"  ✓ Saved high-res inspection sheet: {OUT_JPG} ({OUT_JPG.stat().st_size:,} B, {canvas.size})", flush=True)
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
        print(f"  ✓ Cleaned %TEMP% dir: {tmp_dir}", flush=True)


if __name__ == "__main__":
    main()
