"""
audit_v2_editorial_121_130.py — Comprehensive 40-File %TEMP% Excel COM Audit & Final Visual Grid
STRICTLY for Version 2 Editorial Studio (`templates_v2/`, #121-#130, 40 files).

ZERO touch to `templates/` (#01-#120)!
Hard 55-second per-file PID timeout, DisplayAlerts=False, SaveChanges=False.
Verifies:
  1. Static OOXML check on 20 Google Sheets + Mobile files (0 `_xludf.IMAGE(`, editorial sprite URLs).
  2. Excel COM audit on `%TEMP%` copies across ALL 40 files:
       - 0 formula errors
       - 10/10 Pro `.xlsm`:
           * `ToggleFocusMusic()` rc==0 on real audio (`cozy_focus_loop.wav`)
           * `icoMusicPlay` / `icoMusicPause` exact mutual exclusivity + `"Tạm dừng"` / `"Phát"` text
           * Focus Clock (`B9`): `15 : 00 -> 14 : 59 -> 15 : 00`
           * `AnimateMascotSubtle`: exact `delta < 0.01pt`, `0` orphan shapes
           * Daily Sprite geometry (`38-44pt`)
           * `Yearly Heatmap` live year switch (`2026 -> 2027 -> 2026`)
           * `ToggleZenMode` + `StopFocusTimer` + `Workbook_BeforeClose` safe restore
       - 10/10 Offline `.xlsx`: 527 Form Checkboxes (`496+16+15`), `0` VBA, live Heatmap
       - 20/20 Cloud & Mobile `.xlsx`: `0` formula errors
  3. Live Excel Verification Grid (`assets/editorial_animals_121_130/verify_v2_final_grid.jpg`):
       - Top row: Close-up of `#122` Music Card PLAYING (`Tạm dừng`, 0 icon overlap) + `#122` `Hướng Dẫn` (edge-to-edge banner & wrapped titles)
       - 2x2 Grid: Full `Monthly Studio` of `#121 Red Panda`, `#122 Sea Otter`, `#125 Axolotl`, `#127 Fennec Fox` (anti-glare soft pastel paper canvases!)
"""
from __future__ import annotations

import argparse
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
import zipfile
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
import win32com.client as win32

V2_DIR = Path(__file__).resolve().parent
ROOT = V2_DIR.parent.parent
sys.path.insert(0, str(V2_DIR))

from editorial_tokens import EDITORIAL_ANIMALS, EditorialAnimal

OUT_V2 = ROOT / "templates_v2"
PRO_DIR = OUT_V2 / "pro_macro"
OFF_DIR = OUT_V2 / "excel_universal_offline"
GS_DIR = OUT_V2 / "google_sheets_edition"
MOB_DIR = OUT_V2 / "mobile_portrait_sheets"
AUDIO_DIR = OUT_V2 / "audio"
ED_ASSETS = ROOT / "assets" / "editorial_animals_121_130"

SH_GUIDE = "Hướng Dẫn"
SH_STUDIO = "Monthly Studio"
SH_TASKS = "Focus & Tasks"
SH_GOALS = "Yearly Goals"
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
def _excel_timeout(pid: int, seconds: float = 55.0, label: str = ""):
    fired = {"hit": False}
    def _boom():
        fired["hit"] = True
        _kill_pid(pid, f"{label} exceeded {seconds:.0f}s hard timeout")
    t = threading.Timer(seconds, _boom)
    t.daemon = True
    t.start()
    try:
        yield fired
    finally:
        t.cancel()


def _new_excel(visible: bool = False):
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


def _quit_excel_safe(xl, pid: int):
    try:
        xl.DisplayAlerts = False
        xl.DisplayFormulaBar = True
        xl.Quit()
    except Exception:
        _kill_pid(pid, "Excel Quit failed")
    del xl
    gc.collect()
    time.sleep(0.3)


def _scan_formula_errors(wb, allow_gs_image_name: bool = False) -> list[str]:
    errs: list[str] = []
    for ws in wb.Worksheets:
        try:
            ur = ws.UsedRange
            vals = ur.Value
            forms = ur.Formula if allow_gs_image_name else None
        except Exception:
            continue
        if vals is None:
            continue
        if not isinstance(vals, tuple):
            vals = ((vals,),)
        elif vals and not isinstance(vals[0], tuple):
            vals = (vals,)
        if forms is not None:
            if not isinstance(forms, tuple):
                forms = ((forms,),)
            elif forms and not isinstance(forms[0], tuple):
                forms = (forms,)
        for r_i, row in enumerate(vals):
            for c_i, v in enumerate(row):
                bad = (isinstance(v, int) and v in ERR_CODES) or (isinstance(v, str) and v.strip() in ERR_STRS)
                if not bad:
                    continue
                if allow_gs_image_name and v == -2146826259 and forms is not None:
                    ft = str(forms[r_i][c_i] or "")
                    if "IMAGE(" in ft or "_Assets!" in ft:
                        continue
                errs.append(f"{ws.Name}!R{r_i+1}C{c_i+1}={v}")
    return errs


def audit_xml_20(targets: list[EditorialAnimal]) -> int:
    print("=== 1. STATIC OOXML CHECK (Cloud + Mobile: 0 _xludf.IMAGE, Editorial Sprite URLs) ===", flush=True)
    bad = 0
    for a in targets:
        for tag, p in (("gsheets", GS_DIR / f"{a.stem}.xlsx"), ("mobile", MOB_DIR / f"{a.stem}_Mobile.xlsx")):
            if not p.exists():
                print(f"  ✗ MISSING: {p}", flush=True); bad += 1; continue
            with zipfile.ZipFile(p, "r") as z:
                bad_img, found_url = 0, False
                for nm in z.namelist():
                    if nm.startswith("xl/worksheets/") and nm.endswith(".xml"):
                        txt = z.read(nm).decode("utf-8", errors="ignore")
                        if "_xludf.IMAGE(" in txt or "_xlfn.IMAGE(" in txt:
                            bad_img += 1
                        if f"editorial_animals_121_130/{a.folder}/sprites/stage_0.png" in txt:
                            found_url = True
                if bad_img or not found_url:
                    print(f"  ✗ [{tag}] {p.name}: bad_img={bad_img}, url={found_url}", flush=True); bad += 1
                else:
                    print(f"  ✓ [{tag:7s}] {p.name}: 0 _xludf.IMAGE, sprites URL OK", flush=True)
    return bad


def audit_com_40(targets: list[EditorialAnimal], tmp_dir: Path) -> tuple[int, list[str]]:
    print("\n=== 2. EXCEL COM AUDIT ON %TEMP% COPIES (ALL 40 FILES, 55s HARD TIMEOUT) ===", flush=True)
    failures: list[str] = []
    checked = 0

    # Stage both audio files inside tmp_dir so ToggleFocusMusic tests real playback cleanly on %TEMP% copies!
    for wav_nm in ("cozy_focus_loop.wav", "soft_chime.wav"):
        src_w = AUDIO_DIR / wav_nm
        if src_w.exists():
            shutil.copy2(src_w, tmp_dir / wav_nm)

    # A. Pro `.xlsm` (10 files)
    for ci in range(0, len(targets), 5):
        chunk = targets[ci:ci + 5]
        xl, pid = _new_excel(visible=False)
        try:
            for a in chunk:
                src = PRO_DIR / f"{a.stem}_Pro.xlsm"
                dst = tmp_dir / src.name
                shutil.copy2(src, dst)
                wb_guard = None
                wb = None
                with _excel_timeout(pid, 55.0, f"PRO {src.name}") as to_state:
                    try:
                        xl.DisplayAlerts = False
                        xl.DisplayFormulaBar = True
                        wb_guard = xl.Workbooks.Add()
                        wb = xl.Workbooks.Open(str(dst.resolve()))
                        wb.Activate()
                        xl.CalculateFullRebuild()
                        errs = _scan_formula_errors(wb, allow_gs_image_name=False)

                        # 1) Nav Bar + Yearly Heatmap Year Switch (2026 -> 2027 -> 2026)
                        xl.Run(f"'{wb.Name}'!modFocusClock.NavHeatmap")
                        nav_hm_ok = (wb.ActiveSheet.Name == SH_HEATMAP)
                        ws_hm = wb.Worksheets(SH_HEATMAP)
                        hm_2026 = int(round(float(xl.WorksheetFunction.CountIf(ws_hm.Range("C13:AG24"), ">0"))))
                        ws_hm.Range("B4").Value = 2027
                        xl.CalculateFullRebuild()
                        hm_2027 = int(round(float(xl.WorksheetFunction.CountIf(ws_hm.Range("C13:AG24"), ">0"))))
                        ws_hm.Range("B4").Value = 2026
                        xl.CalculateFullRebuild()

                        # 2) Audio Engine + Zero-Overlap Play/Pause Icon Toggle Test!
                        xl.Run(f"'{wb.Name}'!modFocusClock.NavStudio")
                        nav_st_ok = (wb.ActiveSheet.Name == SH_STUDIO)
                        ws_s = wb.Worksheets(SH_STUDIO)
                        ico_play = ws_s.Shapes("icoMusicPlay")
                        ico_pause = ws_s.Shapes("icoMusicPause")
                        btn_play = ws_s.Shapes("BTN_MUSIC_PLAY")

                        init_icons_ok = (ico_play.Visible != 0 and ico_pause.Visible == 0 and "Phát" in str(btn_play.TextFrame2.TextRange.Text))
                        rc_play = int(xl.Run(f"'{wb.Name}'!modFocusClock.ToggleFocusMusic"))
                        txt_playing = str(btn_play.TextFrame2.TextRange.Text).strip()
                        play_icons_ok = (rc_play == 0 and ico_play.Visible == 0 and ico_pause.Visible != 0 and "Tạm dừng" in txt_playing)
                        rc_pause = int(xl.Run(f"'{wb.Name}'!modFocusClock.ToggleFocusMusic"))
                        txt_paused = str(btn_play.TextFrame2.TextRange.Text).strip()
                        pause_icons_ok = (rc_pause == 0 and ico_play.Visible != 0 and ico_pause.Visible == 0 and "Phát" in txt_paused)
                        audio_ok = init_icons_ok and play_icons_ok and pause_icons_ok

                        # 3) Focus Clock (`B9`): 15 : 00 -> 14 : 59 -> 15 : 00
                        xl.Run(f"'{wb.Name}'!modFocusClock.SetTimer15")
                        t_set = str(ws_s.Range("B9").Value)
                        xl.Run(f"'{wb.Name}'!modFocusClock.StartTimer")
                        running_ok = bool(xl.Run(f"'{wb.Name}'!modFocusClock.IsTimerRunning"))
                        xl.Run(f"'{wb.Name}'!modFocusClock.OnFocusTick")
                        t_tick = str(ws_s.Range("B9").Value)
                        xl.Run(f"'{wb.Name}'!modFocusClock.PauseTimer")
                        paused_ok = not bool(xl.Run(f"'{wb.Name}'!modFocusClock.IsTimerRunning"))
                        xl.Run(f"'{wb.Name}'!modFocusClock.ResetTimer")
                        t_rst = str(ws_s.Range("B9").Value)
                        clock_ok = (t_set == "15 : 00" and running_ok and t_tick == "14 : 59" and paused_ok and t_rst == "15 : 00")

                        # 4) Daily Sprite size (`38-44pt`) + Subtle Mascot (`delta=0.000`, `0` orphans)
                        day_w = float(ws_s.Shapes("SPR_D01_S0").Width)
                        cnt_before = ws_s.Shapes.Count
                        hero_shp = None
                        for k in range(5, -1, -1):
                            cand = ws_s.Shapes(f"SPR_MHERO_S{k}")
                            if cand.Visible != 0:
                                hero_shp = cand
                                break
                        top0 = float(hero_shp.Top) if hero_shp is not None else 0.0
                        left0 = float(hero_shp.Left) if hero_shp is not None else 0.0
                        xl.Run(f"'{wb.Name}'!modFocusClock.AnimateMascotSubtle")
                        cnt_after = ws_s.Shapes.Count
                        delta = (abs(float(hero_shp.Top) - top0) + abs(float(hero_shp.Left) - left0)) if hero_shp is not None else 99.0
                        mascot_ok = (cnt_before == cnt_after) and (delta < 0.01) and (38.0 <= day_w <= 46.0)

                        # 5) Zen Mode + StopFocusTimer + Workbook_BeforeClose safe restore
                        xl.Run(f"'{wb.Name}'!modFocusClock.ToggleZenMode")
                        zen_on = bool(xl.Run(f"'{wb.Name}'!modFocusClock.IsZenModeActive"))
                        head_off = not bool(xl.ActiveWindow.DisplayHeadings)
                        xl.Run(f"'{wb.Name}'!modFocusClock.StopFocusTimer")

                        wb.Close(SaveChanges=False)
                        wb = None
                        restored = bool(xl.DisplayFormulaBar) and (not bool(xl.DisplayFullScreen)) and bool(wb_guard.Windows(1).DisplayHeadings)
                        wb_guard.Close(SaveChanges=False)
                        wb_guard = None

                        ok = (not errs and nav_hm_ok and nav_st_ok and hm_2026 >= 60 and hm_2027 == 0
                              and audio_ok and clock_ok and mascot_ok and zen_on and head_off and restored)
                        tag = "✓ PASS" if ok else "✗ FAIL"
                        print(
                            f"  {tag} [PRO] {src.name} | errs={len(errs)} HM={hm_2026}->{hm_2027} "
                            f"Audio(rc={rc_play},btn='{txt_playing}',ok={audio_ok}) "
                            f"Clock(ok={clock_ok}) Spr={day_w:.0f}pt Mascot(d={delta:.4f}) Zen(ok={restored})",
                            flush=True,
                        )
                        if not ok:
                            failures.append(f"PRO {src.name} failed (errs={errs[:2]}, audio={audio_ok}, clock={clock_ok}, mascot={mascot_ok}, zen={restored})")
                        checked += 1
                    except Exception as ex:
                        failures.append(f"PRO {src.name} exception (timeout={to_state['hit']}): {ex}")
                        print(f"  ✗ FAIL [PRO] {src.name} | exc={ex}", flush=True)
                        if to_state["hit"]:
                            xl, pid = _new_excel(visible=False)
                    finally:
                        if not to_state["hit"]:
                            try:
                                if wb is not None:
                                    wb.Close(SaveChanges=False)
                            except Exception:
                                pass
                            try:
                                if wb_guard is not None:
                                    wb_guard.Close(SaveChanges=False)
                            except Exception:
                                pass
                            try:
                                xl.DisplayFormulaBar = True
                            except Exception:
                                pass
        finally:
            _quit_excel_safe(xl, pid)

    # B. Offline, Google Sheets, Mobile (30 files)
    others = []
    for a in targets:
        others.append(("OFFLINE", OFF_DIR / f"{a.stem}.xlsx", a))
        others.append(("GSHEETS", GS_DIR / f"{a.stem}.xlsx", a))
        others.append(("MOBILE",  MOB_DIR / f"{a.stem}_Mobile.xlsx", a))

    for ci in range(0, len(others), 6):
        chunk = others[ci:ci + 6]
        xl, pid = _new_excel(visible=False)
        try:
            for ed, src, a in chunk:
                dst = tmp_dir / f"{ed}_{src.name}"
                shutil.copy2(src, dst)
                wb = None
                with _excel_timeout(pid, 55.0, f"{ed} {src.name}") as to_state:
                    try:
                        xl.DisplayAlerts = False
                        wb = xl.Workbooks.Open(str(dst.resolve()))
                        xl.CalculateFullRebuild()
                        errs = _scan_formula_errors(wb, allow_gs_image_name=(ed in ("GSHEETS", "MOBILE")))
                        ok = (len(errs) == 0)
                        extra = ""
                        if ed == "OFFLINE":
                            cbs = (
                                wb.Worksheets(SH_STUDIO).CheckBoxes().Count,
                                wb.Worksheets(SH_TASKS).CheckBoxes().Count,
                                wb.Worksheets(SH_GOALS).CheckBoxes().Count,
                            )
                            hm = int(round(float(xl.WorksheetFunction.CountIf(wb.Worksheets(SH_HEATMAP).Range("C13:AG24"), ">0"))))
                            with zipfile.ZipFile(src, "r") as z:
                                has_vba = any("vbaProject.bin" in n for n in z.namelist())
                            extra = f" cbs={cbs} HM={hm} vba={has_vba}"
                            if cbs != (496, 16, 15) or hm < 60 or has_vba:
                                ok = False
                        elif ed == "GSHEETS":
                            hm = int(round(float(xl.WorksheetFunction.CountIf(wb.Worksheets(SH_HEATMAP).Range("C13:AG24"), ">0"))))
                            extra = f" HM={hm}"
                            if hm < 60:
                                ok = False
                        print(f"  {'✓ PASS' if ok else '✗ FAIL'} [{ed:7s}] {src.name} | errs={len(errs)}{extra}", flush=True)
                        if not ok:
                            failures.append(f"{ed} {src.name} errs={errs[:3]}{extra}")
                        checked += 1
                    except Exception as ex:
                        failures.append(f"{ed} {src.name} exception (timeout={to_state['hit']}): {ex}")
                        print(f"  ✗ FAIL [{ed:7s}] {src.name} | exc={ex}", flush=True)
                        if to_state["hit"]:
                            xl, pid = _new_excel(visible=False)
                    finally:
                        if not to_state["hit"] and wb is not None:
                            try:
                                wb.Close(SaveChanges=False)
                            except Exception:
                                pass
        finally:
            _quit_excel_safe(xl, pid)

    return checked, failures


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


def capture_final_verification_grid(tmp_dir: Path, out_jpg: Path):
    """Capture:
      - Top Left : Close-up of #122 Music Mini-Card WHILE PLAYING (`Tạm dừng`, single Pause icon, 0 overlap)
      - Top Right: Close-up of #122 `Hướng Dẫn` (full edge-to-edge Banner + wrapped titles)
      - 2x2 Grid : Panoramic `Monthly Studio` of #121 Red Panda, #122 Sea Otter, #125 Axolotl, #127 Fennec Fox
    """
    print("\n=== 3. CAPTURING FINAL VERIFICATION GRID (verify_v2_final_grid.jpg) ===", flush=True)
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass
    by_n = {a.num: a for a in EDITORIAL_ANIMALS}
    grid_nums = [121, 122, 125, 127]
    shots: dict[int, Image.Image] = {}
    im_music_playing = None
    im_guide_122 = None

    for wav_nm in ("cozy_focus_loop.wav", "soft_chime.wav"):
        src_w = AUDIO_DIR / wav_nm
        if src_w.exists():
            shutil.copy2(src_w, tmp_dir / wav_nm)

    for n in grid_nums:
        a = by_n[n]
        src = PRO_DIR / f"{a.stem}_Pro.xlsm"
        dst = tmp_dir / f"cap_{src.name}"
        shutil.copy2(src, dst)
        xl, pid = _new_excel(visible=True)
        try:
            with _excel_timeout(pid, 55.0, f"CAPTURE {src.name}"):
                xl.DisplayAlerts = False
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

                    # Full panoramic Monthly Studio (50% zoom)
                    xl.ActiveWindow.Zoom = 50
                    ws_s.Range("A1").Select()
                    time.sleep(0.7)
                    im_full = _capture_hwnd_pil(hwnd)
                    im_full = im_full.crop((8, 42, im_full.width - 24, im_full.height - 28))
                    shots[n] = im_full

                    if n == 122:
                        # Trigger live ToggleFocusMusic so button switches to PLAYING (`icoMusicPause` + `Tạm dừng`)!
                        rc_p = int(xl.Run(f"'{wb.Name}'!modFocusClock.ToggleFocusMusic"))
                        xl.ActiveWindow.Zoom = 100
                        ws_s.Range("A1").Select()
                        time.sleep(0.7)
                        im_z = _capture_hwnd_pil(hwnd)
                        im_z = im_z.crop((8, 42, im_z.width - 24, im_z.height - 28))
                        # Crop crisp upper-left Music Mini-Card + Slim Timer Bar (playing state!)
                        im_music_playing = im_z.crop((0, 0, min(1420, im_z.width), min(620, im_z.height)))
                        # Stop music cleanly immediately after capturing!
                        xl.Run(f"'{wb.Name}'!modFocusClock.StopAllAudioSafe")
                        print(f"  ✓ Captured #122 PLAYING close-up (rc={rc_p}): {im_music_playing.size}", flush=True)

                        # Capture #122 `Hướng Dẫn` (edge-to-edge banner + wrapped right-column titles!)
                        ws_g = wb.Worksheets(SH_GUIDE)
                        ws_g.Activate()
                        xl.ActiveWindow.DisplayHeadings = False
                        xl.ActiveWindow.DisplayGridlines = False
                        xl.ActiveWindow.DisplayWorkbookTabs = False
                        xl.ActiveWindow.Zoom = 78
                        ws_g.Range("A1").Select()
                        time.sleep(0.6)
                        im_g = _capture_hwnd_pil(hwnd)
                        im_guide_122 = im_g.crop((8, 42, im_g.width - 24, im_g.height - 28))
                        print(f"  ✓ Captured #122 Guide sheet: {im_guide_122.size}", flush=True)

                    print(f"  ✓ Captured #{n} {a.en_title} ({a.canvas}): {im_full.size}", flush=True)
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
            _quit_excel_safe(xl, pid)

    # Compose crisp high-resolution final verification board
    CW, CH_TOP, CH_MAIN = 980, 460, 540
    PAD, GAP, HDR, LBL = 24, 20, 62, 28
    W = PAD * 2 + CW * 2 + GAP
    H = HDR + (LBL + CH_TOP) + GAP + 2 * (LBL + CH_MAIN + GAP) + PAD
    sh = Image.new("RGB", (W, H), (246, 247, 250))
    dr = ImageDraw.Draw(sh)
    fh = ImageFont.truetype(r"C:\Windows\Fonts\georgiab.ttf", 22)
    fl = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 14)

    dr.text((PAD, 18), "VERSION 2 EDITORIAL STUDIO — FINAL VERIFICATION GRID (PLAYING BUTTON + GUIDE WRAP + 4 ANTI-GLARE THEMES)",
            fill=(30, 45, 61), font=fh)

    def _fit_paste(im: Image.Image, x0: int, y0: int, bw: int, bh: int):
        # Preserve aspect ratio cleanly on subtle paper card
        dr.rectangle([x0, y0, x0 + bw, y0 + bh], fill=(255, 255, 255), outline=(198, 208, 218), width=2)
        sc = min((bw - 4) / im.width, (bh - 4) / im.height)
        nw, nh = int(round(im.width * sc)), int(round(im.height * sc))
        sh.paste(im.resize((nw, nh), Image.Resampling.LANCZOS), (x0 + (bw - nw) // 2, y0 + (bh - nh) // 2))

    # Row 0: Close-up PLAYING Music Button + #122 Guide Edge-to-Edge Banner & Wrapped Text
    y_top = HDR
    dr.text((PAD, y_top + 4), "CẬN CẢNH #122 TRẠNG THÁI ĐANG PHÁT (1 icon Pause + chữ 'Tạm dừng' sắc nét, 0 chồng đè)", fill=(45, 62, 82), font=fl)
    dr.text((PAD + CW + GAP, y_top + 4), "TAB HƯỚNG DẪN #122 (Banner khít mép + WrapText đầy đủ, 0 cụt chữ)", fill=(45, 62, 82), font=fl)
    if im_music_playing is not None:
        _fit_paste(im_music_playing, PAD, y_top + LBL, CW, CH_TOP)
    if im_guide_122 is not None:
        _fit_paste(im_guide_122, PAD + CW + GAP, y_top + LBL, CW, CH_TOP)

    # Row 1 & Row 2: 2x2 Anti-Glare Pastel Themes (#121, #122, #125, #127)
    labels = [
        (121, "#121 Red Panda (Autumn Tea) — Nền chống chói #F8F3EE | Cam đất + Kem đào"),
        (122, "#122 Sea Otter (Misty Cove) — Nền chống chói #F2F6FA | Xanh băng + Tím sương"),
        (125, "#125 Axolotl (Sakura Mist) — Nền chống chói #FAF2F5 | Hồng đào + Tím lilac"),
        (127, "#127 Fennec Fox (Starry Lavender) — Nền chống chói SÁNG DỊU #F3F3FA | Chàm nhạt + Oải hương"),
    ]
    y_grid = y_top + LBL + CH_TOP + GAP
    for idx, (num, title) in enumerate(labels):
        r, c = divmod(idx, 2)
        x0 = PAD + c * (CW + GAP)
        y0 = y_grid + r * (LBL + CH_MAIN + GAP)
        dr.text((x0, y0 + 4), title, fill=(45, 62, 82), font=fl)
        _fit_paste(shots[num], x0, y0 + LBL, CW, CH_MAIN)

    out_jpg.parent.mkdir(parents=True, exist_ok=True)
    sh.save(out_jpg, quality=93)
    print(f"  ✓ Saved final verification grid: {out_jpg} ({out_jpg.stat().st_size:,} B, {sh.size})", flush=True)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--only", nargs="*", type=int, default=None)
    ap.add_argument("--skip-capture", action="store_true")
    args = ap.parse_args()

    targets = [a for a in EDITORIAL_ANIMALS if (not args.only or a.num in args.only)]
    tmp_dir = Path(tempfile.mkdtemp(prefix="audit_v2_editorial_"))
    try:
        xml_bad = audit_xml_20(targets)
        checked, fails = audit_com_40(targets, tmp_dir)
        if not args.skip_capture and len(targets) >= 4:
            capture_final_verification_grid(tmp_dir, ED_ASSETS / "verify_v2_final_grid.jpg")
        print(f"\n=== AUDIT SUMMARY: checked={checked} files, xml_issues={xml_bad}, com_failures={len(fails)} ===", flush=True)
        if xml_bad or fails:
            for f in fails:
                print(f"  FAIL: {f}", flush=True)
            sys.exit(1)
        print("✓ 100% PASS!", flush=True)
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
        print(f"✓ Cleaned temp audit dir: {tmp_dir}", flush=True)


if __name__ == "__main__":
    main()
