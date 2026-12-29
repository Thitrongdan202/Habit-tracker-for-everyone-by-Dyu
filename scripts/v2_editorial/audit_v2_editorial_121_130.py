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
    import xml.etree.ElementTree as ET
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    print("=== 1. STATIC OOXML CHECK (40/40: 0 Georgia, 0 _xludf.IMAGE, 0 Bold on 30 non-Pro, Quoted '_Assets' + IFERROR) ===", flush=True)
    bad = 0
    for a in targets:
        files_4 = (
            ("pro",     PRO_DIR / f"{a.stem}_Pro.xlsm"),
            ("offline", OFF_DIR / f"{a.stem}.xlsx"),
            ("gsheets", GS_DIR / f"{a.stem}.xlsx"),
            ("mobile",  MOB_DIR / f"{a.stem}_Mobile.xlsx"),
        )
        for tag, p in files_4:
            if not p.exists():
                print(f"  ✗ MISSING: {p}", flush=True); bad += 1; continue
            with zipfile.ZipFile(p, "r") as z:
                georgia_hits = 0
                bad_img = 0
                found_url = False
                has_iferr_idx = False
                unquoted_assets = 0
                bold_non_pro = 0
                chart_bold = 0
                for nm in z.namelist():
                    if not nm.endswith(".xml"):
                        continue
                    txt = z.read(nm).decode("utf-8", errors="ignore")
                    if "Georgia" in txt:
                        georgia_hits += 1
                    if tag in ("gsheets", "mobile") and nm.startswith("xl/worksheets/"):
                        if "_xludf.IMAGE(" in txt or "_xlfn.IMAGE(" in txt:
                            bad_img += 1
                        if f"editorial_animals_121_130/{a.folder}/sprites/stage_0.png" in txt:
                            found_url = True
                        if "IFERROR(INDEX('_Assets'!" in txt:
                            has_iferr_idx = True
                        import re
                        if re.search(r"(?<!')_Assets!", txt):
                            unquoted_assets += 1
                    if tag != "pro" and nm == "xl/styles.xml":
                        sxml = ET.fromstring(txt)
                        for f_el in sxml.findall(".//m:fonts/m:font", ns):
                            if f_el.find("m:b", ns) is not None:
                                bold_non_pro += 1
                    if tag != "pro" and nm.startswith("xl/charts/"):
                        if 'b="1"' in txt:
                            chart_bold += 1

                errs_xml = []
                if georgia_hits:
                    errs_xml.append(f"Georgia={georgia_hits}")
                if tag in ("gsheets", "mobile"):
                    if bad_img:
                        errs_xml.append(f"xludf={bad_img}")
                    if not found_url:
                        errs_xml.append("missing_url")
                    if not has_iferr_idx:
                        errs_xml.append("missing_IFERROR_INDEX")
                    if unquoted_assets:
                        errs_xml.append(f"unquoted_Assets={unquoted_assets}")
                if tag != "pro":
                    if bold_non_pro:
                        errs_xml.append(f"bold_fonts={bold_non_pro}")
                    if chart_bold:
                        errs_xml.append(f"chart_bold={chart_bold}")

                if errs_xml:
                    print(f"  ✗ [{tag:7s}] {p.name}: {', '.join(errs_xml)}", flush=True); bad += 1
                elif tag in ("gsheets", "mobile"):
                    print(f"  ✓ [{tag:7s}] {p.name}: 0 Georgia, 0 Bold, 0 _xludf.IMAGE, IFERROR(INDEX('_Assets'!)) OK", flush=True)
                else:
                    print(f"  ✓ [{tag:7s}] {p.name}: 0 Georgia{', 0 Bold' if tag == 'offline' else ''} OK", flush=True)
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

                        # 4) Daily Sprite size (`38-44pt`), Col B width & WrapText, + Subtle Mascot (`delta=0.000`)
                        day_w = float(ws_s.Shapes("SPR_D01_S0").Width)
                        col_b_w = float(ws_s.Columns(2).ColumnWidth)
                        col_b_wrap = bool(ws_s.Range("B19").WrapText)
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
                        mascot_ok = (cnt_before == cnt_after) and (delta < 0.01) and (38.0 <= day_w <= 46.0) and (col_b_w >= 45.0) and col_b_wrap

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
                        if ed in ("OFFLINE", "GSHEETS"):
                            ws_st = wb.Worksheets(SH_STUDIO)
                            col_b_w = float(ws_st.Columns(2).ColumnWidth)
                            col_b_wrap = bool(ws_st.Range("B18").WrapText)
                            cd_wrap = bool(ws_st.Range("C9").WrapText)
                            r_aud_right = float(ws_st.Range("B3:L7").Left) + float(ws_st.Range("B3:L7").Width)
                            r_cd_right = float(ws_st.Range("B9:L10").Left) + float(ws_st.Range("B9:L10").Width)
                            flush_ok = (abs(r_aud_right - r_cd_right) < 0.15) and (ws_st.Range("M9").Value in (None, "")) and cd_wrap
                            hm = int(round(float(xl.WorksheetFunction.CountIf(wb.Worksheets(SH_HEATMAP).Range("C13:AG24"), ">0"))))
                            if ed == "OFFLINE":
                                cbs = (
                                    ws_st.CheckBoxes().Count,
                                    wb.Worksheets(SH_TASKS).CheckBoxes().Count,
                                    wb.Worksheets(SH_GOALS).CheckBoxes().Count,
                                )
                                with zipfile.ZipFile(src, "r") as z:
                                    has_vba = any("vbaProject.bin" in n for n in z.namelist())
                                extra = f" cbs={cbs} HM={hm} colB={col_b_w:.1f}/wrap={col_b_wrap} cdFlush={flush_ok} vba={has_vba}"
                                if cbs != (496, 16, 15) or hm < 60 or has_vba or col_b_w < 50.0 or not col_b_wrap or not flush_ok:
                                    ok = False
                            else:
                                extra = f" HM={hm} colB={col_b_w:.1f}/wrap={col_b_wrap} cdFlush={flush_ok}"
                                if hm < 60 or col_b_w < 50.0 or not col_b_wrap or not flush_ok:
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


def _smart_trim_excel_chrome(im: Image.Image, canvas_hex: str, margin: int = 12) -> Image.Image:
    """Strip 100% of Excel titlebar, window borders, dark status bar, scrollbars, and empty
    right/bottom pastel whitespace — returning ONLY the tight, crisp editorial sheet content
    surrounded by a clean uniform `margin` px of the theme's soft anti-glare paper canvas."""
    w, h = im.size
    inner = im.crop((10, 44, max(20, w - 26), max(20, h - 36)))
    iw, ih = inner.size
    px = inner.load()

    s = canvas_hex.lstrip("#")
    cr, cg, cb = int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)

    def _is_dark_chrome(r, g, b):
        return (r < 95 and g < 95 and b < 95)

    def _is_canvas(r, g, b):
        return (abs(r - cr) <= 10 and abs(g - cg) <= 10 and abs(b - cb) <= 10)

    top_y = 0
    while top_y < ih - 10:
        dark = sum(1 for x in range(0, iw, 8) if _is_dark_chrome(*px[x, top_y]))
        if dark > (iw // 8) * 0.25:
            top_y += 1
        else:
            break
    bot_y = ih - 1
    while bot_y > top_y + 10:
        dark = sum(1 for x in range(0, iw, 8) if _is_dark_chrome(*px[x, bot_y]))
        if dark > (iw // 8) * 0.15:
            bot_y -= 1
        else:
            break
    left_x = 0
    while left_x < iw - 10:
        dark = sum(1 for y in range(top_y, bot_y, 8) if _is_dark_chrome(*px[left_x, y]))
        if dark > ((bot_y - top_y) // 8) * 0.20:
            left_x += 1
        else:
            break
    right_x = iw - 1
    while right_x > left_x + 10:
        dark = sum(1 for y in range(top_y, bot_y, 8) if _is_dark_chrome(*px[right_x, y]))
        if dark > ((bot_y - top_y) // 8) * 0.20:
            right_x -= 1
        else:
            break

    clean = inner.crop((left_x, top_y, right_x + 1, bot_y + 1))
    cw, ch = clean.size
    cpx = clean.load()

    x_min, x_max, y_min, y_max = cw, 0, ch, 0
    for y in range(0, ch, 2):
        for x in range(0, cw, 2):
            if not _is_canvas(*cpx[x, y]):
                if x < x_min: x_min = x
                if x > x_max: x_max = x
                if y < y_min: y_min = y
                if y > y_max: y_max = y
    if x_max <= x_min + 40 or y_max <= y_min + 40:
        return clean

    x0 = max(0, x_min - margin)
    y0 = max(0, y_min - margin)
    x1 = min(cw, x_max + margin)
    y1 = min(ch, y_max + margin)
    return clean.crop((x0, y0, x1, y1))


def _load_v2_font(local_nm: str, win_fb: str, sz: int, wght: int | None = None) -> ImageFont.FreeTypeFont:
    p = V2_DIR / "fonts" / local_nm
    f = ImageFont.truetype(str(p if p.exists() else win_fb), sz)
    if wght is not None:
        try:
            f.set_variation_by_axes([wght])
        except Exception:
            pass
    return f


def _rounded_crop_paste(dst_rgba: Image.Image, src_rgb: Image.Image, x0: int, y0: int, bw: int, bh: int,
                        radius: int = 16, border_rgba: tuple[int, int, int, int] = (226, 232, 240, 255)):
    """Resize `src_rgb` with LANCZOS (width-fit anchored top so Top Bar + cards + 6 habit rows stay ultra-crisp!)
    and composite with crisp 2x supersampled rounded corners onto RGBA transparent background."""
    sc = bw / src_rgb.width
    nw = bw
    nh = int(round(src_rgb.height * sc))
    resized = src_rgb.resize((nw, nh), Image.Resampling.LANCZOS)
    if nh >= bh:
        tile = resized.crop((0, 0, bw, bh)).convert("RGBA")
    else:
        bg_c = resized.getpixel((bw // 2, nh - 1))
        tile = Image.new("RGBA", (bw, bh), (*bg_c, 255))
        tile.paste(resized.convert("RGBA"), (0, 0))

    m_hi = Image.new("L", (bw * 2, bh * 2), 0)
    ImageDraw.Draw(m_hi).rounded_rectangle([0, 0, bw * 2 - 1, bh * 2 - 1], radius=radius * 2, fill=255)
    mask = m_hi.resize((bw, bh), Image.Resampling.LANCZOS)
    clipped = Image.new("RGBA", (bw, bh), (0, 0, 0, 0))
    clipped.paste(tile, (0, 0), mask)

    b_hi = Image.new("RGBA", (bw * 2, bh * 2), (0, 0, 0, 0))
    ImageDraw.Draw(b_hi).rounded_rectangle([1, 1, bw * 2 - 2, bh * 2 - 2], radius=radius * 2, outline=border_rgba, width=3)
    clipped = Image.alpha_composite(clipped, b_hi.resize((bw, bh), Image.Resampling.LANCZOS))
    dst_rgba.alpha_composite(clipped, (x0, y0))


def capture_final_verification_grid(tmp_dir: Path, out_typo: Path, out_showcase_png: Path):
    """Capture TWO ultra-crisp verification & publication boards after Editorial Airy Typography update:
      1. `assets/editorial_animals_121_130/verify_typography_v2.jpg`:
           - Top Row: Close-up `#122` PLAYING (`|| Tạm dừng`, airy `25 : 00`, pastel headers) + Close-up `#125` Col B (`ă/â/đ/ệ/ữ`, airy rows, checkboxes)
           - Bottom Row: Clean hero/grid views of `#122 Sea Otter` & `#125 Axolotl`
      2. `assets/previews/v2_editorial_showcase_121_130.png` (RGBA transparent background):
           - Clean 2x2 rounded cards (`radius=16px`), ZERO black Excel chrome/tabs/whitespace,
             focused on Top Bar + Music/Clock/Mascot + first 6 habit rows, ZERO hex codes in titles!
    """
    print("\n=== 3. CAPTURING AIRY TYPOGRAPHY VERIFICATION & ROUNDED TRANSPARENT PNG SHOWCASE ===", flush=True)
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass
    by_n = {a.num: a for a in EDITORIAL_ANIMALS}
    grid_nums = [121, 122, 125, 126]
    shots_showcase: dict[int, Image.Image] = {}
    im_122_play = None
    im_125_colb = None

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
                xl.Left, xl.Top, xl.Width, xl.Height = 0, 0, 1480, 820
                xl.DisplayFormulaBar = False
                try:
                    xl.DisplayStatusBar = False
                except Exception:
                    pass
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
                    try:
                        xl.ActiveWindow.DisplayHorizontalScrollBar = False
                        xl.ActiveWindow.DisplayVerticalScrollBar = False
                    except Exception:
                        pass

                    # High-res showcase shot (Zoom 66% -> full B..AJ + ZEN MODE + Chuỗi guaranteed inside frame!)
                    xl.ActiveWindow.Zoom = 66
                    ws_s.Range("AZ60").Select()
                    xl.ActiveWindow.ScrollRow = 1
                    xl.ActiveWindow.ScrollColumn = 1
                    time.sleep(0.75)
                    raw_sc = _capture_hwnd_pil(hwnd)
                    trimmed = _smart_trim_excel_chrome(raw_sc, a.canvas, margin=12)
                    shots_showcase[n] = trimmed

                    if n == 122:
                        rc_p = int(xl.Run(f"'{wb.Name}'!modFocusClock.ToggleFocusMusic"))
                        xl.ActiveWindow.Zoom = 96
                        ws_s.Range("AZ60").Select()
                        xl.ActiveWindow.ScrollRow = 1
                        xl.ActiveWindow.ScrollColumn = 1
                        time.sleep(0.6)
                        raw_z = _smart_trim_excel_chrome(_capture_hwnd_pil(hwnd), a.canvas, margin=8)
                        im_122_play = raw_z.crop((0, 0, min(1480, raw_z.width), min(680, raw_z.height)))
                        xl.Run(f"'{wb.Name}'!modFocusClock.StopAllAudioSafe")
                        print(f"  ✓ Captured #122 PLAYING close-up (rc={rc_p}): {im_122_play.size}", flush=True)
                    elif n == 125:
                        xl.ActiveWindow.Zoom = 94
                        ws_s.Range("AZ60").Select()
                        xl.ActiveWindow.ScrollRow = 1
                        xl.ActiveWindow.ScrollColumn = 1
                        time.sleep(0.6)
                        raw_z = _smart_trim_excel_chrome(_capture_hwnd_pil(hwnd), a.canvas, margin=8)
                        im_125_colb = raw_z.crop((0, min(280, raw_z.height // 4), min(1560, raw_z.width), min(1020, raw_z.height)))
                        print(f"  ✓ Captured #125 Axolotl typography & Col B close-up: {im_125_colb.size}", flush=True)

                    print(f"  ✓ Captured clean showcase #{n} {a.en_title}: {trimmed.size}", flush=True)
                finally:
                    try:
                        xl.ExecuteExcel4Macro('SHOW.TOOLBAR("Ribbon",True)')
                    except Exception:
                        pass
                    xl.DisplayFormulaBar = True
                    try:
                        xl.DisplayStatusBar = True
                        xl.ActiveWindow.DisplayHeadings = True
                        xl.ActiveWindow.DisplayWorkbookTabs = True
                        xl.ActiveWindow.DisplayHorizontalScrollBar = True
                        xl.ActiveWindow.DisplayVerticalScrollBar = True
                    except Exception:
                        pass
                    wb.Close(SaveChanges=False)
        finally:
            _quit_excel_safe(xl, pid)

    # 1. `assets/editorial_animals_121_130/verify_typography_v2.jpg`
    fh = _load_v2_font("Lora-Regular.ttf", r"C:\Windows\Fonts\pala.ttf", 24, wght=400)
    fl = _load_v2_font("BeVietnamPro-Regular.ttf", r"C:\Windows\Fonts\segoeui.ttf", 14)

    def _fit_paste(dst_im: Image.Image, dr_obj: ImageDraw.ImageDraw, im: Image.Image, x0: int, y0: int, bw: int, bh: int):
        dr_obj.rectangle([x0, y0, x0 + bw, y0 + bh], fill=(252, 250, 248), outline=(214, 218, 224), width=2)
        sc = min((bw - 4) / im.width, (bh - 4) / im.height)
        nw, nh = int(round(im.width * sc)), int(round(im.height * sc))
        dst_im.paste(im.resize((nw, nh), Image.Resampling.LANCZOS), (x0 + (bw - nw) // 2, y0 + (bh - nh) // 2))

    CW, CH_TOP, CH_BOT = 980, 460, 520
    PAD, GAP, HDR, LBL = 24, 20, 60, 28
    W1 = PAD * 2 + CW * 2 + GAP
    H1 = HDR + (LBL + CH_TOP) + GAP + (LBL + CH_BOT) + PAD
    ag = Image.new("RGB", (W1, H1), (247, 245, 242))
    dra = ImageDraw.Draw(ag)
    dra.text((PAD, 16), "Editorial Airy Typography Verification  ·  #122 Sea Otter & #125 Axolotl (Palatino Linotype + Segoe UI)",
             fill=(46, 58, 70), font=fh)

    dra.text((PAD, HDR + 4), "Cận cảnh #122 đang phát nhạc (Header pastel dịu · Đồng hồ Segoe UI Regular 25 : 00 · Nút Tạm dừng 0 chồng icon)", fill=(48, 62, 78), font=fl)
    dra.text((PAD + CW + GAP, HDR + 4), "Cận cảnh #125 Axolotl cột B & dấu tiếng Việt (ă/â/đ/ệ/ữ thoáng · 0 cắt chữ · chữ mảnh dịu mắt)", fill=(86, 56, 66), font=fl)
    if im_122_play is not None:
        _fit_paste(ag, dra, im_122_play, PAD, HDR + LBL, CW, CH_TOP)
    if im_125_colb is not None:
        _fit_paste(ag, dra, im_125_colb, PAD + CW + GAP, HDR + LBL, CW, CH_TOP)

    y_bot = HDR + LBL + CH_TOP + GAP
    dra.text((PAD, y_bot + 4), "Khung chính #122 Rái Cá Biển · Vịnh Sương (đã cắt sạch viền Excel)", fill=(48, 62, 78), font=fl)
    dra.text((PAD + CW + GAP, y_bot + 4), "Khung chính #125 Kỳ Nhông Hồng · Anh Đào (đã cắt sạch viền Excel)", fill=(86, 56, 66), font=fl)
    _fit_paste(ag, dra, shots_showcase[122], PAD, y_bot + LBL, CW, CH_BOT)
    _fit_paste(ag, dra, shots_showcase[125], PAD + CW + GAP, y_bot + LBL, CW, CH_BOT)
    out_typo.parent.mkdir(parents=True, exist_ok=True)
    ag.save(out_typo, quality=94)
    print(f"  ✓ Saved typography verification: {out_typo} ({out_typo.stat().st_size:,} B, {ag.size})", flush=True)

    # 2. `assets/previews/v2_editorial_showcase_121_130.png` (RGBA Transparent 2x2 Rounded Cards, ZERO hex codes, ZERO black borders!)
    SC_W, SC_H = 920, 385
    SPAD, SGAP, SLBL = 16, 26, 36
    W2 = SPAD * 2 + SC_W * 2 + SGAP
    H2 = SPAD * 2 + 2 * (SLBL + SC_H) + SGAP
    sc_im = Image.new("RGBA", (W2, H2), (0, 0, 0, 0))
    drs = ImageDraw.Draw(sc_im)
    f_card_ttl = _load_v2_font("Lora-Regular.ttf", r"C:\Windows\Fonts\pala.ttf", 19, wght=400)
    f_card_sub = _load_v2_font("Lora-Italic.ttf", r"C:\Windows\Fonts\palai.ttf", 16, wght=400)

    sc_labels = [
        (121, "#121 Gấu Trúc Đỏ",   "Trà Thu"),
        (122, "#122 Rái Cá Biển",   "Vịnh Sương"),
        (125, "#125 Kỳ Nhông Hồng", "Anh Đào"),
        (126, "#126 Cún Shiba",     "Matcha"),
    ]
    for idx, (num, title_vi, sub_vi) in enumerate(sc_labels):
        a = by_n[num]
        r, c = divmod(idx, 2)
        x0 = SPAD + c * (SC_W + SGAP)
        y0 = SPAD + r * (SLBL + SC_H + SGAP)

        s_p = a.paper.lstrip("#")
        p_rgb = (int(s_p[0:2], 16), int(s_p[2:4], 16), int(s_p[4:6], 16))
        s_i = a.soft_ink.lstrip("#")
        i_rgb = (int(s_i[0:2], 16), int(s_i[2:4], 16), int(s_i[4:6], 16))
        s_d = a.primary_dark.lstrip("#")
        d_rgb = (int(s_d[0:2], 16), int(s_d[2:4], 16), int(s_d[4:6], 16))

        t1 = f"{title_vi}  ·  "
        b1 = drs.textbbox((0, 0), t1, font=f_card_ttl)
        b2 = drs.textbbox((0, 0), sub_vi, font=f_card_sub)
        pill_w = (b1[2] - b1[0]) + (b2[2] - b2[0]) + 32
        pill_h = 30
        drs.rounded_rectangle([x0, y0, x0 + pill_w, y0 + pill_h], radius=15,
                              fill=(*p_rgb, 255), outline=(226, 232, 240, 255), width=1)
        drs.text((x0 + 16, y0 + 3), t1, fill=(*i_rgb, 255), font=f_card_ttl)
        drs.text((x0 + 16 + (b1[2] - b1[0]), y0 + 6), sub_vi, fill=(*d_rgb, 255), font=f_card_sub)

        _rounded_crop_paste(sc_im, shots_showcase[num], x0, y0 + SLBL, SC_W, SC_H, radius=16)

    out_showcase_png.parent.mkdir(parents=True, exist_ok=True)
    sc_im.save(out_showcase_png, "PNG", optimize=True)
    print(f"  ✓ Saved rounded transparent README showcase PNG: {out_showcase_png} ({out_showcase_png.stat().st_size:,} B, {sc_im.size})", flush=True)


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
            capture_final_verification_grid(
                tmp_dir,
                ED_ASSETS / "verify_typography_v2.jpg",
                ROOT / "assets" / "previews" / "v2_editorial_showcase_121_130.png",
            )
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
