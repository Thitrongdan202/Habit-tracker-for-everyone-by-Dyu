"""
audit_v2_editorial_121_130.py — Comprehensive %TEMP% Excel COM Audit & Live Render Verification
STRICTLY for Version 2 Editorial Studio (`templates_v2/`, #121-#130, 40 files).

ZERO touch to `templates/` (#01-#120)!
Verifies:
  1. Static OOXML check on 20 Google Sheets + Mobile files (0 `_xludf.IMAGE(`, editorial sprite URLs).
  2. Excel COM audit on `%TEMP%` copies across ALL 40 files:
       - 0 formula errors (`#REF!`, `#NAME?`, `#VALUE!`, `#N/A`, `#DIV/0!`, `#NUM!`, etc.)
       - 10/10 Pro `.xlsm` live VBA checks:
           * `SetTimer15/25/50`, `StartTimer`, `TimerTick`, `PauseTimer`, `ResetTimer`
           * `AnimateMascotSubtle` (exact 0.00pt delta before & after, 0 temporary/orphan shapes!)
           * `NavHeatmap` & `NavStudio` top bar navigation
           * `Yearly Heatmap` live year switch (`2026` > 60 active days -> `2027` == 0)
           * `ToggleZenMode` + `Workbook_BeforeClose` safe UI & timer & audio cleanup (`restored=True`)
       - 10/10 Offline `.xlsx` checks: 527 Form Checkboxes (`496+16+15`), 0 VBA macros, live Heatmap
  3. Live visible Excel (`PrintWindow`) verification sheet:
       `assets/editorial_animals_121_130/verify_v2_editorial_ui.jpg`
       3 signature themes (#121 Red Panda, #122 Sea Otter, #126 Shiba Matcha) ×
       BOTH `Monthly Studio` (Focus Clock + Mascot + Monochrome Grid + Smooth Curve) AND `Yearly Heatmap`!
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
ED_ASSETS = ROOT / "assets" / "editorial_animals_121_130"

SH_GUIDE = "Hướng Dẫn"
SH_STUDIO = "Monthly Studio"
SH_TASKS = "Focus & Tasks"
SH_GOALS = "Yearly Goals"
SH_HEATMAP = "Yearly Heatmap"

ERR_CODES = {-2146826288, -2146826281, -2146826273, -2146826265, -2146826259, -2146826252, -2146826246}
ERR_STRS = {"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#SPILL!", "#CALC!"}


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


def _get_excel_pid(xl) -> int:
    try:
        hwnd = int(xl.Hwnd)
        pid = wintypes.DWORD(0)
        ctypes.windll.user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        return int(pid.value)
    except Exception:
        return 0


def _kill_pid(pid: int, reason: str = ""):
    if pid > 0:
        if reason:
            print(f"  ! [TIMEOUT/CLEANUP] Killing EXCEL PID {pid}: {reason}", flush=True)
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
    print("\n=== 2. EXCEL COM AUDIT ON %TEMP% COPIES (ALL 40 FILES + LIVE CLOCK & MASCOT) ===", flush=True)
    failures: list[str] = []
    checked = 0

    # A. Pro `.xlsm` (55s hard timeout per file!)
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

                        # Test Nav Bar + Yearly Heatmap Year Switch (2026 -> 2027 -> 2026)
                        xl.Run(f"'{wb.Name}'!modFocusClock.NavHeatmap")
                        nav_hm_ok = (wb.ActiveSheet.Name == SH_HEATMAP)
                        ws_hm = wb.Worksheets(SH_HEATMAP)
                        hm_2026 = int(round(float(xl.WorksheetFunction.CountIf(ws_hm.Range("C13:AG24"), ">0"))))
                        ws_hm.Range("B4").Value = 2027
                        xl.CalculateFullRebuild()
                        hm_2027 = int(round(float(xl.WorksheetFunction.CountIf(ws_hm.Range("C13:AG24"), ">0"))))
                        ws_hm.Range("B4").Value = 2026
                        xl.CalculateFullRebuild()

                        # Test Focus Clock: SetTimer15 -> StartTimer -> OnFocusTick -> PauseTimer -> ResetTimer
                        xl.Run(f"'{wb.Name}'!modFocusClock.NavStudio")
                        nav_st_ok = (wb.ActiveSheet.Name == SH_STUDIO)
                        ws_s = wb.Worksheets(SH_STUDIO)
                        xl.Run(f"'{wb.Name}'!modFocusClock.SetTimer15")
                        t_set = str(ws_s.Range("C5").Value)
                        xl.Run(f"'{wb.Name}'!modFocusClock.StartTimer")
                        running_ok = bool(xl.Run(f"'{wb.Name}'!modFocusClock.IsTimerRunning"))
                        xl.Run(f"'{wb.Name}'!modFocusClock.OnFocusTick")
                        t_tick = str(ws_s.Range("C5").Value)
                        xl.Run(f"'{wb.Name}'!modFocusClock.PauseTimer")
                        paused_ok = not bool(xl.Run(f"'{wb.Name}'!modFocusClock.IsTimerRunning"))
                        xl.Run(f"'{wb.Name}'!modFocusClock.ResetTimer")
                        t_rst = str(ws_s.Range("C5").Value)
                        clock_ok = (t_set == "15:00" and running_ok and t_tick == "14:59" and paused_ok and t_rst == "15:00")

                        # Test AnimateMascotSubtle: exact geometry delta < 0.01pt + 0 orphan shapes!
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
                        for r_t in range(18, 26):
                            ws_s.Cells(r_t, 3).Value = True
                        ws_s.Cells(25, 3).Value = False
                        ws_s.Cells(25, 3).Value = True
                        cnt_after2 = ws_s.Shapes.Count
                        mascot_ok = (cnt_before == cnt_after == cnt_after2) and (delta < 0.01)

                        # Test Zen Mode + StopFocusTimer + Workbook_BeforeClose safe UI restore!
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
                              and clock_ok and mascot_ok and zen_on and head_off and restored)
                        tag = "✓ PASS" if ok else "✗ FAIL"
                        print(
                            f"  {tag} [PRO] {src.name} | errs={len(errs)} HM={hm_2026}->{hm_2027} "
                            f"Clock({t_set}->{t_tick}->{t_rst},ok={clock_ok}) Mascot(0_orph={mascot_ok},d={delta:.3f}) "
                            f"Zen(on={zen_on},restored={restored})",
                            flush=True,
                        )
                        if not ok:
                            failures.append(f"PRO {src.name} failed (errs={errs[:2]}, clock={clock_ok}, mascot={mascot_ok}, zen={restored})")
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

    # B. Offline, Google Sheets, Mobile (30 files, 55s hard timeout per file!)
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


def capture_verify_sheet(nums: list[int], tmp_dir: Path, out_jpg: Path):
    print(f"\n=== 3. CAPTURING LIVE EDITORIAL EXCEL VERIFICATION ({nums}) ===", flush=True)
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass
    by_n = {a.num: a for a in EDITORIAL_ANIMALS}
    pairs = []

    for n in nums:
        a = by_n[n]
        src = PRO_DIR / f"{a.stem}_Pro.xlsm"
        dst = tmp_dir / f"cap_{src.name}"
        shutil.copy2(src, dst)
        xl, pid = _new_excel(visible=True)
        try:
            with _excel_timeout(pid, 55.0, f"CAPTURE {src.name}"):
                xl.DisplayAlerts = False
                xl.WindowState = -4143
                xl.Left, xl.Top, xl.Width, xl.Height = 10, 10, 1140, 680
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
                    xl.ActiveWindow.Zoom = 62
                    ws_s.Range("A1").Select()
                    time.sleep(0.7)
                    im_st = _capture_hwnd_pil(hwnd)
                    im_st = im_st.crop((8, 42, im_st.width - 22, im_st.height - 28))

                    ws_h = wb.Worksheets(SH_HEATMAP)
                    ws_h.Activate()
                    xl.ActiveWindow.DisplayHeadings = False
                    xl.ActiveWindow.DisplayGridlines = False
                    xl.ActiveWindow.DisplayWorkbookTabs = False
                    xl.ActiveWindow.Zoom = 70
                    ws_h.Range("A1").Select()
                    time.sleep(0.7)
                    im_hm = _capture_hwnd_pil(hwnd)
                    im_hm = im_hm.crop((8, 42, im_hm.width - 22, im_hm.height - 28))

                    pairs.append((a, im_st, im_hm))
                    print(f"  ✓ Captured #{a.num} {a.en_title}: Studio={im_st.size}, Heatmap={im_hm.size}", flush=True)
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

    CW, CH = 940, 540
    PAD, GAP, HDR, LBL = 24, 18, 62, 28
    W = PAD * 2 + CW * 2 + GAP
    H = HDR + len(pairs) * (CH + LBL + GAP) + PAD
    sh = Image.new("RGB", (W, H), (249, 248, 246))
    dr = ImageDraw.Draw(sh)
    fh = ImageFont.truetype(r"C:\Windows\Fonts\georgiab.ttf", 22)
    fl = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 14)

    dr.text((PAD, 18), "VERSION 2 EDITORIAL HABIT & FOCUS STUDIO — LIVE EXCEL UI VERIFICATION (#121, #122, #126)", fill=(45, 42, 38), font=fh)
    for idx, (a, im_st, im_hm) in enumerate(pairs):
        y0 = HDR + idx * (CH + LBL + GAP)
        dr.text((PAD, y0 + 4), f"#{a.num} {a.en_title} ({a.en_sub}) — Monthly Studio (Focus Clock + Mascot + Monochrome Grid)", fill=(60, 55, 50), font=fl)
        dr.text((PAD + CW + GAP, y0 + 4), f"#{a.num} {a.en_title} — Yearly Heatmap (365-Day Monochrome Discipline Map)", fill=(60, 55, 50), font=fl)
        for ci, im in enumerate((im_st, im_hm)):
            x0 = PAD + ci * (CW + GAP)
            sh.paste(im.resize((CW, CH), Image.Resampling.LANCZOS), (x0, y0 + LBL))
            dr.rectangle([x0, y0 + LBL, x0 + CW, y0 + LBL + CH], outline=(210, 205, 198), width=2)

    out_jpg.parent.mkdir(parents=True, exist_ok=True)
    sh.save(out_jpg, quality=92)
    print(f"  ✓ Saved editorial UI verification sheet: {out_jpg} ({out_jpg.stat().st_size:,} B)", flush=True)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--only", nargs="*", type=int, default=None)
    ap.add_argument("--capture-nums", nargs="*", type=int, default=[121, 122, 126])
    ap.add_argument("--skip-capture", action="store_true")
    args = ap.parse_args()

    targets = [a for a in EDITORIAL_ANIMALS if (not args.only or a.num in args.only)]
    tmp_dir = Path(tempfile.mkdtemp(prefix="audit_v2_editorial_"))
    try:
        xml_bad = audit_xml_20(targets)
        checked, fails = audit_com_40(targets, tmp_dir)
        if not args.skip_capture:
            caps = [n for n in args.capture_nums if any(a.num == n for a in targets)]
            if caps:
                capture_verify_sheet(caps, tmp_dir, ED_ASSETS / "verify_v2_editorial_ui.jpg")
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
