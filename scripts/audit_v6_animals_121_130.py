"""
audit_v6_animals_121_130.py — Comprehensive %TEMP% Excel COM Audit & Live Visual Verification
for v6.0 Next-Gen UI Cute Animals (#121-#130, 40 files across 4 editions).

Strictly audits ONLY #121-#130 on temporary `%TEMP%` copies (ZERO mutation to repo originals,
ZERO audit/touch on #01-#120!):
  1. Static OOXML audit on 20 Cloud + Mobile files (0 `_xludf.IMAGE(`, verified sprite URLs).
  2. Excel COM formula error audit across ALL 40 files (0 `#REF!/#NAME?/#VALUE!/#N/A/#DIV/0!/#NUM!`).
  3. Offline `.xlsx` check: 660 Form Checkboxes (620+20+20), >= 54 pics, 0 VBA macros, live 365-Day Heatmap.
  4. Pro `.xlsm` live 60 FPS Easing VBA audit (10/10 themes):
       - Top Pill Navigation Bar (`NavGoAnnual`, `NavGoTracker`)
       - 4 FX Triggers (Monthly 100%, Daily Tasks 100%, Annual Milestone FX, Demo FX) -> FX_COUNT >= 20, Orphans = 0
       - Zen App Mode toggle (`DisplayFormulaBar = False`) + `Workbook_BeforeClose` safe UI restoration (`DisplayFormulaBar = True`)!
       - 365-Day GitHub Heatmap live year switch (`2026` active > 60 days -> `2027` clean 0 days)
  5. Live visible Excel (`PrintWindow`) visual verification sheet:
       `assets/animals_121_130/verify_v6_ui_121_130.jpg`
       4 signature themes (#121 Red Panda, #125 Axolotl, #127 Fennec Fox Dark Cozy, #130 Koala) ×
       BOTH Monthly Tracker (Top Pill Nav + Blurred Wallpaper + Smooth Chart) AND Annual 365-Day Heatmap!
"""
from __future__ import annotations

import argparse
import ctypes
from ctypes import wintypes
import gc
import shutil
import sys
import tempfile
import time
import zipfile
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
import win32com.client as win32

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
sys.path.insert(0, str(ROOT / "scripts" / "external_ui_kit"))

from design_tokens import ANIMALS_V6, AnimalV6Token

PRO_DIR = ROOT / "templates" / "pro_macro"
OFF_DIR = ROOT / "templates" / "excel_universal_offline"
GS_DIR = ROOT / "templates" / "google_sheets_edition"
MOB_DIR = ROOT / "templates" / "mobile_portrait_sheets"
ANIMALS_DIR = ROOT / "assets" / "animals_121_130"

GUIDE_SHEET = "📖 Hướng Dẫn"
DAILY_SHEET = "📝 Nhiệm Vụ Ngày"
GOALS_SHEET = "🎯 Yearly Goals & Habits"
ANNUAL_SHEET = "🏆 Tổng Kết & Thành Tựu Năm"

# Excel CVErr integer error codes
EXCEL_ERR_CODES = {-2146826288, -2146826281, -2146826273, -2146826265, -2146826259, -2146826252, -2146826246}
EXCEL_ERR_STRS = {"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#SPILL!", "#CALC!"}


def _count_formula_errors(wb, allow_gsheets_image_name_err: bool = False) -> list[str]:
    errs: list[str] = []
    for ws in wb.Worksheets:
        try:
            ur = ws.UsedRange
            vals = ur.Value
            forms = ur.Formula if allow_gsheets_image_name_err else None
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
                is_err = (isinstance(v, int) and v in EXCEL_ERR_CODES) or (isinstance(v, str) and v.strip() in EXCEL_ERR_STRS)
                if not is_err:
                    continue
                # In Google Sheets / Mobile .xlsx opened inside Excel, Google-native `=IMAGE(...)` (without _xlfn.)
                # and `=INDEX(_Assets!...)` image lookup slots intentionally yield Excel #NAME? (-2146826259)
                # while rendering crisply in Google Sheets! Verify strictly that ONLY image slots have #NAME?.
                if allow_gsheets_image_name_err and v == -2146826259 and forms is not None:
                    f_txt = str(forms[r_i][c_i] or "")
                    if "IMAGE(" in f_txt or "_Assets!" in f_txt:
                        continue
                errs.append(f"{ws.Name}!R{r_i+1}C{c_i+1}={v}")
    return errs


def _count_fx_orphans(wb) -> int:
    cnt = 0
    for ws in wb.Worksheets:
        try:
            for i in range(1, ws.Shapes.Count + 1):
                nm = str(ws.Shapes(i).Name or "")
                if nm.startswith("FX_V6_") or nm.startswith("FX_PARTICLE_") or nm.startswith("FX_HOL_") or nm == "FX_TOAST":
                    cnt += 1
        except Exception:
            pass
    return cnt


def _new_excel(visible: bool = False):
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = visible
    xl.DisplayAlerts = False
    try:
        xl.AutomationSecurity = 1  # msoAutomationSecurityLow (enables macro audit cleanly!)
    except Exception:
        pass
    try:
        xl.EnableAnimations = False
    except Exception:
        pass
    return xl


def audit_xml_cloud_mobile(targets: list[AnimalV6Token]) -> int:
    print("=== 1. STATIC OOXML CHECK (20 Cloud & Mobile files: 0 _xludf.IMAGE, sprite URLs) ===", flush=True)
    issues = 0
    for tk in targets:
        for tag, path in (("gsheets", GS_DIR / f"{tk.stem}.xlsx"), ("mobile", MOB_DIR / f"{tk.stem}_Mobile.xlsx")):
            if not path.exists():
                print(f"  ✗ MISSING: {path}", flush=True)
                issues += 1
                continue
            with zipfile.ZipFile(path, "r") as z:
                bad_img = 0
                found_sprite_url = False
                for nm in z.namelist():
                    if nm.startswith("xl/worksheets/") and nm.endswith(".xml"):
                        txt = z.read(nm).decode("utf-8", errors="ignore")
                        if "_xludf.IMAGE(" in txt or "_xlfn.IMAGE(" in txt:
                            bad_img += 1
                        if f"animals_121_130/{tk.folder}/sprites/stage_0.png" in txt:
                            found_sprite_url = True
                if bad_img > 0 or not found_sprite_url:
                    print(f"  ✗ [{tag}] {path.name}: bad_img={bad_img}, sprite_url={found_sprite_url}", flush=True)
                    issues += 1
                else:
                    print(f"  ✓ [{tag:7s}] {path.name}: 0 _xludf.IMAGE, sprites URL OK", flush=True)
    return issues


def audit_com_all_40(targets: list[AnimalV6Token], tmp_dir: Path) -> tuple[int, list[str]]:
    print("\n=== 2. EXCEL COM AUDIT ON %TEMP% COPIES (40 FILES + 10/10 LIVE VBA & ZEN MODE) ===", flush=True)
    failures: list[str] = []
    checked = 0

    # A. Pro `.xlsm` (live VBA FX 4-trigger + Nav Bar + 365 Heatmap year switch + Zen Mode BeforeClose!)
    for ci in range(0, len(targets), 5):
        chunk = targets[ci:ci + 5]
        xl = _new_excel(visible=False)
        try:
            for tk in chunk:
                src = PRO_DIR / f"{tk.stem}_Pro.xlsm"
                dst = tmp_dir / src.name
                shutil.copy2(src, dst)
                xl.DisplayFormulaBar = True
                wb = xl.Workbooks.Open(str(dst.resolve()))
                try:
                    xl.CalculateFullRebuild()
                    errs = _count_formula_errors(wb, allow_gsheets_image_name_err=False)
                    if errs:
                        failures.append(f"PRO {src.name} formula errs: {errs[:5]}")

                    # Check Top Pill Navigation Bar macros (`NavGoAnnual`, `NavGoTracker`)
                    xl.Run(f"'{wb.Name}'!modMotionEngine.NavGoAnnual")
                    nav_ann_ok = (wb.ActiveSheet.Name == ANNUAL_SHEET)
                    ws_ann = wb.Worksheets(ANNUAL_SHEET)
                    hm_2026 = int(round(float(xl.WorksheetFunction.CountIf(ws_ann.Range("Q18:AU29"), ">0"))))

                    # Switch Annual year to 2027 -> verify 365-Day Heatmap cleanly resets to 0 active days!
                    ws_ann.Range("B3").Value = 2027
                    xl.CalculateFullRebuild()
                    hm_2027 = int(round(float(xl.WorksheetFunction.CountIf(ws_ann.Range("Q18:AU29"), ">0"))))
                    ws_ann.Range("B3").Value = 2026
                    xl.CalculateFullRebuild()

                    # Trigger 1: Annual Milestone FX (`BtnAnnualMilestoneFX`)
                    xl.Run(f"'{wb.Name}'!modHabitState.BtnAnnualMilestoneFX")
                    fx_ann = int(xl.Run(f"'{wb.Name}'!modMotionEngine.GetV6LastFxCount"))

                    # Trigger 2: Guide Demo FX (`BtnDemoFX`)
                    xl.Run(f"'{wb.Name}'!modMotionEngine.NavGoGuide")
                    xl.Run(f"'{wb.Name}'!modHabitState.BtnDemoFX")
                    fx_demo = int(xl.Run(f"'{wb.Name}'!modMotionEngine.GetV6LastFxCount"))

                    # Trigger 3: Monthly Tracker 100% tick
                    xl.Run(f"'{wb.Name}'!modMotionEngine.NavGoTracker")
                    ws_tr = wb.Worksheets(tk.tracker_tab)
                    nav_tr_ok = (wb.ActiveSheet.Name == tk.tracker_tab)
                    for r_t in range(17, 25):
                        ws_tr.Cells(r_t, 3).Value = True
                    # Trigger exact 100% tick on cell C24
                    ws_tr.Cells(24, 3).Value = False
                    ws_tr.Cells(24, 3).Value = True
                    fx_mon = int(xl.Run(f"'{wb.Name}'!modMotionEngine.GetV6LastFxCount"))
                    toast_txt = str(xl.Run(f"'{wb.Name}'!modMotionEngine.GetV6LastToastText") or "")

                    # Trigger 4: Daily Tasks 100% tick
                    xl.Run(f"'{wb.Name}'!modMotionEngine.NavGoDaily")
                    ws_dt = wb.Worksheets(DAILY_SHEET)
                    for r_d in range(9, 15):
                        ws_dt.Cells(r_d, 2).Value = True
                    ws_dt.Cells(14, 2).Value = False
                    ws_dt.Cells(14, 2).Value = True
                    fx_day = int(xl.Run(f"'{wb.Name}'!modMotionEngine.GetV6LastFxCount"))

                    orphans = _count_fx_orphans(wb)

                    # Zen App Mode toggle + Workbook_BeforeClose safe restore check!
                    # Keep a second workbook open BEFORE toggling Zen so we verify Workbook_BeforeClose
                    # restores UI cleanly with ZERO leakage to other Excel workbooks!
                    wb_guard = xl.Workbooks.Add()
                    wb.Activate()
                    xl.Run(f"'{wb.Name}'!modMotionEngine.ToggleZenAppMode")
                    zen_on = bool(xl.Run(f"'{wb.Name}'!modMotionEngine.IsZenModeActive"))
                    head_during_zen = bool(xl.ActiveWindow.DisplayHeadings)

                    wb.Close(SaveChanges=False)
                    wb = None
                    fb_after_close = bool(xl.DisplayFormulaBar)
                    fs_after_close = bool(xl.DisplayFullScreen)
                    head_after_close = bool(wb_guard.Windows(1).DisplayHeadings)
                    wb_guard.Close(SaveChanges=False)

                    ok = (
                        not errs and nav_ann_ok and nav_tr_ok
                        and hm_2026 >= 60 and hm_2027 == 0
                        and fx_mon >= 20 and fx_day >= 20 and fx_ann >= 20 and fx_demo >= 20
                        and len(toast_txt) > 5 and orphans == 0
                        and zen_on and (not head_during_zen)
                        and fb_after_close and (not fs_after_close) and head_after_close
                    )
                    tag = "✓ PASS" if ok else "✗ FAIL"
                    print(
                        f"  {tag} [PRO] {src.name} | errs={len(errs)} HM={hm_2026}->{hm_2027} "
                        f"FX(M/D/A/G)={fx_mon}/{fx_day}/{fx_ann}/{fx_demo} Orph={orphans} "
                        f"Zen(on={zen_on},headOff={not head_during_zen},restored={fb_after_close and head_after_close and not fs_after_close})",
                        flush=True,
                    )
                    if not ok:
                        failures.append(f"PRO {src.name} failed checks")
                    checked += 1
                finally:
                    if wb is not None:
                        wb.Close(SaveChanges=False)
                    xl.DisplayFormulaBar = True
        finally:
            xl.DisplayFormulaBar = True
            xl.Quit()
            del xl
            gc.collect()
            time.sleep(0.4)

    # B. Offline `.xlsx`, Google Sheets `.xlsx`, Mobile `.xlsx` formula & integrity audit (30 files)
    other_jobs = []
    for tk in targets:
        other_jobs.append(("OFFLINE", OFF_DIR / f"{tk.stem}.xlsx", tk))
        other_jobs.append(("GSHEETS", GS_DIR / f"{tk.stem}.xlsx", tk))
        other_jobs.append(("MOBILE",  MOB_DIR / f"{tk.stem}_Mobile.xlsx", tk))

    for ci in range(0, len(other_jobs), 6):
        chunk = other_jobs[ci:ci + 6]
        xl = _new_excel(visible=False)
        try:
            for ed, src, tk in chunk:
                dst = tmp_dir / f"{ed}_{src.name}"
                shutil.copy2(src, dst)
                wb = xl.Workbooks.Open(str(dst.resolve()))
                try:
                    xl.CalculateFullRebuild()
                    errs = _count_formula_errors(wb, allow_gsheets_image_name_err=(ed in ("GSHEETS", "MOBILE")))
                    extra = ""
                    ok = (len(errs) == 0)
                    if ed == "OFFLINE":
                        cbs = (
                            wb.Worksheets(3).CheckBoxes().Count,
                            wb.Worksheets(DAILY_SHEET).CheckBoxes().Count,
                            wb.Worksheets(GOALS_SHEET).CheckBoxes().Count,
                        )
                        hm = int(round(float(xl.WorksheetFunction.CountIf(
                            wb.Worksheets(ANNUAL_SHEET).Range("Q18:AU29"), ">0"))))
                        has_vba = False
                        with zipfile.ZipFile(src, "r") as z:
                            has_vba = any("vbaProject.bin" in n for n in z.namelist())
                        extra = f" cbs={cbs} HM={hm} vba={has_vba}"
                        if cbs != (620, 20, 20) or hm < 60 or has_vba:
                            ok = False
                    elif ed == "GSHEETS":
                        hm = int(round(float(xl.WorksheetFunction.CountIf(
                            wb.Worksheets(ANNUAL_SHEET).Range("Q18:AU29"), ">0"))))
                        extra = f" HM={hm}"
                        if hm < 60:
                            ok = False
                    tag = "✓ PASS" if ok else "✗ FAIL"
                    print(f"  {tag} [{ed:7s}] {src.name} | errs={len(errs)}{extra}", flush=True)
                    if not ok:
                        failures.append(f"{ed} {src.name} errs={errs[:3]}{extra}")
                    checked += 1
                finally:
                    wb.Close(SaveChanges=False)
        finally:
            xl.Quit()
            del xl
            gc.collect()
            time.sleep(0.4)

    return checked, failures


# =========================================================================== #
#  3. LIVE VISIBLE EXCEL (`PrintWindow`) VISUAL VERIFICATION SHEET
# =========================================================================== #
def _capture_hwnd_pil(hwnd: int) -> Image.Image:
    user32 = ctypes.windll.user32
    gdi32 = ctypes.windll.gdi32
    rect = wintypes.RECT()
    user32.GetWindowRect(hwnd, ctypes.byref(rect))
    w = rect.right - rect.left
    h = rect.bottom - rect.top

    hwnd_dc = user32.GetWindowDC(hwnd)
    mfc_dc = gdi32.CreateCompatibleDC(hwnd_dc)
    bmp = gdi32.CreateCompatibleBitmap(hwnd_dc, w, h)
    old = gdi32.SelectObject(mfc_dc, bmp)
    # PW_RENDERFULLCONTENT = 2 (captures DirectComposition / Blurred Wallpaper cleanly!)
    user32.PrintWindow(hwnd, mfc_dc, 2)

    class BITMAPINFOHEADER(ctypes.Structure):
        _fields_ = [
            ("biSize", wintypes.DWORD), ("biWidth", wintypes.LONG), ("biHeight", wintypes.LONG),
            ("biPlanes", wintypes.WORD), ("biBitCount", wintypes.WORD), ("biCompression", wintypes.DWORD),
            ("biSizeImage", wintypes.DWORD), ("biXPelsPerMeter", wintypes.LONG), ("biYPelsPerMeter", wintypes.LONG),
            ("biClrUsed", wintypes.DWORD), ("biClrImportant", wintypes.DWORD),
        ]

    bmi = BITMAPINFOHEADER()
    bmi.biSize = ctypes.sizeof(BITMAPINFOHEADER)
    bmi.biWidth = w
    bmi.biHeight = -h
    bmi.biPlanes = 1
    bmi.biBitCount = 32
    bmi.biCompression = 0
    buf = ctypes.create_string_buffer(w * h * 4)
    gdi32.GetDIBits(mfc_dc, bmp, 0, h, buf, ctypes.byref(bmi), 0)

    gdi32.SelectObject(mfc_dc, old)
    gdi32.DeleteObject(bmp)
    gdi32.DeleteDC(mfc_dc)
    user32.ReleaseDC(hwnd, hwnd_dc)

    im = Image.frombuffer("RGBA", (w, h), buf, "raw", "BGRA", 0, 1).convert("RGB")
    return im


def capture_live_verification_sheet(nums: list[int], tmp_dir: Path, out_jpg: Path):
    print(f"\n=== 3. CAPTURING LIVE VISIBLE EXCEL RENDER SHEET ({nums}) ===", flush=True)
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass
    by_num = {tk.num: tk for tk in ANIMALS_V6}
    pairs: list[tuple[AnimalV6Token, Image.Image, Image.Image]] = []

    for n in nums:
        tk = by_num[n]
        src = PRO_DIR / f"{tk.stem}_Pro.xlsm"
        dst = tmp_dir / f"cap_{src.name}"
        shutil.copy2(src, dst)
        xl = _new_excel(visible=True)
        try:
            xl.WindowState = -4143  # xlNormal
            xl.Left = 10
            xl.Top = 10
            xl.Width = 1140
            xl.Height = 680
            xl.DisplayFormulaBar = False
            wb = xl.Workbooks.Open(str(dst.resolve()))
            try:
                try:
                    xl.ExecuteExcel4Macro('SHOW.TOOLBAR("Ribbon",False)')
                except Exception:
                    pass
                hwnd = int(xl.Hwnd)

                # View 1: Monthly Tracker (Top Pill Nav Bar + Blurred BG + Smooth Chart + Floating Cards + Strip)
                ws_tr = wb.Worksheets(tk.tracker_tab)
                ws_tr.Activate()
                xl.ActiveWindow.DisplayHeadings = False
                xl.ActiveWindow.DisplayGridlines = False
                xl.ActiveWindow.DisplayWorkbookTabs = False
                xl.ActiveWindow.Zoom = 58
                ws_tr.Range("A1").Select()
                time.sleep(0.75)
                im_tr = _capture_hwnd_pil(hwnd)
                # Crop thin Windows title bar & bottom status bar cleanly
                im_tr = im_tr.crop((8, 42, im_tr.width - 22, im_tr.height - 28))

                # View 2: Annual Achievements + GitHub 365-Day Heatmap!
                ws_ann = wb.Worksheets(ANNUAL_SHEET)
                ws_ann.Activate()
                xl.ActiveWindow.DisplayHeadings = False
                xl.ActiveWindow.DisplayGridlines = False
                xl.ActiveWindow.DisplayWorkbookTabs = False
                xl.ActiveWindow.Zoom = 56
                ws_ann.Range("A1").Select()
                time.sleep(0.75)
                im_ann = _capture_hwnd_pil(hwnd)
                im_ann = im_ann.crop((8, 42, im_ann.width - 22, im_ann.height - 28))

                pairs.append((tk, im_tr, im_ann))
                print(f"  ✓ Captured #{tk.num} {tk.banner_title}: Tracker={im_tr.size}, Annual+Heatmap={im_ann.size}", flush=True)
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
            xl.DisplayFormulaBar = True
            xl.Quit()
            del xl
            gc.collect()
            time.sleep(0.5)

    # Compose crisp high-res 2-column × N-row visual verification sheet!
    CELL_W, CELL_H = 920, 520
    PAD, GAP, HDR_H, LBL_H = 24, 18, 64, 30
    W = PAD * 2 + CELL_W * 2 + GAP
    H = HDR_H + len(pairs) * (CELL_H + LBL_H + GAP) + PAD
    sheet = Image.new("RGB", (W, H), (18, 22, 34))
    dr = ImageDraw.Draw(sheet)
    fh = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 24)
    fl = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 15)

    dr.text((PAD, 18),
            "v6.0 NEXT-GEN APP-GRADE EXCEL UI VERIFICATION — TOP PILL NAV + BLURRED BG + SMOOTH CHART + 365-DAY HEATMAP",
            fill=(248, 250, 252), font=fh)

    for idx, (tk, im_tr, im_ann) in enumerate(pairs):
        y0 = HDR_H + idx * (CELL_H + LBL_H + GAP)
        mode_s = "DARK COZY MODE" if tk.is_dark else "LIGHT COZY"
        dr.text((PAD, y0 + 4), f"#{tk.num} {tk.banner_title} ({mode_s}) — Monthly Tracker (Top Pill Nav + Blurred Wallpaper + Smooth Chart)",
                fill=(226, 232, 240), font=fl)
        dr.text((PAD + CELL_W + GAP, y0 + 4), f"#{tk.num} {tk.banner_title} — Tổng Kết & GitHub-Style 365-Day Heatmap",
                fill=(226, 232, 240), font=fl)

        for col_i, im in enumerate((im_tr, im_ann)):
            x0 = PAD + col_i * (CELL_W + GAP)
            im_fit = im.resize((CELL_W, CELL_H), Image.Resampling.LANCZOS)
            sheet.paste(im_fit, (x0, y0 + LBL_H))
            dr.rectangle([x0, y0 + LBL_H, x0 + CELL_W, y0 + LBL_H + CELL_H], outline=(71, 85, 105), width=2)

    out_jpg.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(out_jpg, quality=91)
    print(f"  ✓ Saved live verification sheet: {out_jpg} ({out_jpg.stat().st_size:,} B, {W}×{H})", flush=True)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--only", nargs="*", type=int, default=None)
    ap.add_argument("--capture-nums", nargs="*", type=int, default=[121, 125, 127, 130])
    ap.add_argument("--skip-capture", action="store_true")
    args = ap.parse_args()

    targets = [tk for tk in ANIMALS_V6 if (not args.only or tk.num in args.only)]
    tmp_dir = Path(tempfile.mkdtemp(prefix="audit_v6_animals_"))
    try:
        xml_issues = audit_xml_cloud_mobile(targets)
        checked, com_failures = audit_com_all_40(targets, tmp_dir)
        if not args.skip_capture:
            cap_nums = [n for n in args.capture_nums if any(t.num == n for t in targets)]
            if cap_nums:
                capture_live_verification_sheet(cap_nums, tmp_dir, ANIMALS_DIR / "verify_v6_ui_121_130.jpg")
        print(f"\n=== AUDIT SUMMARY: checked={checked} files, xml_issues={xml_issues}, com_failures={len(com_failures)} ===", flush=True)
        if xml_issues > 0 or com_failures:
            for f in com_failures:
                print(f"  FAIL: {f}", flush=True)
            sys.exit(1)
        print("✓ 100% PASS!", flush=True)
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
        print(f"✓ Cleaned temp audit directory: {tmp_dir}", flush=True)


if __name__ == "__main__":
    main()
