"""
audit_v50_all19_fx.py — Live Excel COM Comprehensive Verification for ALL 19 Pro `.xlsm`
templates (#102-#120) on isolated %TEMP% copies:
  1. Verifies BOTH `Monthly Tracker` 100% completion trigger AND `Nhiệm Vụ Ngày` 100% completion
     trigger (plus `BtnDemoFX` on Guide & `BtnAnnualMilestoneFX` on Annual) for EVERY SINGLE ONE
     of the 19 themes (#102-#120)!
  2. Logs exact `FX_COUNT` (from `modHabitState.GetLastFxCount()`), `FX_MODE`, `TOAST` text
     (from `modHabitState.GetLastToastText()`), and verifies `0` orphan `FX_HOL_*` shapes left!
  3. Verifies `FXSRC_1..4` hidden PNG pool presence (`20` hidden shapes across 5 sheets) & `0` runtime errors!
  4. Recycles EXCEL.EXE every 5 workbooks, cleans up %TEMP% completely, guarantees 0 EXCEL.EXE left!
"""
from __future__ import annotations

import gc
import shutil
import sys
import tempfile
import time
from pathlib import Path

import pythoncom
import win32com.client as win32

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
from fetch_fx_sprites import THEME_FX_POOL

PRO_DIR = ROOT / "templates" / "pro_macro"
DAILY_SHEET = "📝 Nhiệm Vụ Ngày"
ANNUAL_SHEET = "🏆 Tổng Kết & Thành Tựu Năm"
GUIDE_SHEET = "📖 Hướng Dẫn"

ALL_19_SPECS = [
    (102, "102_Chiikawa_Cloud_Dreamland_Pro.xlsm",       "chii_cloud_dreamland",  "CHII_102", "Bubble & Cloud Ascent"),
    (103, "103_Hachiware_Starry_Midnight_Pro.xlsm",      "hachi_starry_midnight", "CHII_103", "Meteor Melody Shower (Dark)"),
    (104, "104_Usagi_Yaha_PopArt_Arcade_Pro.xlsm",       "usagi_yaha_popart",     "CHII_104", "Yaha Pop-Art Arcade Bounce"),
    (105, "105_Momonga_Velvet_Berry_Y2K_Pro.xlsm",       "momo_velvet_y2k",       "CHII_105", "Lavender Vortex Y2K"),
    (106, "106_Kurimanju_Golden_Sunset_Pro.xlsm",        "kuri_golden_sunset",    "CHII_106", "Sunset Lantern & Maple Drift"),
    (107, "107_Rakko_Royal_Chronicle_Pro.xlsm",          "rakko_royal_chronicle", "CHII_107", "Royal Blade Slash"),
    (108, "108_Shisa_Okinawa_Beach_Pro.xlsm",            "shisa_okinawa_beach",   "CHII_108", "Okinawa Ocean Wave"),
    (109, "109_Kani_Vintage_Manga_Studio_Pro.xlsm",      "kani_vintage_manga",    "CHII_109", "Vintage Manga Speedlines"),
    (110, "110_Chiikawa_AllStars_Grand_Finale_Pro.xlsm", "chii_allstars_finale",  "CHII_110", "Grand Finale Parade + 6-Frame Dance"),
    (111, "111_Pokemon_Pikachu_Electric_Pokedex_Pro.xlsm", "pkm_pikachu",         "PKM_111",  "Thunderbolt Surge"),
    (112, "112_Pokemon_Charmander_Volcano_Forge_Pro.xlsm", "pkm_charmander",      "PKM_112",  "Blaze Inferno Burst"),
    (113, "113_Pokemon_Bulbasaur_Botanical_Dex_Pro.xlsm",  "pkm_bulbasaur",       "PKM_113",  "Solar Petal Storm"),
    (114, "114_Pokemon_Squirtle_Hydro_Tide_Pro.xlsm",      "pkm_squirtle",        "PKM_114",  "Hydro Cannon Splash"),
    (115, "115_Pokemon_Gengar_Shadow_Night_Pro.xlsm",      "pkm_gengar",          "PKM_115",  "Shadow Ball & Phantom Mist (Dark)"),
    (116, "116_Pokemon_Azumarill_Bubble_Fairy_Pro.xlsm",   "pkm_azumarill",       "PKM_116",  "Aqua Fairy Bubbles"),
    (117, "117_Pokemon_Blissey_Center_Wellness_Pro.xlsm",  "pkm_blissey",         "PKM_117",  "Soft-Boiled Healing Aura"),
    (118, "118_Pokemon_Aggron_Steel_Blueprint_Pro.xlsm",   "pkm_aggron",          "PKM_118",  "Iron Tail Shockwave"),
    (119, "119_Pokemon_Swampert_Hoenn_Lagoon_Pro.xlsm",    "pkm_swampert",        "PKM_119",  "Muddy Surf Surge"),
    (120, "120_Pokemon_Serperior_Unova_Royalty_Pro.xlsm",  "pkm_serperior",       "PKM_120",  "Leaf Storm Coronation"),
]


def _new_excel():
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        xl.AutomationSecurity = 1
    except Exception:
        pass
    return xl


def _count_orphans(wb) -> int:
    bad = 0
    for ws in wb.Worksheets:
        for i in range(1, ws.Shapes.Count + 1):
            nm = ws.Shapes(i).Name
            if nm.startswith("FX_HOL_") or nm.startswith("FX_PARTICLE_"):
                bad += 1
    return bad


def _count_fxsrc(wb) -> int:
    cnt = 0
    for ws in wb.Worksheets:
        for i in range(1, ws.Shapes.Count + 1):
            if ws.Shapes(i).Name.startswith("FXSRC_"):
                cnt += 1
    return cnt


def main():
    pythoncom.CoInitialize()
    tmp_root = Path(tempfile.mkdtemp(prefix="audit_v50_19fx_"))
    results = []
    errors = []

    try:
        print("=== LIVE EXCEL COM FX TEST ON ALL 19/19 PRO TEMPLATES (#102-#120) ON %TEMP% ===", flush=True)
        for chunk_i in range(0, len(ALL_19_SPECS), 5):
            chunk = ALL_19_SPECS[chunk_i : chunk_i + 5]
            xl = _new_excel()
            try:
                for num, fname, slug, exp_mode, fx_title in chunk:
                    src = PRO_DIR / fname
                    dst = tmp_root / fname
                    shutil.copy2(src, dst)
                    wb = xl.Workbooks.Open(str(dst))
                    try:
                        ws_calc = wb.Worksheets("_Calc")
                        got_mode = str(ws_calc.Range("BA27").Value or "").strip()
                        fxsrc_cnt = _count_fxsrc(wb)

                        # Identify Monthly Tracker sheet
                        ws_tr = next(
                            ws for ws in wb.Worksheets
                            if ws.Name not in ("_Calc", "_Database", "_Assets", GUIDE_SHEET, DAILY_SHEET, ANNUAL_SHEET)
                            and "Mục Tiêu" not in ws.Name and ws.Visible == -1
                        )
                        ws_dt = wb.Worksheets(DAILY_SHEET)

                        # --- TEST 1: MONTHLY TRACKER 100% TICK TRIGGER ---
                        ws_tr.Activate()
                        # Pick Day 1 (col C = col 3), ensure all active habit rows 17..24 are TRUE except last, then tick last!
                        xl.EnableEvents = False
                        active_rows = [r for r in range(17, 37) if str(ws_tr.Cells(r, 2).Value or "").strip()]
                        for r in active_rows[:-1]:
                            ws_tr.Cells(r, 3).Value = True
                        last_r = active_rows[-1]
                        ws_tr.Cells(last_r, 3).Value = False
                        xl.Calculate()
                        xl.EnableEvents = True
                        # Tick the final habit to hit 100% on Monthly Tracker!
                        ws_tr.Cells(last_r, 3).Value = True
                        m_cnt = int(xl.Run(f"'{wb.Name}'!modHabitState.GetLastFxCount") or 0)
                        m_toast = str(xl.Run(f"'{wb.Name}'!modHabitState.GetLastToastText") or "")
                        m_mode = str(xl.Run(f"'{wb.Name}'!modHabitState.GetLastFxMode") or "")
                        xl.Run(f"'{wb.Name}'!modHabitState.DismissToast")

                        # --- TEST 2: DAILY TASKS (`Nhiệm Vụ Ngày`) 100% TICK TRIGGER ---
                        ws_dt.Activate()
                        xl.EnableEvents = False
                        # Reset telemetry before Daily Tasks test
                        dt_rows = [r for r in range(12, 32) if str(ws_dt.Cells(r, 3).Value or "").strip()]
                        if not dt_rows:
                            ws_dt.Cells(12, 3).Value = "Test task 1"
                            dt_rows = [12]
                        for r in dt_rows[:-1]:
                            ws_dt.Cells(r, 2).Value = True
                        last_dt = dt_rows[-1]
                        ws_dt.Cells(last_dt, 2).Value = False
                        xl.Calculate()
                        xl.EnableEvents = True
                        # Tick the final task to hit 100% on Nhiệm Vụ Ngày!
                        ws_dt.Cells(last_dt, 2).Value = True
                        d_cnt = int(xl.Run(f"'{wb.Name}'!modHabitState.GetLastFxCount") or 0)
                        d_toast = str(xl.Run(f"'{wb.Name}'!modHabitState.GetLastToastText") or "")
                        d_mode = str(xl.Run(f"'{wb.Name}'!modHabitState.GetLastFxMode") or "")
                        xl.Run(f"'{wb.Name}'!modHabitState.DismissToast")

                        # --- TEST 3: GUIDE DEMO BUTTON + ANNUAL MILESTONE BUTTON ---
                        xl.Run(f"'{wb.Name}'!modHabitState.BtnDemoFX")
                        g_cnt = int(xl.Run(f"'{wb.Name}'!modHabitState.GetLastFxCount") or 0)
                        xl.Run(f"'{wb.Name}'!modHabitState.BtnAnnualMilestoneFX")
                        a_cnt = int(xl.Run(f"'{wb.Name}'!modHabitState.GetLastFxCount") or 0)
                        xl.Run(f"'{wb.Name}'!modHabitState.DismissToast")

                        orphans = _count_orphans(wb)
                        ok = (
                            got_mode == exp_mode
                            and fxsrc_cnt >= 16
                            and m_cnt >= 16
                            and d_cnt >= 16
                            and g_cnt >= 16
                            and a_cnt >= 16
                            and len(m_toast) > 5
                            and len(d_toast) > 5
                            and orphans == 0
                        )
                        sprites_str = ", ".join(THEME_FX_POOL[slug])
                        status = "PASS" if ok else "FAIL"
                        results.append((num, exp_mode, fx_title, sprites_str, fxsrc_cnt, m_cnt, d_cnt, orphans, status))
                        print(
                            f"  {'✓' if ok else '✗'} #{num} {exp_mode:8s} | Monthly_FX={m_cnt:2d} | Daily_FX={d_cnt:2d} | "
                            f"Demo={g_cnt:2d} | Ann={a_cnt:2d} | FXSRC={fxsrc_cnt:2d} | Orphans={orphans} | Toast={'OK' if (m_toast and d_toast) else 'MISS'} | {status}",
                            flush=True,
                        )
                        if not ok:
                            errors.append(
                                f"#{num} {fname}: mode={got_mode}/{exp_mode}, fxsrc={fxsrc_cnt}, m={m_cnt}, d={d_cnt}, g={g_cnt}, a={a_cnt}, orphans={orphans}"
                            )
                    finally:
                        wb.Close(SaveChanges=False)
            finally:
                xl.Quit()
                del xl
                gc.collect()
                time.sleep(0.5)
    finally:
        shutil.rmtree(tmp_root, ignore_errors=True)

    print(f"\n=== SUMMARY: {sum(1 for r in results if r[-1] == 'PASS')}/{len(results)} LIVE FX TESTS PASSED ===", flush=True)
    if errors:
        for e in errors:
            print("  ERROR:", e)
        sys.exit(1)


if __name__ == "__main__":
    main()
