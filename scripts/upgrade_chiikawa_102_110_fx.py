"""
upgrade_chiikawa_102_110_fx.py — Surgically upgrade ONLY the 9 Chiikawa Grand Finale Pro `.xlsm`
files (#102-#110) with the v5.0 Rich Open-API PNG FX Engine (`FXSRC_1..4` hidden pool + updated
`modHabitState.bas` + verified `_Calc!BA27` mode tags + `v5.0` demo text + OOXML media dedup).

NEVER touches #01-#101 or any Offline/Google Sheets/Mobile file!
"""
from __future__ import annotations

import gc
import sys
import time
from pathlib import Path

import pythoncom
import win32com.client as win32

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

from excel_com_enhancer import (
    VBA_MOD_PATH,
    deduplicate_xlsm_media,
)
from fetch_fx_sprites import FX_DIR, THEME_FX_POOL

PRO_DIR = ROOT / "templates" / "pro_macro"

CHII_PRO_LIST = [
    (102, "102_Chiikawa_Cloud_Dreamland_Pro.xlsm",       "chii_cloud_dreamland",  "CHII_102"),
    (103, "103_Hachiware_Starry_Midnight_Pro.xlsm",      "hachi_starry_midnight", "CHII_103"),
    (104, "104_Usagi_Yaha_PopArt_Arcade_Pro.xlsm",       "usagi_yaha_popart",     "CHII_104"),
    (105, "105_Momonga_Velvet_Berry_Y2K_Pro.xlsm",       "momo_velvet_y2k",       "CHII_105"),
    (106, "106_Kurimanju_Golden_Sunset_Pro.xlsm",        "kuri_golden_sunset",    "CHII_106"),
    (107, "107_Rakko_Royal_Chronicle_Pro.xlsm",          "rakko_royal_chronicle", "CHII_107"),
    (108, "108_Shisa_Okinawa_Beach_Pro.xlsm",            "shisa_okinawa_beach",   "CHII_108"),
    (109, "109_Kani_Vintage_Manga_Studio_Pro.xlsm",      "kani_vintage_manga",    "CHII_109"),
    (110, "110_Chiikawa_AllStars_Grand_Finale_Pro.xlsm", "chii_allstars_finale",  "CHII_110"),
]


def _new_excel():
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False
    try:
        xl.EnableAnimations = False
    except Exception:
        pass
    try:
        xl.AutomationSecurity = 1
    except Exception:
        pass
    return xl


def main():
    pythoncom.CoInitialize()
    print("=== UPGRADING 9 CHIIKAWA PRO .XLSM (#102-#110) TO v5.0 RICH PNG FX ENGINE ===", flush=True)
    for chunk_i in range(0, len(CHII_PRO_LIST), 5):
        chunk = CHII_PRO_LIST[chunk_i : chunk_i + 5]
        xl = _new_excel()
        try:
            for num, fname, slug, mode_tag in chunk:
                t0 = time.perf_counter()
                path = (PRO_DIR / fname).resolve()
                assert path.exists(), f"Missing {path}"
                wb = xl.Workbooks.Open(str(path))
                try:
                    # 1) Replace modHabitState with v5.0 Rich PNG FX Engine
                    vbp = wb.VBProject
                    for comp in list(vbp.VBComponents):
                        if comp.Name == "modHabitState":
                            vbp.VBComponents.Remove(comp)
                    vbp.VBComponents.Import(str(VBA_MOD_PATH.resolve()))

                    # 2) Ensure _Calc!BA27 has exact CHII_10x tag & BA16 says v5.0
                    ws_c = wb.Worksheets("_Calc")
                    ws_c.Range("BA27").Value = mode_tag
                    v16 = str(ws_c.Range("BA16").Value or "")
                    if "v4." in v16 or "v5.1" in v16:
                        ws_c.Range("BA16").Value = v16.replace("v4.3", "v5.0").replace("v4.2", "v5.0").replace("v5.1", "v5.0")

                    # 3) Embed 4 hidden PNG FX sprites (`FXSRC_1..4`) on all 5 visible sheets
                    fx_names = THEME_FX_POOL[slug]
                    added = 0
                    for ws in wb.Worksheets:
                        if ws.Name in ("_Calc", "_Database", "_Assets") or ws.Visible != -1:
                            continue
                        was_prot = bool(ws.ProtectContents)
                        if was_prot:
                            ws.Unprotect("")
                        try:
                            for idx, fx_nm in enumerate(fx_names[:4], start=1):
                                shp_name = f"FXSRC_{idx}"
                                try:
                                    ws.Shapes(shp_name).Delete()
                                except Exception:
                                    pass
                                img_p = (FX_DIR / f"{fx_nm}.png").resolve()
                                shp = ws.Shapes.AddPicture(
                                    Filename=str(img_p), LinkToFile=False, SaveWithDocument=True,
                                    Left=2.0, Top=2.0, Width=26.0, Height=26.0,
                                )
                                shp.Name = shp_name
                                shp.LockAspectRatio = -1
                                shp.Line.Visible = False
                                shp.Visible = False
                                added += 1
                            # Clean any stray FX_HOL_ shapes if present
                            for si in range(ws.Shapes.Count, 0, -1):
                                sn = ws.Shapes(si).Name
                                if sn.startswith("FX_HOL_") or sn.startswith("FX_PARTICLE_"):
                                    ws.Shapes(si).Delete()
                        finally:
                            if was_prot:
                                ws.Protect(Password="", UserInterfaceOnly=True,
                                           AllowFormattingCells=True, AllowFormattingRows=True, AllowFormattingColumns=True)

                    wb.Save()
                finally:
                    wb.Close(SaveChanges=False)

                # 4) Deduplicate xl/media PNGs in OOXML so file size stays super lean!
                dedup_info = deduplicate_xlsm_media(path, slug, n_stages=6)
                dt = time.perf_counter() - t0
                print(
                    f"  ✓ #{num} {fname:44s} | mode={mode_tag} | FXSRC={added} | "
                    f"media={dedup_info} | {path.stat().st_size:,} B ({dt:.1f}s)",
                    flush=True,
                )
        finally:
            xl.Quit()
            del xl
            gc.collect()
            time.sleep(0.5)


if __name__ == "__main__":
    main()
