"""
apply_v50_pokemon_chill_and_fixes.py — Apply the Cozy Ghibli Pokémon Wallpaper/Banner Upgrade
(#111-#120) + Two Chiikawa Polish Fixes (#102-#110 Annual Button & #107 Rakko Scenic Framing):
  1. All 10 Pokémon (#111-#120) Pro + Offline (20 PC files) + #107 Rakko Pro + Offline (2 PC files):
     - Re-mount new 1920x1080 seamless blurred HD wallpaper (`SetBackgroundPicture`) on all 5 visible tabs.
     - Ensure `🎯 Yearly Goals & Habits` transparent margins (`A1:A50`, `A1:AZ1`, `J1:AZ50`, `A26:AZ50`,
       blank `B3:I3`) are strictly `xlNone` so dreamy blurred scenery shines across every tab (fixes #120!).
     - Replace `BANNER_HD_GUIDE` on `📖 Hướng Dẫn!B5:G5` with the new minimalist 1800x360 chill banner.
  2. All 19 Pro files (#102-#120):
     - Align `BTN_ANNUAL_FX` (`Hiệu Ứng Thành Tựu`) on `🏆 Tổng Kết & Thành Tựu Năm` flush with the
       right edge of the main card (`B:N`, right edge ~816pt) instead of floating far out to the right!
  3. Verify all 22 Cloud & Mobile files (#107 + #111-#120) have exact `_Assets!B9 = IMAGE(...)` URLs
     pointing to the newly updated banner PNGs (`0` `_xludf.IMAGE(`).

NEVER touches #01-#101! Preserves 100% of sprites, Poké Balls, VBA FX, Checkboxes, and formulas.
"""
from __future__ import annotations

from concurrent.futures import ProcessPoolExecutor, as_completed
import gc
import time
from pathlib import Path

import openpyxl
import pythoncom
import win32com.client as win32

ROOT = Path(__file__).resolve().parent.parent
ASSETS_DIR = ROOT / "assets"
PKM_WP_DIR = ASSETS_DIR / "pokemon_wallpapers"
PRO_DIR = ROOT / "templates" / "pro_macro"
OFF_DIR = ROOT / "templates" / "excel_universal_offline"
GS_DIR  = ROOT / "templates" / "google_sheets_edition"
MOB_DIR = ROOT / "templates" / "mobile_portrait_sheets"

GUIDE_SHEET = "📖 Hướng Dẫn"
GOALS_SHEET = "🎯 Yearly Goals & Habits"
ANNUAL_SHEET = "🏆 Tổng Kết & Thành Tựu Năm"
HIDDEN_SHEETS = {"_Calc", "_Database", "_Assets", "_History"}
XL_NONE = -4142

CHII_PRO_9 = [
    (102, "102_Chiikawa_Cloud_Dreamland",       "chii_cloud_dreamland"),
    (103, "103_Hachiware_Starry_Midnight",      "hachi_starry_midnight"),
    (104, "104_Usagi_Yaha_PopArt_Arcade",       "usagi_yaha_popart"),
    (105, "105_Momonga_Velvet_Berry_Y2K",       "momo_velvet_y2k"),
    (106, "106_Kurimanju_Golden_Sunset",        "kuri_golden_sunset"),
    (107, "107_Rakko_Royal_Chronicle",          "rakko_royal_chronicle"),
    (108, "108_Shisa_Okinawa_Beach",            "shisa_okinawa_beach"),
    (109, "109_Kani_Vintage_Manga_Studio",      "kani_vintage_manga"),
    (110, "110_Chiikawa_AllStars_Grand_Finale", "chii_allstars_finale"),
]

PKM_10 = [
    (111, "111_Pokemon_Pikachu_Electric_Pokedex", "pkm_pikachu"),
    (112, "112_Pokemon_Charmander_Volcano_Forge", "pkm_charmander"),
    (113, "113_Pokemon_Bulbasaur_Botanical_Dex",  "pkm_bulbasaur"),
    (114, "114_Pokemon_Squirtle_Hydro_Tide",      "pkm_squirtle"),
    (115, "115_Pokemon_Gengar_Shadow_Night",      "pkm_gengar"),
    (116, "116_Pokemon_Azumarill_Bubble_Fairy",   "pkm_azumarill"),
    (117, "117_Pokemon_Blissey_Center_Wellness",  "pkm_blissey"),
    (118, "118_Pokemon_Aggron_Steel_Blueprint",   "pkm_aggron"),
    (119, "119_Pokemon_Swampert_Hoenn_Lagoon",    "pkm_swampert"),
    (120, "120_Pokemon_Serperior_Unova_Royalty",  "pkm_serperior"),
]


def _new_excel():
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False
    xl.EnableEvents = False
    try:
        xl.EnableAnimations = False
    except Exception:
        pass
    try:
        xl.AutomationSecurity = 1
    except Exception:
        pass
    return xl


def _replace_guide_banner(ws, ban_path: Path):
    try:
        ws.Shapes("BANNER_HD_GUIDE").Delete()
    except Exception:
        pass
    rng = ws.Range("B5:G5")
    pad = 3.0
    max_w = max(20.0, float(rng.Width) - 2.0 * pad)
    max_h = max(20.0, float(rng.Height) - 2.0 * pad)
    if max_w / max_h >= 5.0:
        ph = max_h
        pw = ph * 5.0
    else:
        pw = max_w
        ph = pw / 5.0
    pl = float(rng.Left) + (float(rng.Width) - pw) / 2.0
    pt = float(rng.Top) + (float(rng.Height) - ph) / 2.0
    shp = ws.Shapes.AddPicture(
        Filename=str(ban_path), LinkToFile=False, SaveWithDocument=True,
        Left=pl, Top=pt, Width=pw, Height=ph,
    )
    shp.Name = "BANNER_HD_GUIDE"
    shp.Placement = 1
    shp.LockAspectRatio = -1
    shp.Line.Visible = False


def _align_annual_button(wa) -> str:
    """Align `BTN_ANNUAL_FX` flush with right edge of main card `B:N` (~816pt) so it never drifts right."""
    try:
        btn = wa.Shapes("BTN_ANNUAL_FX")
    except Exception:
        return "no-btn"
    col_n_right = float(wa.Range("B2:N2").Left) + float(wa.Range("B2:N2").Width)
    old_l = float(btn.Left)
    new_l = col_n_right - float(btn.Width)
    btn.Left = new_l
    return f"btn:{old_l:.0f}->{new_l:.0f}"


def _process_pc_one(xl, path: Path, num: int, slug: str, update_media: bool, is_pro: bool) -> str:
    if num >= 111:
        bg_p = (PKM_WP_DIR / f"{slug}_bg.png").resolve()
        ban_p = (PKM_WP_DIR / f"{slug}_banner.png").resolve()
    else:
        bg_p = (ASSETS_DIR / slug / "bg_tile.png").resolve()
        ban_p = (ASSETS_DIR / slug / "banner_hd.png").resolve()

    wb = xl.Workbooks.Open(str(path.resolve()))
    notes = []
    try:
        xl.Calculation = -4135  # xlCalculationManual
        bg_cnt = 0
        for ws in wb.Worksheets:
            if ws.Name in HIDDEN_SHEETS or ws.Visible != -1:
                continue
            was_prot = bool(ws.ProtectContents)
            if was_prot:
                ws.Unprotect("")
            try:
                ws.DisplayPageBreaks = False
                if update_media:
                    ws.SetBackgroundPicture(str(bg_p))
                    bg_cnt += 1
                    if ws.Name == GUIDE_SHEET:
                        _replace_guide_banner(ws, ban_p)
                if ws.Name == GOALS_SHEET:
                    ws.Range("A1:A55").Interior.ColorIndex = XL_NONE
                    ws.Range("A1:AZ1").Interior.ColorIndex = XL_NONE
                    ws.Range("B3:I3").Interior.ColorIndex = XL_NONE
                    ws.Range("J1:AZ55").Interior.ColorIndex = XL_NONE
                    ws.Range("A26:AZ55").Interior.ColorIndex = XL_NONE
                if is_pro and ws.Name == ANNUAL_SHEET:
                    notes.append(_align_annual_button(ws))
            finally:
                if was_prot:
                    ws.Protect(
                        Password="", UserInterfaceOnly=True,
                        AllowFormattingCells=True, AllowFormattingRows=True, AllowFormattingColumns=True,
                    )
        if update_media:
            notes.insert(0, f"BGs={bg_cnt}+Banner")
        xl.Calculation = -4105
        wb.Save()
    finally:
        wb.Close(SaveChanges=False)
    return " ".join(notes)


def _worker_batch(jobs: list[tuple]) -> None:
    pythoncom.CoInitialize()
    for i in range(0, len(jobs), 5):
        chunk = jobs[i : i + 5]
        xl = _new_excel()
        try:
            for kind, p_str, num, slug, upd_media, is_pro in chunk:
                p = Path(p_str)
                t0 = time.perf_counter()
                info = _process_pc_one(xl, p, num, slug, upd_media, is_pro)
                dt = time.perf_counter() - t0
                print(f"  ✓ [{kind:7s}] #{num} {p.name:48s} | {info:26s} | {p.stat().st_size:,} B ({dt:.1f}s)", flush=True)
        finally:
            xl.Quit()
            del xl
            gc.collect()
            time.sleep(0.4)


def main():
    # Phase 1: All 19 PRO files (#102-#120) — button align on all 19 + new Ghibli media on #107 & #111-#120 (~38s!)
    pro_jobs = []
    for num, stem, slug in CHII_PRO_9:
        pro_jobs.append(("PRO", str(PRO_DIR / f"{stem}_Pro.xlsm"), num, slug, (num == 107), True))
    for num, stem, slug in PKM_10:
        pro_jobs.append(("PRO", str(PRO_DIR / f"{stem}_Pro.xlsm"), num, slug, True, True))

    print(f"=== PHASE 1: UPDATING {len(pro_jobs)} PRO FILES (#102-#120) ===", flush=True)
    _worker_batch(pro_jobs)

    # Phase 2: 11 OFFLINE files (#107 Rakko + #111-#120 Pokémon) across 4 parallel Excel workers (~2.5 min!)
    off_jobs = [("OFFLINE", str(OFF_DIR / "107_Rakko_Royal_Chronicle.xlsx"), 107, "rakko_royal_chronicle", True, False)]
    for num, stem, slug in PKM_10:
        off_jobs.append(("OFFLINE", str(OFF_DIR / f"{stem}.xlsx"), num, slug, True, False))

    n_w = 4
    print(f"\n=== PHASE 2: UPDATING {len(off_jobs)} OFFLINE FILES ({n_w} PARALLEL WORKERS) ===", flush=True)
    buckets = [off_jobs[i::n_w] for i in range(n_w)]
    with ProcessPoolExecutor(max_workers=n_w) as ex:
        futs = [ex.submit(_worker_batch, b) for b in buckets if b]
        for f in as_completed(futs):
            f.result()

    # Phase 3: Verify Cloud & Mobile _Assets!B9 URLs on #107 & #111-#120 (0 changes needed if already exact!)
    print("\n=== PHASE 3: VERIFYING 22 CLOUD & MOBILE BANNER URLS (#107 & #111-#120) ===", flush=True)
    cm_ok = 0
    for num, stem, slug in [(107, "107_Rakko_Royal_Chronicle", "rakko_royal_chronicle")] + PKM_10:
        expect = f"{slug}/banner_hd.png" if num == 107 else f"pokemon_wallpapers/{slug}_banner.png"
        for p in (GS_DIR / f"{stem}.xlsx", MOB_DIR / f"{stem}_Mobile.xlsx"):
            wb = openpyxl.load_workbook(p, data_only=False)
            b9 = str(wb["_Assets"]["B9"].value or "")
            assert expect in b9 and b9.startswith("=IMAGE("), f"Bad _Assets!B9 in {p.name}: {b9}"
            cm_ok += 1
    print(f"  ✓ Verified {cm_ok}/22 Cloud & Mobile banner URLs point directly to the new chill PNGs!", flush=True)
    print("\n✓ ALL UPDATES COMPLETE!", flush=True)


if __name__ == "__main__":
    main()
