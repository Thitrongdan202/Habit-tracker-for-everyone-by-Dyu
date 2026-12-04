"""
apply_pokemon_wallpapers_40.py — Surgically mount HD Sheet Background Wallpapers (`SetBackgroundPicture`)
and 1800x360 HD Guide Banners (`BANNER_HD_GUIDE` / `_Assets!B9 = IMAGE(...)`) onto ALL 40 Pokémon v5.0
files (#111-#120 ONLY), preserving 100% of existing Official Artwork sprites, AI Poké Balls,
v5.0 Rich PNG FX Engine (`FXSRC_1..4` + `modHabitState`), Offline Form Checkboxes (`620+20+20`),
PIL Auto-Fit, and Cloud/Mobile `onEdit(e)` coordinates!

NEVER touches #01-#110! Recycles EXCEL.EXE every 5 files & strips any `_xludf.IMAGE(`.
"""
from __future__ import annotations

import gc
import shutil
import time
import zipfile
from pathlib import Path

import pythoncom
import win32com.client as win32

ROOT = Path(__file__).resolve().parent.parent
WP_DIR = ROOT / "assets" / "pokemon_wallpapers"
PRO_DIR = ROOT / "templates" / "pro_macro"
OFF_DIR = ROOT / "templates" / "excel_universal_offline"
GS_DIR  = ROOT / "templates" / "google_sheets_edition"
MOB_DIR = ROOT / "templates" / "mobile_portrait_sheets"

GUIDE_SHEET = "📖 Hướng Dẫn"
HIDDEN_SHEETS = {"_Calc", "_Database", "_Assets", "_History"}
RAW_BANNER_BASE = "https://raw.githubusercontent.com/Thitrongdan202/Habit-tracker-for-everyone-by-Dyu/main/assets/pokemon_wallpapers/"

PKM_10 = [
    (111, "111_Pokemon_Pikachu_Electric_Pokedex",   "pkm_pikachu",    0x8AE6FD),
    (112, "112_Pokemon_Charmander_Volcano_Forge",   "pkm_charmander", 0xAAD7FE),
    (113, "113_Pokemon_Bulbasaur_Botanical_Dex",    "pkm_bulbasaur",  0xD0F7BB),
    (114, "114_Pokemon_Squirtle_Hydro_Tide",        "pkm_squirtle",   0xFDE6BA),
    (115, "115_Pokemon_Gengar_Shadow_Night",        "pkm_gengar",     0x66313B),
    (116, "116_Pokemon_Azumarill_Bubble_Fairy",     "pkm_azumarill",  0xFDE6BA),
    (117, "117_Pokemon_Blissey_Center_Wellness",    "pkm_blissey",    0xE8CFFB),
    (118, "118_Pokemon_Aggron_Steel_Blueprint",     "pkm_aggron",     0xE1D5CB),
    (119, "119_Pokemon_Swampert_Hoenn_Lagoon",      "pkm_swampert",   0xFDE6BA),
    (120, "120_Pokemon_Serperior_Unova_Royalty",    "pkm_serperior",  0xE5FAD1),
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


def _strip_xludf_image(xlsx_path: Path) -> bool:
    tmp = xlsx_path.with_suffix(".tmp.xlsx")
    changed = False
    with zipfile.ZipFile(xlsx_path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.endswith(".xml") and (b"_xludf.IMAGE(" in data or b"_xlfn.IMAGE(" in data):
                data = data.replace(b"_xludf.IMAGE(", b"IMAGE(").replace(b"_xlfn.IMAGE(", b"IMAGE(")
                changed = True
            zout.writestr(item, data)
    if changed:
        shutil.move(str(tmp), str(xlsx_path))
    else:
        tmp.unlink(missing_ok=True)
    return changed


def _mount_pc_one(xl, path: Path, slug: str, is_pro: bool, line_bgr: int):
    bg_p = (WP_DIR / f"{slug}_bg.png").resolve()
    ban_p = (WP_DIR / f"{slug}_banner.png").resolve()
    assert bg_p.exists() and ban_p.exists(), f"Missing wallpaper assets for {slug}"

    wb = xl.Workbooks.Open(str(path.resolve()))
    try:
        # 1) Apply soft-blended HD Sheet Background on all visible tabs!
        bg_cnt = 0
        for ws in wb.Worksheets:
            if ws.Name in HIDDEN_SHEETS or ws.Visible != -1:
                continue
            was_prot = bool(ws.ProtectContents)
            if was_prot:
                ws.Unprotect("")
            try:
                ws.SetBackgroundPicture(str(bg_p))
                bg_cnt += 1
            finally:
                if was_prot:
                    ws.Protect(
                        Password="", UserInterfaceOnly=True,
                        AllowFormattingCells=True, AllowFormattingRows=True, AllowFormattingColumns=True,
                    )

        # 2) Mount 1800x360 HD Banner cleanly on 📖 Hướng Dẫn!B5:G5 (exact 5:1 ratio, 0% overlap!)
        ws_g = wb.Worksheets(GUIDE_SHEET)
        was_prot_g = bool(ws_g.ProtectContents)
        if was_prot_g:
            ws_g.Unprotect("")
        try:
            # Remove previous banner if re-running (idempotent!)
            had_banner = False
            try:
                ws_g.Shapes("BANNER_HD_GUIDE").Delete()
                had_banner = True
            except Exception:
                pass

            # Check if Row 5 is already dedicated (height >= 120); if not, insert 1 clean row at Row 5
            if float(ws_g.Rows(5).RowHeight) < 120.0:
                r5_top = float(ws_g.Rows(5).Top)
                # Ensure all shapes below Row 5 move cleanly down with Row 5 insertion
                moved_shapes = []
                for si in range(1, ws_g.Shapes.Count + 1):
                    s = ws_g.Shapes(si)
                    if not s.Name.startswith("FXSRC_") and float(s.Top) >= r5_top - 2.0:
                        moved_shapes.append((s, float(s.Top), float(s.Height), int(s.Placement)))
                        s.Placement = 3  # xlFreeFloating so row height change doesn't stretch shape!

                ws_g.Rows(5).Insert(Shift=-4121)  # xlDown
                ws_g.Rows(5).RowHeight = 138.0
                delta_y = float(ws_g.Rows(6).Top) - r5_top

                for s, old_t, old_h, old_pl in moved_shapes:
                    s.Top = old_t + delta_y
                    s.Height = old_h
                    s.Placement = old_pl

            rng_b = ws_g.Range("B5:G5")
            if not rng_b.MergeCells:
                rng_b.Merge()
            rng_b.Value = ""
            rng_b.Borders.Color = line_bgr
            rng_b.Borders.Weight = 2

            # Place crisp 1800x360 HD Banner centered at strict 5:1 aspect ratio inside B5:G5
            pad = 3.0
            max_w = max(20.0, float(rng_b.Width) - 2.0 * pad)
            max_h = max(20.0, float(rng_b.Height) - 2.0 * pad)
            if max_w / max_h >= 5.0:
                ph = max_h
                pw = ph * 5.0
            else:
                pw = max_w
                ph = pw / 5.0
            pl = float(rng_b.Left) + (float(rng_b.Width) - pw) / 2.0
            pt = float(rng_b.Top) + (float(rng_b.Height) - ph) / 2.0

            shp = ws_g.Shapes.AddPicture(
                Filename=str(ban_p), LinkToFile=False, SaveWithDocument=True,
                Left=pl, Top=pt, Width=pw, Height=ph,
            )
            shp.Name = "BANNER_HD_GUIDE"
            shp.Placement = 1
            shp.LockAspectRatio = -1
            shp.Line.Visible = False
        finally:
            if was_prot_g:
                ws_g.Protect(
                    Password="", UserInterfaceOnly=True,
                    AllowFormattingCells=True, AllowFormattingRows=True, AllowFormattingColumns=True,
                )

        wb.Save()
    finally:
        wb.Close(SaveChanges=False)
    return bg_cnt


def _mount_cloud_mobile_one(xl, path: Path, slug: str, is_mobile: bool, line_bgr: int):
    banner_url = f"{RAW_BANNER_BASE}{slug}_banner.png"
    wb = xl.Workbooks.Open(str(path.resolve()))
    try:
        ws_a = wb.Worksheets("_Assets")
        ws_a.Range("B9").Formula = f'=IMAGE("{banner_url}",1)'

        ws_g = wb.Worksheets(GUIDE_SHEET)
        target_row = 4 if is_mobile else 5
        target_h = 84.0 if is_mobile else 138.0
        target_rng_addr = f"B{target_row}:G{target_row}"

        # Idempotent check: insert dedicated banner row if not already present
        existing_f = str(ws_g.Cells(target_row, 2).Formula or "")
        if "=_Assets!$B$9" not in existing_f:
            ws_g.Rows(target_row).Insert(Shift=-4121)
            ws_g.Rows(target_row).RowHeight = target_h
            rng_b = ws_g.Range(target_rng_addr)
            if not rng_b.MergeCells:
                rng_b.Merge()
            rng_b.Formula = "=_Assets!$B$9"
            rng_b.HorizontalAlignment = -4108  # xlCenter
            rng_b.VerticalAlignment = -4108
            rng_b.Borders.Color = line_bgr
            rng_b.Borders.Weight = 2
        else:
            ws_g.Rows(target_row).RowHeight = target_h

        wb.Save()
    finally:
        wb.Close(SaveChanges=False)
    _strip_xludf_image(path)


def main():
    pythoncom.CoInitialize()
    jobs = []
    for num, stem, slug, line_bgr in PKM_10:
        jobs.append(("PRO",     PRO_DIR / f"{stem}_Pro.xlsm",     slug, True,  False, line_bgr))
        jobs.append(("OFFLINE", OFF_DIR / f"{stem}.xlsx",         slug, False, False, line_bgr))
        jobs.append(("GSHEETS", GS_DIR  / f"{stem}.xlsx",         slug, False, False, line_bgr))
        jobs.append(("MOBILE",  MOB_DIR / f"{stem}_Mobile.xlsx",  slug, False, True,  line_bgr))

    print(f"=== MOUNTING HD WALLPAPERS & BANNERS ON ALL {len(jobs)} POKÉMON FILES (#111-#120 ONLY) ===", flush=True)
    for chunk_i in range(0, len(jobs), 5):
        chunk = jobs[chunk_i : chunk_i + 5]
        xl = _new_excel()
        try:
            for kind, p, slug, is_pro, is_mob, line_bgr in chunk:
                t0 = time.perf_counter()
                assert p.exists(), f"Missing {p}"
                if kind in ("PRO", "OFFLINE"):
                    bg_cnt = _mount_pc_one(xl, p, slug, is_pro, line_bgr)
                    extra = f"BGs={bg_cnt}, BannerHD=1"
                else:
                    _mount_cloud_mobile_one(xl, p, slug, is_mob, line_bgr)
                    extra = "_Assets!B9=IMAGE(banner), GuideBanner=1"
                dt = time.perf_counter() - t0
                print(f"  ✓ [{kind:7s}] {p.name:48s} | {extra} | {p.stat().st_size:,} B ({dt:.1f}s)", flush=True)
        finally:
            xl.Quit()
            del xl
            gc.collect()
            time.sleep(0.5)

    print(f"\n✓ ALL {len(jobs)}/40 POKÉMON FILES (#111-#120) UPGRADED WITH HD WALLPAPERS & BANNERS!", flush=True)


if __name__ == "__main__":
    main()
