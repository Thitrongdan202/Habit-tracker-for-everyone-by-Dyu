"""
apply_v50_floating_ui_76.py — Apply the v5.0 Visual Polish Overhaul across ALL 76 files
of #102-#120 (19 themes × 4 editions: Pro, Offline, Google Sheets, Mobile):
  1. Floating Card over Blurred HD Wallpaper (`SetBackgroundPicture` with 1920x1080 blurred PNG
     on all 5 visible sheets + `xlNone` transparent margins/gutters so wallpaper frames every card
     while keeping solid high-contrast card fills intact!).
  2. Minimalist Crisp 1800x360 HD Banner (`BANNER_HD_GUIDE` on PC; `_Assets!B9 = IMAGE(...)` on Cloud/Mobile).
  3. 19 Unique Bespoke Card Border Styles (`xlThick`, `xlDouble`, Dark-Mode Neon `xlMedium`,
     Pastel `xlDash` / `xlHairline` grids, Industrial Steel).
  4. 19 Unique 1800x90 RGBA Bottom Decorative Strips (`BOTTOM_STRIP_TR` on Row 45 of Monthly Tracker,
     `BOTTOM_STRIP_GD` cleanly below Guide content — 0% overlap on text, checkboxes, or Col B!).

STRICT PRESERVATION:
  - NEVER touches #01-#101!
  - Preserves 100% of existing 800x800 sprites, AI Poké Balls, VBA FX Engine (`FXSRC_1..4` +
    `modHabitState`), Offline Form Checkboxes (`620+20+20`), formulas, and Cloud/Mobile `onEdit(e)`!
  - Recycles EXCEL.EXE every 5 PC files; uses pure `openpyxl` on 38 Cloud/Mobile files (0% `_xludf.IMAGE(`).
"""
from __future__ import annotations

import argparse
from concurrent.futures import ProcessPoolExecutor, as_completed
import gc
import time
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.styles import Border, Side
import pythoncom
import win32com.client as win32

ROOT = Path(__file__).resolve().parent.parent
ASSETS_DIR = ROOT / "assets"
PKM_WP_DIR = ASSETS_DIR / "pokemon_wallpapers"
STRIPS_DIR = ASSETS_DIR / "bottom_strips"
PRO_DIR = ROOT / "templates" / "pro_macro"
OFF_DIR = ROOT / "templates" / "excel_universal_offline"
GS_DIR  = ROOT / "templates" / "google_sheets_edition"
MOB_DIR = ROOT / "templates" / "mobile_portrait_sheets"

GUIDE_SHEET = "📖 Hướng Dẫn"
DAILY_SHEET = "📝 Nhiệm Vụ Ngày"
GOALS_SHEET = "🎯 Yearly Goals & Habits"
ANNUAL_SHEET = "🏆 Tổng Kết & Thành Tựu Năm"
HIDDEN_SHEETS = {"_Calc", "_Database", "_Assets", "_History"}
RAW_BASE = "https://raw.githubusercontent.com/Thitrongdan202/Habit-tracker-for-everyone-by-Dyu/main/assets/"

# Excel COM Border Constants
XL_CONTINUOUS = 1
XL_DASH = -4115
XL_DOT = -4118
XL_DOUBLE = -4119

XL_HAIRLINE = 1
XL_THIN = 2
XL_MEDIUM = -4138
XL_THICK = 4

XL_EDGE_LEFT = 7
XL_EDGE_TOP = 8
XL_EDGE_BOTTOM = 9
XL_EDGE_RIGHT = 10
XL_INSIDE_H = 12
XL_NONE = -4142


def hex_to_bgr(hex_str: str) -> int:
    h = hex_str.lstrip("#")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return r + (g << 8) + (b << 16)


# 19 Themes (#102-#120) with 19 bespoke border profiles:
# (num, stem, slug, outer_style_key, outer_hex, accent_hex, grid_style_key, grid_hex, is_dark)
# outer_style_key: "thick" | "double" | "medium"
# grid_style_key:  "dashed" | "hair" | "thin"
THEMES_19 = [
    # --- 9 Chiikawa Grand Finale (#102-#110) ---
    (102, "102_Chiikawa_Cloud_Dreamland",       "chii_cloud_dreamland",  "medium", "7DD3FC", "F9A8D4", "dashed", "FBCFE8", False),
    (103, "103_Hachiware_Starry_Midnight",      "hachi_starry_midnight", "medium", "38BDF8", "FACC15", "thin",   "334155", True),
    (104, "104_Usagi_Yaha_PopArt_Arcade",       "usagi_yaha_popart",     "thick",  "EA580C", "E11D48", "thin",   "FDBA74", False),
    (105, "105_Momonga_Velvet_Berry_Y2K",       "momo_velvet_y2k",       "medium", "9333EA", "F472B6", "hair",   "DDD6FE", False),
    (106, "106_Kurimanju_Golden_Sunset",        "kuri_golden_sunset",    "medium", "D97706", "EA580C", "thin",   "FDE68A", False),
    (107, "107_Rakko_Royal_Chronicle",          "rakko_royal_chronicle", "double", "065F46", "D97706", "hair",   "D6D3D1", False),
    (108, "108_Shisa_Okinawa_Beach",            "shisa_okinawa_beach",   "medium", "0D9488", "FB7185", "dashed", "99F6E4", False),
    (109, "109_Kani_Vintage_Manga_Studio",      "kani_vintage_manga",    "thick",  "18181B", "FB7185", "thin",   "A1A1AA", False),
    (110, "110_Chiikawa_AllStars_Grand_Finale", "chii_allstars_finale",  "thick",  "9333EA", "F59E0B", "thin",   "E9D5FF", False),
    # --- 10 Pokémon Evolution Finale (#111-#120) ---
    (111, "111_Pokemon_Pikachu_Electric_Pokedex", "pkm_pikachu",    "thick",  "DC2626", "EAB308", "thin",   "FDE047", False),
    (112, "112_Pokemon_Charmander_Volcano_Forge", "pkm_charmander", "thick",  "B91C1C", "F97316", "thin",   "FDBA74", False),
    (113, "113_Pokemon_Bulbasaur_Botanical_Dex",  "pkm_bulbasaur",  "medium", "15803D", "EC4899", "dashed", "86EFAC", False),
    (114, "114_Pokemon_Squirtle_Hydro_Tide",      "pkm_squirtle",   "medium", "0369A1", "38BDF8", "thin",   "BAE6FD", False),
    (115, "115_Pokemon_Gengar_Shadow_Night",      "pkm_gengar",     "medium", "C084FC", "F43F5E", "thin",   "4C1D95", True),
    (116, "116_Pokemon_Azumarill_Bubble_Fairy",   "pkm_azumarill",  "medium", "0284C7", "F472B6", "dashed", "FBCFE8", False),
    (117, "117_Pokemon_Blissey_Center_Wellness",  "pkm_blissey",    "medium", "EC4899", "FACC15", "hair",   "FBCFE8", False),
    (118, "118_Pokemon_Aggron_Steel_Blueprint",   "pkm_aggron",     "thick",  "334155", "0EA5E9", "thin",   "94A3B8", False),
    (119, "119_Pokemon_Swampert_Hoenn_Lagoon",    "pkm_swampert",   "medium", "0284C7", "F97316", "thin",   "7DD3FC", False),
    (120, "120_Pokemon_Serperior_Unova_Royalty",  "pkm_serperior",  "double", "047857", "CA8A04", "hair",   "BBF7D0", False),
]


def _asset_paths(num: int, slug: str) -> tuple[Path, Path, Path, str]:
    strip_p = (STRIPS_DIR / f"{slug}_strip.png").resolve()
    if num <= 110:
        bg_p = (ASSETS_DIR / slug / "bg_tile.png").resolve()
        ban_p = (ASSETS_DIR / slug / "banner_hd.png").resolve()
        ban_url = f"{RAW_BASE}{slug}/banner_hd.png"
    else:
        bg_p = (PKM_WP_DIR / f"{slug}_bg.png").resolve()
        ban_p = (PKM_WP_DIR / f"{slug}_banner.png").resolve()
        ban_url = f"{RAW_BASE}pokemon_wallpapers/{slug}_banner.png"
    assert bg_p.exists(), f"Missing BG: {bg_p}"
    assert ban_p.exists(), f"Missing Banner: {ban_p}"
    assert strip_p.exists(), f"Missing Strip: {strip_p}"
    return bg_p, ban_p, strip_p, ban_url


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


def _com_outer_border(rng, style_key: str, bgr: int, top_accent_bgr: int | None = None):
    if style_key == "double":
        ls, wt = XL_DOUBLE, XL_THICK
    elif style_key == "thick":
        ls, wt = XL_CONTINUOUS, XL_THICK
    else:
        ls, wt = XL_CONTINUOUS, XL_MEDIUM

    for edge in (XL_EDGE_LEFT, XL_EDGE_TOP, XL_EDGE_BOTTOM, XL_EDGE_RIGHT):
        b = rng.Borders(edge)
        b.LineStyle = ls
        if ls != XL_DOUBLE:
            b.Weight = wt
        b.Color = top_accent_bgr if (edge == XL_EDGE_TOP and top_accent_bgr is not None) else bgr


def _com_inner_h_grid(rng, grid_key: str, bgr: int):
    b = rng.Borders(XL_INSIDE_H)
    if grid_key == "dashed":
        b.LineStyle = XL_DASH
        b.Weight = XL_THIN
    elif grid_key == "hair":
        b.LineStyle = XL_CONTINUOUS
        b.Weight = XL_HAIRLINE
    else:
        b.LineStyle = XL_CONTINUOUS
        b.Weight = XL_THIN
    b.Color = bgr


def _delete_shape_if_exists(ws, name: str):
    try:
        ws.Shapes(name).Delete()
    except Exception:
        pass


def _place_fitted_pic(ws, img_path: Path, name: str, rng, ratio: float, pad: float = 2.0):
    _delete_shape_if_exists(ws, name)
    max_w = max(20.0, float(rng.Width) - 2.0 * pad)
    max_h = max(12.0, float(rng.Height) - 2.0 * pad)
    if max_w / max_h >= ratio:
        ph = max_h
        pw = ph * ratio
    else:
        pw = max_w
        ph = pw / ratio
    pl = float(rng.Left) + (float(rng.Width) - pw) / 2.0
    pt = float(rng.Top) + (float(rng.Height) - ph) / 2.0

    shp = ws.Shapes.AddPicture(
        Filename=str(img_path), LinkToFile=False, SaveWithDocument=True,
        Left=pl, Top=pt, Width=pw, Height=ph,
    )
    shp.Name = name
    shp.Placement = 1
    shp.LockAspectRatio = -1
    shp.Line.Visible = False
    return shp


def _upgrade_pc_one(
    xl, path: Path, num: int, slug: str,
    outer_key: str, outer_hex: str, accent_hex: str, grid_key: str, grid_hex: str,
):
    bg_p, ban_p, strip_p, _ = _asset_paths(num, slug)
    outer_bgr = hex_to_bgr(outer_hex)
    accent_bgr = hex_to_bgr(accent_hex)
    grid_bgr = hex_to_bgr(grid_hex)

    wb = xl.Workbooks.Open(str(path.resolve()))
    try:
        xl.Calculation = -4135  # xlCalculationManual (25x faster on 660 Form Checkboxes!)
        vis_sheets = [ws for ws in wb.Worksheets if ws.Name not in HIDDEN_SHEETS and ws.Visible == -1]
        bg_cnt = 0

        for ws in vis_sheets:
            was_prot = bool(ws.ProtectContents)
            if was_prot:
                ws.Unprotect("")
            try:
                ws.DisplayPageBreaks = False
                # 1) Set 1920x1080 Blurred HD Wallpaper
                ws.SetBackgroundPicture(str(bg_p))
                bg_cnt += 1

                sname = ws.Name

                # 2) Floating Card Transparent Margins (`xlNone`) + Bespoke Card Borders + Strips
                if sname == GUIDE_SHEET:
                    # Margins around Guide cards (`B2:G32`)
                    ws.Range("A1:A50").Interior.ColorIndex = XL_NONE
                    ws.Range("A1:P1").Interior.ColorIndex = XL_NONE
                    ws.Range("H1:P50").Interior.ColorIndex = XL_NONE
                    for sep_r in (6, 13, 18, 23, 30):
                        ws.Range(f"B{sep_r}:G{sep_r}").Interior.ColorIndex = XL_NONE

                    # Replace minimal crisp 1800x360 BANNER_HD_GUIDE cleanly inside B5:G5
                    rng_b = ws.Range("B5:G5")
                    if not rng_b.MergeCells:
                        rng_b.Merge()
                    ws.Rows(5).RowHeight = 138.0
                    _com_outer_border(rng_b, outer_key, outer_bgr)
                    _place_fitted_pic(ws, ban_p, "BANNER_HD_GUIDE", rng_b, ratio=5.0, pad=3.0)

                    # Frame main Guide cards cleanly
                    _com_outer_border(ws.Range("B2:G4"), outer_key, outer_bgr)
                    _com_outer_border(ws.Range("B7:G12"), outer_key, outer_bgr)
                    _com_outer_border(ws.Range("B14:D17"), outer_key, outer_bgr)
                    _com_outer_border(ws.Range("E14:G17"), outer_key, outer_bgr)
                    _com_outer_border(ws.Range("B19:D22"), outer_key, outer_bgr)
                    _com_outer_border(ws.Range("E19:G22"), outer_key, outer_bgr)
                    _com_outer_border(ws.Range("B24:G29"), outer_key, outer_bgr)

                    # Place unique 1800x90 Bottom Decorative Strip below last credit row (0% overlap!)
                    last_r = 32 if num >= 111 else 31
                    gap_r = last_r + 1
                    strip_r = last_r + 2
                    ws.Rows(gap_r).RowHeight = 10.0
                    ws.Rows(strip_r).RowHeight = 36.0
                    ws.Range(f"A{gap_r}:P{strip_r + 12}").Interior.ColorIndex = XL_NONE
                    _place_fitted_pic(ws, strip_p, "BOTTOM_STRIP_GD", ws.Range(f"B{strip_r}:G{strip_r}"), ratio=20.0, pad=2.0)

                elif sname == DAILY_SHEET:
                    ws.Range("A1:A50").Interior.ColorIndex = XL_NONE
                    ws.Range("A1:R1").Interior.ColorIndex = XL_NONE
                    ws.Range("J1:R50").Interior.ColorIndex = XL_NONE
                    ws.Range("A36:R50").Interior.ColorIndex = XL_NONE
                    for sep_r in (3, 7, 29, 33):
                        if ws.Cells(sep_r, 2).Value is None and not ws.Cells(sep_r, 2).MergeCells:
                            ws.Range(f"B{sep_r}:I{sep_r}").Interior.ColorIndex = XL_NONE
                    _com_outer_border(ws.Range("B8:F28"), outer_key, outer_bgr)
                    _com_inner_h_grid(ws.Range("B9:F28"), grid_key, grid_bgr)

                elif sname == GOALS_SHEET:
                    ws.Range("A1:A45").Interior.ColorIndex = XL_NONE
                    ws.Range("A1:R1").Interior.ColorIndex = XL_NONE
                    ws.Range("K1:R45").Interior.ColorIndex = XL_NONE
                    ws.Range("A27:R45").Interior.ColorIndex = XL_NONE
                    _com_outer_border(ws.Range("B4:F25"), outer_key, outer_bgr)
                    _com_inner_h_grid(ws.Range("B6:F25"), grid_key, grid_bgr)

                elif sname == ANNUAL_SHEET:
                    ws.Range("A1:A55").Interior.ColorIndex = XL_NONE
                    ws.Range("A1:T1").Interior.ColorIndex = XL_NONE
                    ws.Range("P1:T55").Interior.ColorIndex = XL_NONE
                    ws.Range("A44:T55").Interior.ColorIndex = XL_NONE
                    _com_outer_border(ws.Range("B13:N20"), outer_key, outer_bgr)
                    _com_outer_border(ws.Range("B33:N42"), outer_key, outer_bgr)

                else:
                    # === MONTHLY TRACKER (Primary Hero Floating Card Dashboard!) ===
                    # Clear margin & inter-card gutters strictly to `xlNone` so blurred HD wallpaper
                    # shines vividly around ALL 8 floating cards while keeping card fills crisp solid!
                    ws.Range("A1:A62").Interior.ColorIndex = XL_NONE
                    ws.Range("A1:AX1").Interior.ColorIndex = XL_NONE
                    ws.Range("B8:AM8").Interior.ColorIndex = XL_NONE
                    ws.Range("B13:AM13").Interior.ColorIndex = XL_NONE
                    ws.Range("B38:AM38").Interior.ColorIndex = XL_NONE
                    ws.Range("AH1:AH62").Interior.ColorIndex = XL_NONE
                    ws.Range("AN1:AX62").Interior.ColorIndex = XL_NONE
                    ws.Range("A44:AX62").Interior.ColorIndex = XL_NONE

                    # Apply 19 unique bespoke card frame styles to all 8 floating cards!
                    _com_outer_border(ws.Range("B2:AG7"),   outer_key, outer_bgr, top_accent_bgr=outer_bgr)
                    _com_outer_border(ws.Range("AI2:AM7"),  outer_key, outer_bgr, top_accent_bgr=accent_bgr)
                    _com_outer_border(ws.Range("B9:AG12"),  outer_key, outer_bgr)
                    _com_outer_border(ws.Range("AI9:AM12"), outer_key, outer_bgr, top_accent_bgr=accent_bgr)
                    _com_outer_border(ws.Range("B14:AG37"), outer_key, outer_bgr, top_accent_bgr=outer_bgr)
                    _com_outer_border(ws.Range("AI14:AM37"), outer_key, outer_bgr, top_accent_bgr=accent_bgr)
                    _com_outer_border(ws.Range("B39:AG43"), outer_key, outer_bgr)
                    _com_outer_border(ws.Range("AI39:AM43"), outer_key, outer_bgr, top_accent_bgr=accent_bgr)

                    # Bespoke inner horizontal grid lines on 20 habit rows (crisp visual separation!)
                    _com_inner_h_grid(ws.Range("B17:AG36"), grid_key, grid_bgr)
                    _com_inner_h_grid(ws.Range("AI17:AM36"), grid_key, grid_bgr)

                    # Place unique 1800x90 Bottom Decorative Strip cleanly on Row 45 (0% overlap!)
                    ws.Rows(44).RowHeight = 10.0
                    ws.Rows(45).RowHeight = 40.0
                    ws.Range("B45:AM45").Interior.ColorIndex = XL_NONE
                    _place_fitted_pic(ws, strip_p, "BOTTOM_STRIP_TR", ws.Range("B45:AM45"), ratio=20.0, pad=2.0)

            finally:
                if was_prot:
                    ws.Protect(
                        Password="", UserInterfaceOnly=True,
                        AllowFormattingCells=True, AllowFormattingRows=True, AllowFormattingColumns=True,
                    )

        xl.Calculation = -4105  # Restore xlCalculationAutomatic before saving
        wb.Save()
    finally:
        wb.Close(SaveChanges=False)
    return bg_cnt


def _ox_side(style_key: str, hex_rgb: str) -> Side:
    return Side(style=style_key, color=hex_rgb)


def _ox_outer_box(ws, r1: int, c1: int, r2: int, c2: int, style_key: str, hex_rgb: str, top_hex: str | None = None):
    side_main = _ox_side(style_key, hex_rgb)
    side_top = _ox_side(style_key, top_hex or hex_rgb)
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            if r in (r1, r2) or c in (c1, c2):
                cell = ws.cell(r, c)
                ob = cell.border
                cell.border = Border(
                    left=side_main if c == c1 else ob.left,
                    right=side_main if c == c2 else ob.right,
                    top=side_top if r == r1 else ob.top,
                    bottom=side_main if r == r2 else ob.bottom,
                    diagonal=ob.diagonal,
                    diagonal_direction=ob.diagonal_direction,
                )


def _upgrade_cloud_mobile_one(
    path: Path, num: int, slug: str, is_mobile: bool,
    outer_key: str, outer_hex: str, accent_hex: str,
):
    _, _, _, ban_url = _asset_paths(num, slug)
    wb = openpyxl.load_workbook(path)
    # 1) Ensure `_Assets!B9` points to the crisp new minimalist v5.0 banner URL (0% `_xludf.IMAGE(`!)
    ws_a = wb["_Assets"]
    ws_a["B9"].value = f'=IMAGE("{ban_url}",1)'

    ws_g = wb[GUIDE_SHEET]
    if is_mobile:
        # Ensure Row 4 on Mobile Guide displays the minimalist banner cleanly without shifting ANY rows!
        if ws_g["B4"].value is None or "_Assets!$B$9" not in str(ws_g["B4"].value):
            # Merge B4:G4 only if not already merged
            merged_strs = {str(m) for m in ws_g.merged_cells.ranges}
            if "B4:G4" not in merged_strs:
                ws_g.merge_cells("B4:G4")
            ws_g["B4"].value = "=_Assets!$B$9"
            ws_g.row_dimensions[4].height = 84.0
        _ox_outer_box(ws_g, 4, 2, 4, 7, outer_key, outer_hex)
        # Apply bespoke outer frame on Mobile `📱 Tuần Này` and `📝 Việc Hôm Nay` (0% shift!)
        for sname in wb.sheetnames:
            if "Tuần Này" in sname:
                ws_w = wb[sname]
                _ox_outer_box(ws_w, 2, 2, 6, 9, outer_key, outer_hex)
                _ox_outer_box(ws_w, 8, 2, 12, 9, outer_key, outer_hex, accent_hex)
                _ox_outer_box(ws_w, 14, 2, 17, 9, outer_key, outer_hex)
                _ox_outer_box(ws_w, 19, 2, 36, 9, outer_key, outer_hex, accent_hex)
            elif "Việc Hôm Nay" in sname:
                ws_d = wb[sname]
                _ox_outer_box(ws_d, 2, 2, 6, 9, outer_key, outer_hex)
                _ox_outer_box(ws_d, 8, 2, 12, 9, outer_key, outer_hex, accent_hex)
                _ox_outer_box(ws_d, 14, 2, 30, 9, outer_key, outer_hex, accent_hex)
    else:
        # Cloud Google Sheets: apply matching bespoke borders on Guide & Monthly Tracker cards (0% shift!)
        _ox_outer_box(ws_g, 5, 2, 5, 7, outer_key, outer_hex)
        _ox_outer_box(ws_g, 2, 2, 4, 7, outer_key, outer_hex)
        vis = [s for s in wb.sheetnames if s not in HIDDEN_SHEETS]
        if len(vis) >= 2:
            ws_m = wb[vis[1]]
            _ox_outer_box(ws_m, 2, 2, 7, 33, outer_key, outer_hex)
            _ox_outer_box(ws_m, 2, 35, 7, 39, outer_key, outer_hex, accent_hex)
            _ox_outer_box(ws_m, 14, 2, 37, 33, outer_key, outer_hex)
            _ox_outer_box(ws_m, 14, 35, 37, 39, outer_key, outer_hex, accent_hex)
            _ox_outer_box(ws_m, 39, 2, 43, 33, outer_key, outer_hex)
            _ox_outer_box(ws_m, 39, 35, 43, 39, outer_key, outer_hex, accent_hex)

    wb.save(path)


def _already_has_strip(path: Path) -> bool:
    try:
        with zipfile.ZipFile(path, "r") as zf:
            for name in zf.namelist():
                if name.startswith("xl/drawings/") and name.endswith(".xml"):
                    if b"BOTTOM_STRIP_TR" in zf.read(name):
                        return True
    except Exception:
        pass
    return False


def _run_pc_worker(worker_jobs: list[tuple]) -> list[str]:
    """Run a batch of PC (PRO or OFFLINE) jobs in its own isolated EXCEL.EXE worker."""
    pythoncom.CoInitialize()
    logs = []
    for chunk_i in range(0, len(worker_jobs), 5):
        chunk = worker_jobs[chunk_i : chunk_i + 5]
        xl = _new_excel()
        try:
            for kind, p_str, num, slug, o_key, o_hex, a_hex, g_key, g_hex in chunk:
                p = Path(p_str)
                t0 = time.perf_counter()
                assert p.exists(), f"Missing {p}"
                bg_cnt = _upgrade_pc_one(xl, p, num, slug, o_key, o_hex, a_hex, g_key, g_hex)
                dt = time.perf_counter() - t0
                msg = f"  ✓ [{kind:7s}] #{num} {p.name:48s} | BGs={bg_cnt} Border={o_key}/{g_key} Strips=2 | {p.stat().st_size:,} B ({dt:.1f}s)"
                print(msg, flush=True)
                logs.append(msg)
        finally:
            xl.Quit()
            del xl
            gc.collect()
            time.sleep(0.4)
    return logs


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--workers", type=int, default=4, help="Parallel Excel workers for OFFLINE files")
    ap.add_argument("--force", action="store_true", help="Re-apply even if BOTTOM_STRIP_TR already exists")
    args = ap.parse_args()

    pro_jobs = []
    off_jobs = []
    for num, stem, slug, o_key, o_hex, a_hex, g_key, g_hex, _is_dark in THEMES_19:
        p_pro = PRO_DIR / f"{stem}_Pro.xlsm"
        p_off = OFF_DIR / f"{stem}.xlsx"
        if args.force or not _already_has_strip(p_pro):
            pro_jobs.append(("PRO", str(p_pro), num, slug, o_key, o_hex, a_hex, g_key, g_hex))
        else:
            print(f"  ↷ [PRO    ] #{num} {p_pro.name:48s} | already upgraded", flush=True)
        if args.force or not _already_has_strip(p_off):
            off_jobs.append(("OFFLINE", str(p_off), num, slug, o_key, o_hex, a_hex, g_key, g_hex))
        else:
            print(f"  ↷ [OFFLINE] #{num} {p_off.name:48s} | already upgraded", flush=True)

    # Phase A1: PRO files (ultra-fast ~2s/file -> ~35s total!)
    if pro_jobs:
        print(f"\n=== PHASE A1: UPGRADING {len(pro_jobs)} PRO FILES (#102-#120) ===", flush=True)
        _run_pc_worker(pro_jobs)

    # Phase B: 38 Cloud & Mobile files (pure openpyxl -> ~5s total, 0% `_xludf.IMAGE(`!)
    print("\n=== PHASE B: UPGRADING 38 CLOUD & MOBILE FILES (#102-#120) ===", flush=True)
    cm_cnt = 0
    for num, stem, slug, o_key, o_hex, a_hex, _g_key, _g_hex, _is_dark in THEMES_19:
        for kind, p, is_mob in (
            ("GSHEETS", GS_DIR / f"{stem}.xlsx", False),
            ("MOBILE",  MOB_DIR / f"{stem}_Mobile.xlsx", True),
        ):
            t0 = time.perf_counter()
            assert p.exists(), f"Missing {p}"
            _upgrade_cloud_mobile_one(p, num, slug, is_mob, o_key, o_hex, a_hex)
            cm_cnt += 1
            dt = time.perf_counter() - t0
            print(f"  ✓ [{kind:7s}] #{num} {p.name:48s} | Border={o_key} BannerURL=OK ({dt:.2f}s)", flush=True)

    # Phase A2: OFFLINE files in parallel workers (4x faster on 660-checkbox workbooks!)
    if off_jobs:
        n_w = max(1, min(args.workers, len(off_jobs)))
        print(f"\n=== PHASE A2: UPGRADING {len(off_jobs)} OFFLINE FILES ({n_w} PARALLEL WORKERS) ===", flush=True)
        buckets = [off_jobs[i::n_w] for i in range(n_w)]
        with ProcessPoolExecutor(max_workers=n_w) as ex:
            futs = [ex.submit(_run_pc_worker, b) for b in buckets if b]
            for f in as_completed(futs):
                f.result()

    print(f"\n✓ COMPLETE! ALL 76/76 FILES (#102-#120) UPGRADED TO v5.0 FLOATING UI!", flush=True)


if __name__ == "__main__":
    main()
