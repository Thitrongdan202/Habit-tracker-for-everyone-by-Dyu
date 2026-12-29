"""
build_v2_editorial_121_130.py — Version 2 Editorial Habit & Focus Studio Builder (#121-#130, 40 files).

Outputs strictly into `templates_v2/` (ZERO changes to legacy `templates/` #01-#120!):
  1. `templates_v2/pro_macro/121..130_*_Pro.xlsm` (10 files):
       - Monochrome Editorial Pastel Stationery UI (pure #FFFFFF canvas, 0 gridlines, Georgia + Segoe UI)
       - Top Navigation Bar + Zen Mode (safe Workbook_BeforeClose + Workbook_Deactivate restore)
       - Non-blocking Application.OnTime Focus Countdown Timer (15p/25p/50p) + Win32 MCI MP3/WAV player
         + auto soft_chime.wav on completion
       - Subtle 5pt EaseOutBack Mascot micro-motion ONLY (ZERO particles, fireworks, or toasts)
       - Native Pre-Placed 800x800 Sprite Stacks + OOXML Sprite-Aware & SHA-256 Media Deduplication
  2. `templates_v2/excel_universal_offline/121..130_*.xlsx` (10 files):
       - Macro-free Excel 2016-365 Win/Mac: Live Target Countdown formula + Lo-Fi link, Dynamic Offline
         Linked Pictures (empty-assets-first 33x fast build!), 527 Universal Form Control Checkboxes,
         Monochrome Smooth Charts & 365-Day Yearly Heatmap
  3. `templates_v2/google_sheets_edition/121..130_*.xlsx` (10 files):
       - Zero `_xludf.IMAGE(`, `_Assets!B2:B7` + `_Assets!B9` banner via `=IMAGE(...,1)`,
         Live Target Countdown + Lo-Fi link, Smooth Charts & 365-Day Yearly Heatmap
  4. `templates_v2/mobile_portrait_sheets/121..130_*_Mobile.xlsx` (10 files):
       - Portrait 8-col monochrome mobile layout (0 `_xludf.IMAGE(`, 7-col T2-CN checkboxes)

Usage:
    python -u scripts/v2_editorial/build_v2_editorial_121_130.py [--only 121 122 126] [--editions pro offline gsheets mobile]
"""
from __future__ import annotations

import argparse
import calendar
import contextlib
import ctypes
from ctypes import wintypes
import datetime
import gc
import hashlib
import os
import random
import re
import shutil
import subprocess
import sys
import threading
import time
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from pathlib import Path
from types import SimpleNamespace

from PIL import Image
import win32com.client as win32
import xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell, xl_col_to_name

V2_DIR = Path(__file__).resolve().parent
ROOT = V2_DIR.parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
sys.path.insert(0, str(V2_DIR))

from editorial_tokens import EDITORIAL_ANIMALS, EditorialAnimal, blend_hex, verify_editorial_contrast
from hx.core import Theme, REPO_RAW, REPO_URL, MONTHS_EN
from hx.tracker import Habit
from hx.mobile import build_mobile_workbook
import convert_offline_v30 as off_conv

ASSETS_ED_DIR = ROOT / "assets" / "editorial_animals_121_130"
ICONS_DIR = V2_DIR / "rendered_icons"
BANNERS_DIR = V2_DIR / "rendered_banners"
CARDS_DIR = V2_DIR / "rendered_cards"
VBA_CLOCK_PATH = ROOT / "vba_scripts" / "modFocusClock.bas"
VBA_STATE_PATH = ROOT / "vba_scripts" / "modEditorialState.bas"

BUILD_TMP = ROOT / "_build_tmp"
OUT_V2 = ROOT / "templates_v2"
PRO_DIR = OUT_V2 / "pro_macro"
OFF_DIR = OUT_V2 / "excel_universal_offline"
GS_DIR = OUT_V2 / "google_sheets_edition"
MOB_DIR = OUT_V2 / "mobile_portrait_sheets"

# Clean Editorial Sheet Names (ZERO emoji clutter!)
SH_GUIDE = "Hướng Dẫn"
SH_STUDIO = "Monthly Studio"
SH_TASKS = "Focus & Tasks"
SH_GOALS = "Yearly Goals"
SH_HEATMAP = "Yearly Heatmap"
SH_CALC = "_Calc"
SH_DB = "_Database"
SH_ASSETS = "_Assets"
HIDDEN_SHEETS = {SH_CALC, SH_DB, SH_ASSETS}

N_HABITS = 16
N_TASKS = 16
N_GOALS = 15

# Default branch for raw sprite URLs in Cloud/Mobile (`main` works permanently after merge;
# let's point to `main` or keep raw URL clean? Wait: during branch preview on GitHub,
# `main` won't have `editorial_animals_121_130/` until merged — wait: `v6-editorial-animals` vs `main`?
# Using `main` matches repo convention, or let's define `SPRITE_URL_BRANCH = "version2"` at top!)
SPRITE_URL_BRANCH = "version2"
RAW_V2_ASSETS = f"https://raw.githubusercontent.com/Thitrongdan202/Habit-tracker-for-everyone-by-Dyu/{SPRITE_URL_BRANCH}/assets/editorial_animals_121_130/"

THISWORKBOOK_V2_VBA = (
    "Option Explicit\r\n"
    "Private Sub Workbook_Open()\r\n"
    "    modEditorialState.InitV2Workbook\r\n"
    "End Sub\r\n"
    "Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)\r\n"
    "    modEditorialState.FlushAllV2Dirty\r\n"
    "End Sub\r\n"
    "Private Sub Workbook_BeforeClose(Cancel As Boolean)\r\n"
    "    modFocusClock.StopFocusTimer\r\n"
    "    modEditorialState.FlushAllV2Dirty\r\n"
    "    modFocusClock.SafeCloseCleanup\r\n"
    "End Sub\r\n"
    "Private Sub Workbook_Deactivate()\r\n"
    "    modFocusClock.RestoreZenUISafe\r\n"
    "End Sub\r\n"
    "Private Sub Workbook_SheetActivate(ByVal Sh As Object)\r\n"
    "    modEditorialState.HandleSheetActivateV2 Sh\r\n"
    "End Sub\r\n"
)

STUDIO_EVENT_VBA = (
    "Option Explicit\r\n"
    "Private Sub Worksheet_Change(ByVal Target As Range)\r\n"
    "    If Not Intersect(Target, Me.Range(\"S4,V4\")) Is Nothing Then\r\n"
    "        modEditorialState.HandleStudioMonthSwitch Me\r\n"
    "    ElseIf Not Intersect(Target, Me.Range(\"C18:AG33\")) Is Nothing Then\r\n"
    "        modEditorialState.HandleStudioTick Me, Target\r\n"
    "    ElseIf Not Intersect(Target, Me.Range(\"B18:B33,AH18:AH33\")) Is Nothing Then\r\n"
    "        modEditorialState.HandleStudioMetaEdit Me\r\n"
    "    End If\r\n"
    "End Sub\r\n"
)

SAMPLE_DAILY_TASKS = [
    (True,  "Hoàn thành 2 phiên Focus 25 phút cho việc ưu tiên số 1", "Công việc", "Cao",        "Tắt thông báo điện thoại"),
    (True,  "Rà soát danh sách việc tuần và gửi cập nhật tiến độ",    "Công việc", "Cao",        "Hoàn tất trước 11h30"),
    (True,  "Đọc 20 trang sách hoặc ghi chú bài học mới",             "Học tập",   "Trung bình", "Tóm tắt 3 ý chính"),
    (False, "Đi bộ giãn cơ 25 phút sau giờ làm việc",                 "Sức khỏe",  "Trung bình", "Không mang theo điện thoại"),
    (False, "Dọn gọn bàn học và chuẩn bị danh sách ngày mai",         "Cá nhân",   "Thấp",       "10 phút trước khi nghỉ"),
]

SAMPLE_YEARLY_GOALS = [
    (True,  "Duy trì sức khỏe thể chất bền vững",     "Đo chỉ số sức khỏe đầu tháng",     "Vận động tối thiểu 4 buổi/tuần",    "Giãn cơ và đi bộ 25 phút"),
    (True,  "Rèn thói quen tập trung sâu (Deep Work)", "Tổng kết số phiên Focus tháng",   "Đạt ít nhất 10 phiên Focus/tuần",   "2 phiên đồng hồ 25 phút mỗi sáng"),
    (True,  "Đọc trọn vẹn 12 cuốn sách hay",           "Hoàn thành 1 cuốn mỗi tháng",      "Đọc ít nhất 5 buổi/tuần",           "Đọc 15–20 trang trước khi ngủ"),
    (False, "Quản lý tài chính cá nhân chủ động",      "Cân đối ngân sách & tiết kiệm",    "Rà soát chi tiêu cuối tuần",        "Ghi chú chi tiêu phát sinh"),
    (False, "Nâng cao ngoại ngữ hoặc kỹ năng chuyên",  "Hoàn thành 1 chuyên đề nhỏ",       "Thực hành 3 buổi tập trung/tuần",   "Học 25 phút đều đặn"),
    (False, "Giữ không gian sống và làm việc gọn",     "Tổng vệ sinh 1 góc nhà mỗi tháng", "Giặt giũ và sắp xếp góc bàn",       "Dọn nhanh 10 phút buổi tối"),
    (False, "Ngủ đủ giấc và giữ nhịp sinh học êm",     "Đánh giá chất lượng giấc ngủ",     "Tối thiểu 5 đêm ngủ trước 23h",     "Tắt màn hình trước giờ ngủ 30 phút"),
]


def _hex_bgr(h: str) -> int:
    s = h.lstrip("#")
    return int(s[0:2], 16) + (int(s[2:4], 16) << 8) + (int(s[4:6], 16) << 16)


def _qs(name: str) -> str:
    return "'" + name.replace("'", "''") + "'"


def _stage_formula(pct_expr: str) -> str:
    return f"=1+({pct_expr}>0)+({pct_expr}>=CFG_THR_1)+({pct_expr}>=CFG_THR_2)+({pct_expr}>=CFG_THR_3)+({pct_expr}>=0.999)"


def _seed_month_grid(seed: int, habits: tuple[tuple[str, int, float], ...], month: int) -> list[list[bool]]:
    rnd = random.Random(seed + month * 41)
    n = len(habits)
    dim = calendar.monthrange(2026, month)[1]
    grid = [[False] * 31 for _ in range(N_HABITS)]
    ratios = [0.0, 0.25, 0.38, 0.50, 0.62, 0.75, 0.88, 1.00, 1.00, 0.75, 0.50, 0.88]
    for d in range(dim):
        if month == 10 and d >= 22:
            r_val = 0.0
        else:
            r_val = ratios[(d + month * 3 + rnd.randint(0, 2)) % len(ratios)]
        k = 0 if r_val <= 0 else (n if r_val >= 0.99 else max(1, min(n - 1, int(round(r_val * n)))))
        idxs = list(range(n))
        rnd.shuffle(idxs)
        for i in idxs[:k]:
            grid[i][d] = True
    return grid


def _month_summary(habits: tuple[tuple[str, int, float], ...], grid: list[list[bool]], yr: int, mo: int) -> dict:
    dim = calendar.monthrange(yr, mo)[1]
    n = len(habits)
    done = 0
    goal = 0
    best = 0
    for i, (_, g, _) in enumerate(habits):
        goal += min(g, dim)
        run = 0
        for d in range(dim):
            if grid[i][d]:
                done += 1
                run += 1
                best = max(best, run)
            else:
                run = 0
    grown = 0
    perf = 0
    for d in range(dim):
        cnt = sum(1 for i in range(n) if grid[i][d])
        pct = cnt / n if n else 0.0
        if pct >= 0.75 - 1e-6:
            grown += 1
        if pct >= 0.999:
            perf += 1
    return {
        "key": f"{yr:04d}-{mo:02d}", "yr": yr, "mo": mo,
        "done": done, "goal": goal, "pct": min(1.0, done / goal) if goal else 0.0,
        "grown": grown, "perf": perf, "best": best,
    }


# =========================================================================== #
#  1. BASE XLSXWRITER BUILDER (Pure White Editorial Monochrome Studio)
# =========================================================================== #
def build_v2_base(a: EditorialAnimal, edition: str) -> dict:
    """Build complete 5-tab + 3-hidden-tab Editorial Focus Studio workbook via xlsxwriter."""
    is_pro = (edition == "pro")
    is_gs = (edition == "gsheets")
    is_universal = edition in ("pro", "offline")

    if is_gs:
        GS_DIR.mkdir(parents=True, exist_ok=True)
        out_path = GS_DIR / f"{a.stem}.xlsx"
    else:
        stg = BUILD_TMP / "v2_editorial" / edition
        stg.mkdir(parents=True, exist_ok=True)
        out_path = stg / f"{a.stem}_base.xlsx"

    wb = xlsxwriter.Workbook(str(out_path))
    # Editorial Airy Typography:
    #   - Excel Desktop: Palatino Linotype (Regular/Italic) + Segoe UI (Regular)
    #   - Google Sheets: Lora (Regular/Italic) + Be Vietnam Pro (Regular)
    sans = "Be Vietnam Pro" if is_gs else "Segoe UI"
    serif = "Lora" if is_gs else "Palatino Linotype"
    wb.formats[0].set_font_name(sans)
    wb.formats[0].set_font_size(10)

    fmt_cache: dict[tuple, object] = {}
    def F(**kw):
        props = {"font_name": sans, "font_size": 9.5, "font_color": a.soft_ink, "bg_color": a.paper, "valign": "vcenter"}
        props.update(kw)
        key = tuple(sorted(props.items()))
        if key not in fmt_cache:
            fmt_cache[key] = wb.add_format(props)
        return fmt_cache[key]

    # Pre-seed 4 serene months (Jul..Oct 2026) so Yearly Heatmap glows immediately
    oct_grid = _seed_month_grid(a.num * 19, a.habits, 10)
    seed_months = [
        (2026, 7, _seed_month_grid(a.num * 19, a.habits, 7)),
        (2026, 8, _seed_month_grid(a.num * 19, a.habits, 8)),
        (2026, 9, _seed_month_grid(a.num * 19, a.habits, 9)),
        (2026, 10, oct_grid),
    ]

    # Create worksheets in exact clean order
    ws_calc = wb.add_worksheet(SH_CALC)
    ws_guide = wb.add_worksheet(SH_GUIDE)
    ws_studio = wb.add_worksheet(SH_STUDIO)
    ws_tasks = wb.add_worksheet(SH_TASKS)
    ws_goals = wb.add_worksheet(SH_GOALS)
    ws_hm = wb.add_worksheet(SH_HEATMAP)
    ws_db = wb.add_worksheet(SH_DB)
    ws_assets = wb.add_worksheet(SH_ASSETS)

    q_st = _qs(SH_STUDIO)
    q_tk = _qs(SH_TASKS)
    q_gl = _qs(SH_GOALS)
    q_hm = _qs(SH_HEATMAP)
    q_gd = _qs(SH_GUIDE)
    q_db = _qs(SH_DB)
    q_ca = _qs(SH_CALC)
    q_as = _qs(SH_ASSETS)

    # Pure-ASCII Named Anchors (zero Vietnamese literals in VBA!)
    wb.define_name("ANCHOR_V2_GUIDE",   f"={q_gd}!$B$2")
    wb.define_name("ANCHOR_V2_STUDIO",  f"={q_st}!$S$4")
    wb.define_name("ANCHOR_V2_TASKS",   f"={q_tk}!$D$4")
    wb.define_name("ANCHOR_V2_GOALS",   f"={q_gl}!$H$3")
    wb.define_name("ANCHOR_V2_HEATMAP", f"={q_hm}!$B$4")

    # ==================================================================
    #  HIDDEN SHEET 1: `_Calc` (Non-overlapping calculation engine)
    # ==================================================================
    ws_calc.hide_gridlines(2)
    for i, m in enumerate(MONTHS_EN):
        ws_calc.write(i, 35, m)                # AJ1:AJ12
    for i, y in enumerate(range(2024, 2041)):
        ws_calc.write_number(i, 36, y)         # AK1:AK17
    for d in range(1, 32):
        ws_calc.write_number(d - 1, 37, d)     # AL1:AL31
    for i, cat in enumerate(("Công việc", "Học tập", "Cá nhân", "Sức khỏe")):
        ws_calc.write(i, 38, cat)              # AM1:AM4
    for i, pr in enumerate(("Cao", "Trung bình", "Thấp")):
        ws_calc.write(i, 39, pr)               # AN1:AN3

    # Active Studio KPIs (Col C = col 2, rows 0..20)
    ws_calc.write_formula(0, 2, f"=IFERROR(MATCH({q_st}!$S$4,$AJ$1:$AJ$12,0),10)")   # C1: ActiveMonth
    ws_calc.write_formula(1, 2, f"={q_st}!$V$4")                                      # C2: ActiveYear
    ws_calc.write_formula(2, 2, "=DAY(DATE($C$2,$C$1+1,0))")                          # C3: DaysInMonth
    ws_calc.write_formula(3, 2, f'=COUNTIF({q_st}!$B$18:$B$33,"?*")')                 # C4: ActiveHabits
    ws_calc.write_formula(4, 2, "=SUM($AG$18:$AG$33)")                                # C5: TotalChecksDone
    ws_calc.write_formula(5, 2, "=IFERROR(MIN(1,$C$5/$C$7),0)")                       # C6: OverallPct
    ws_calc.write_formula(6, 2, "=SUM($AH$18:$AH$33)")                                # C7: TotalGoal
    ws_calc.write_formula(7, 2, f'=IFERROR(MATCH(2,1/({q_st}!$C$34:$AG$34>0)),0)')    # C8: LastActiveDay
    # Wait: MATCH(2,1/(...)) is CSE array formula in Excel 2016! Use pure non-CSE MAX/COUNT instead:
    ws_calc.write_formula(7, 2, f'=COUNTIF({q_st}!$C$34:$AG$34,">0")')                # C8: ActiveDaysCount (non-CSE!)
    ws_calc.write_formula(8, 2, f'=COUNTIF({q_st}!$C$34:$AG$34,">="&CFG_THR_3)')      # C9: GrownDays
    ws_calc.write_formula(9, 2, f'=COUNTIF({q_st}!$C$34:$AG$34,">=0.999")')           # C10: PerfectDays
    ws_calc.write_formula(10, 2, "=MAX(0,$B$18:$AF$33)")                              # C11: BestStreak
    ws_calc.write_formula(13, 2, _stage_formula("$C$6"))                              # C14: HeroStageIdx (1..6)
    ws_calc.write(15, 2, "2026-10")                                                   # C16: LastLoadedKey (VBA)
    ws_calc.write_number(19, 2, 0)                                                    # C20: FocusSessionsToday
    ws_calc.write_number(20, 2, 0)                                                    # C21: FocusMinutesToday

    # Config & Pure-Vietnamese captions for Pure-ASCII VBA (Col E = col 4)
    ws_calc.write_boolean(0, 4, True)                                     # E1: CFG_MOTION_ENABLED
    ws_calc.write_boolean(1, 4, False)                                    # E2: CFG_ZEN_ACTIVE
    ws_calc.write(2, 4, a.primary)                                        # E3: CFG_PRIMARY_HEX
    ws_calc.write(3, 4, a.tint)                                           # E4: CFG_TINT_HEX
    ws_calc.write(4, 4, a.ink)                                            # E5: CFG_INK_HEX
    # Pure-Vietnamese captions for Pure-ASCII VBA in dedicated isolated Col BB (col 53 / Excel col 54)
    # ZERO overlap with streak matrix `_Calc!B18:AF33`!
    captions_bb = [
        (7,  "Sẵn sàng  •  Chọn 15p / 25p / 50p để bắt đầu"),             # BB8
        (8,  "Đang tập trung...  •  Chuông soft_chime.wav khi hết giờ"),   # BB9
        (9,  "Đã tạm dừng đồng hồ"),                                       # BB10
        (10, "Hoàn thành phiên tập trung!"),                               # BB11
        (11, "Sẵn sàng — Bấm Phát để nghe Cozy Focus Loop"),               # BB12
        (12, "Đang phát: "),                                               # BB13
        (13, "Đã tạm dừng"),                                               # BB14
        (14, "Hiệu ứng: Bật"),                                             # BB15
        (15, "Hiệu ứng: Tắt"),                                             # BB16
        (16, "Phát"),                                                      # BB17
        (17, "Tạm dừng"),                                                  # BB18
        (18, "Không thấy file nhạc — bấm Chọn MP3"),                       # BB19
    ]
    for r_cap, txt_cap in captions_bb:
        ws_calc.write(r_cap, 53, txt_cap)

    # Day 1..31 stage indices in `_Calc!B15:AF15` (0-based row 14, cols 1..31)
    for d in range(1, 32):
        st_col = xl_col_to_name(1 + d)  # C..AG
        ws_calc.write_formula(
            14, d,
            f'=IF({q_st}!{st_col}$15="",7,1+({q_st}!{st_col}$34>0)+({q_st}!{st_col}$34>=CFG_THR_1)'
            f'+({q_st}!{st_col}$34>=CFG_THR_2)+({q_st}!{st_col}$34>=CFG_THR_3)+({q_st}!{st_col}$34>=0.999))',
        )

    # Running Streak matrix `_Calc!B18:AF33` (0-based rows 17..32, cols 1..31)
    for i in range(N_HABITS):
        rr = 17 + i
        ex_r = rr + 1  # Excel row 18..33
        for d in range(1, 32):
            tr_c = xl_col_to_name(1 + d)
            prev = "0" if d == 1 else xl_rowcol_to_cell(rr, d - 1)
            ws_calc.write_formula(rr, d, f'=IF(AND({d}<=$C$3,{q_st}!{tr_c}{ex_r}=TRUE),{prev}+1,0)')
        ws_calc.write_formula(rr, 32, f'=IF({q_st}!$B{ex_r}="",0,COUNTIF($B{ex_r}:$AF{ex_r},">0"))')
        ws_calc.write_formula(rr, 33, f'=IF({q_st}!$B{ex_r}="",0,IF({q_st}!$AH{ex_r}="",$C$3,MIN({q_st}!$AH{ex_r},$C$3)))')

    # 12-Month Summary table `_Calc!AO2:AW13` (0-based rows 1..12, cols 40..48) for Yearly Heatmap
    for m in range(1, 13):
        rm = m
        sel_y = f"{q_hm}!$B$4"
        is_live = f"AND({sel_y}=$C$2,{m}=$C$1)"
        key_c = xl_rowcol_to_cell(rm, 41, True, True)
        ws_calc.write_number(rm, 40, m)
        ws_calc.write_formula(rm, 41, f'={sel_y}&"-"&TEXT({xl_rowcol_to_cell(rm, 40, True, True)},"00")')
        ws_calc.write_formula(rm, 42, f"=IF({is_live},$C$5,IFERROR(INDEX({q_db}!$AN$2:$AN$120,MATCH({key_c},{q_db}!$AK$2:$AK$120,0)),0))")
        ws_calc.write_formula(rm, 43, f"=IF({is_live},$C$7,IFERROR(INDEX({q_db}!$AO$2:$AO$120,MATCH({key_c},{q_db}!$AK$2:$AK$120,0)),0))")
        ws_calc.write_formula(rm, 44, f"=IFERROR(MIN(1,{xl_rowcol_to_cell(rm, 42)}/{xl_rowcol_to_cell(rm, 43)}),0)")
        ws_calc.write_formula(rm, 45, f"=IF({is_live},$C$9,IFERROR(INDEX({q_db}!$AQ$2:$AQ$120,MATCH({key_c},{q_db}!$AK$2:$AK$120,0)),0))")
        ws_calc.write_formula(rm, 46, f"=IF({is_live},$C$10,IFERROR(INDEX({q_db}!$AR$2:$AR$120,MATCH({key_c},{q_db}!$AK$2:$AK$120,0)),0))")
        ws_calc.write_formula(rm, 47, f"=IF({is_live},$C$11,IFERROR(INDEX({q_db}!$AS$2:$AS$120,MATCH({key_c},{q_db}!$AK$2:$AK$120,0)),0))")
        ws_calc.write_formula(rm, 48, _stage_formula(xl_rowcol_to_cell(rm, 44)))

    # Focus & Tasks / Yearly Goals stats in `_Calc!AZ1:AZ9` (col 51)
    ws_calc.write_formula(0, 51, f'=COUNTIFS({q_tk}!$C$8:$C$23,"?*",{q_tk}!$B$8:$B$23,TRUE)')
    ws_calc.write_formula(1, 51, f'=COUNTIF({q_tk}!$C$8:$C$23,"?*")')
    ws_calc.write_formula(2, 51, "=IFERROR($AZ$1/$AZ$2,0)")
    ws_calc.write_formula(3, 51, _stage_formula("$AZ$3"))
    ws_calc.write_formula(5, 51, f'=COUNTIFS({q_gl}!$C$7:$C$21,"?*",{q_gl}!$B$7:$B$21,TRUE)')
    ws_calc.write_formula(6, 51, f'=COUNTIF({q_gl}!$C$7:$C$21,"?*")')
    ws_calc.write_formula(7, 51, "=IFERROR($AZ$6/$AZ$7,0)")
    ws_calc.write_formula(8, 51, _stage_formula("$AZ$8"))

    # Soft Anti-Glare Tinted Paper Canvas Format (~95-96% lightness, zero white glare!)
    f_canvas = F(bg_color=a.canvas)

    # ==================================================================
    #  VISIBLE TAB 1: `Hướng Dẫn` (Minimalist Editorial Masthead + Guide)
    # ==================================================================
    ws_guide.hide_gridlines(2)
    ws_guide.set_tab_color(a.grad_start)
    ws_guide.set_zoom(86)
    ws_guide.set_column(0, 0, 3.0, f_canvas)
    ws_guide.set_column(1, 1, 28.0, f_canvas)   # B: Left card title (generous width, 0 clipping!)
    ws_guide.set_column(2, 3, 25.0, f_canvas)   # C:D: Left description
    ws_guide.set_column(4, 4, 28.0, f_canvas)   # E: Right card title (generous width, 0 clipping!)
    ws_guide.set_column(5, 6, 25.0, f_canvas)   # F:G: Right description
    ws_guide.set_column(7, 60, 3.0, f_canvas)
    ws_guide.set_row(0, 28 if is_pro else 14)

    ws_guide.set_row(1, 38)
    ws_guide.set_row(2, 24)
    ws_guide.set_row(3, 22)
    ver_label = "Version 2 · Pro Studio" if is_pro else ("Version 2 · Excel Offline" if edition == "offline" else "Version 2 · Google Sheets")
    ws_guide.merge_range(1, 1, 1, 6, f"{a.en_title}  —  {a.en_sub}  ·  Habit & Focus Studio",
                         F(font_name=serif, font_size=17, align="center", bg_color=a.hdr_band_pri, font_color=a.soft_ink,
                           bottom=1, bottom_color=a.border))
    ws_guide.merge_range(2, 1, 2, 6, a.vi_tagline,
                         F(font_name=serif, font_size=10.5, italic=True, align="center", bg_color=a.tint, font_color=a.primary_dark))
    ws_guide.merge_range(3, 1, 3, 6, f"{ver_label}  ·  Thiết kế Editorial Pastel chống chói  ·  5 trang tinh gọn",
                         F(font_size=8.8, align="center", bg_color=a.paper, font_color=a.muted,
                           bottom=1, bottom_color=a.border))

    ws_guide.set_row(4, 10)
    ws_guide.set_row(5, 236)  # Matches 1400x360 banner edge-to-edge across B6:G6 (fine-tuned in COM!)
    if is_gs:
        ws_guide.merge_range(5, 1, 5, 6, f'=IFERROR({q_as}!$B$9,"")', F(align="center", bg_color=a.tint, border=1, border_color=a.border))
    else:
        ws_guide.merge_range(5, 1, 5, 6, "", F(align="center", bg_color=a.tint, border=1, border_color=a.border))

    ws_guide.set_row(6, 12)
    # 2-Column Editorial Guide Cards (Rows 8..13 -> 0-based 7..12)
    ws_guide.set_row(7, 26)
    ws_guide.merge_range(7, 1, 7, 3, "CẤU TRÚC 5 TRANG STUDIO",
                         F(font_name=sans, font_size=9.0, align="left", indent=1, bg_color=a.hdr_band_pri, font_color=a.soft_ink,
                           top=1, top_color=a.border, bottom=1, bottom_color=a.border, left=1, left_color=a.border, right=1, right_color=a.border))
    ws_guide.merge_range(7, 4, 7, 6, "ĐỒNG HỒ FOCUS & CHUYỂN ĐỘNG MASCOT",
                         F(font_name=sans, font_size=9.0, align="left", indent=1, bg_color=a.hdr_band_sec, font_color=a.soft_ink,
                           top=1, top_color=a.secondary_border, bottom=1, bottom_color=a.secondary_border, left=1, left_color=a.secondary_border, right=1, right_color=a.secondary_border))

    left_rows = [
        ("Monthly Studio", "Đồng hồ tập trung có nhạc nền êm, thẻ linh vật tiến hóa 6 bước, lưới thói quen 31 ngày và biểu đồ mượt."),
        ("Focus & Tasks",  "Ghi nhanh công việc phát sinh trong ngày, phân loại ưu tiên và theo dõi tổng số phiên Focus."),
        ("Yearly Goals",   "Lập mục tiêu năm và chia nhỏ thành hành động cụ thể theo tháng, tuần và ngày."),
        ("Yearly Heatmap", "Bản đồ nhiệt kỷ luật 365 ngày 5 sắc độ pastel, tự động cập nhật khi đổi năm 2024–2040."),
        ("Hướng Dẫn",      "Tùy chỉnh ngưỡng tiến hóa (25% / 50% / 75%) và xem trước 6 trạng thái của nhân vật."),
    ]
    right_rows = [
        ("Đồng hồ không chặn nhập liệu", "Chọn 15p / 25p / 50p rồi nhấn Bắt đầu. Bạn vẫn tick ô hoặc gõ chữ bình thường trong lúc đồng hồ chạy." if is_pro
         else "Thẻ đếm ngược hiển thị số ngày còn lại tới ngày mục tiêu cá nhân hoàn toàn bằng công thức, không cần Macro."),
        ("Nhạc tập trung & Chuông dịu", "Nhấn Phát để nghe sẵn nhạc nền Cozy Focus Loop hoặc Chọn MP3 của riêng bạn. Hết giờ tự ngân chuông soft_chime.wav." if is_pro
         else "Nhấn liên kết nhạc Lo-Fi trên Monthly Studio. Trên Google Sheets có thể dán scripts/gs_v2_pomodoro_sidebar.gs để mở đồng hồ."),
        ("Vi-hiệu ứng Mascot tinh tế", "Khi đạt 100% ngày hoặc xong phiên Focus, nhân vật nhún nhẹ 5pt rất êm rồi trở lại đúng vị trí ban đầu."),
        ("Chế độ Zen Mode gọn mắt", "Bật Zen Mode trên thanh điều hướng để ẩn thanh công thức và tiêu đề cột. Đóng file Excel sẽ tự khôi phục giao diện gốc."),
        ("Đổi ảnh tùy biến dễ dàng", "Mở sheet ẩn _Assets để xem hoặc thay 6 hình PNG trong vùng B2:B7 theo sở thích cá nhân."),
    ]
    for i in range(5):
        rr = 8 + i
        ws_guide.set_row(rr, 48)
        bg_l = a.paper if i % 2 == 0 else a.tint_soft
        bg_r = a.paper if i % 2 == 0 else a.secondary_tint
        ws_guide.write(rr, 1, left_rows[i][0], F(font_name=serif, font_size=9.8, align="left", indent=1, text_wrap=True, bg_color=bg_l, font_color=a.primary_dark, bottom=1, bottom_color=a.border, left=1, left_color=a.border))
        ws_guide.merge_range(rr, 2, rr, 3, left_rows[i][1], F(font_size=9.2, align="left", indent=1, text_wrap=True, bg_color=bg_l, font_color=a.soft_ink, bottom=1, bottom_color=a.border, right=1, right_color=a.border))
        ws_guide.write(rr, 4, right_rows[i][0], F(font_name=serif, font_size=9.8, align="left", indent=1, text_wrap=True, bg_color=bg_r, font_color=a.secondary_dark, bottom=1, bottom_color=a.secondary_border, left=1, left_color=a.secondary_border))
        ws_guide.merge_range(rr, 5, rr, 6, right_rows[i][1], F(font_size=9.2, align="left", indent=1, text_wrap=True, bg_color=bg_r, font_color=a.soft_ink, bottom=1, bottom_color=a.secondary_border, right=1, right_color=a.secondary_border))

    ws_guide.set_row(13, 12)
    # 6-Stage Evolution Preview & Threshold Config (Rows 15..20 -> 0-based 14..19)
    ws_guide.set_row(14, 26)
    ws_guide.merge_range(14, 1, 14, 6, f"6 GIAI ĐOẠN TIẾN HÓA CỦA {a.en_title.upper()}  ·  NGƯỠNG TÙY CHỈNH",
                         F(font_name=sans, font_size=9.0, align="left", indent=1, bg_color=a.hdr_band_pri, font_color=a.soft_ink,
                           top=1, top_color=a.border, bottom=1, bottom_color=a.border, left=1, left_color=a.border, right=1, right_color=a.border))
    ws_guide.set_row(15, 26)
    ws_guide.write(15, 1, "Ngưỡng Stage 2:", F(font_size=9.0, align="right", indent=1, bg_color=a.tint, font_color=a.soft_ink, border=1, border_color=a.border))
    ws_guide.write_number(15, 2, 0.25, F(font_name=serif, font_size=10.5, align="center", num_format="0%", bg_color=a.paper, font_color=a.primary_dark, border=1, border_color=a.border))
    ws_guide.write(15, 3, "Ngưỡng Stage 3:", F(font_size=9.0, align="right", indent=1, bg_color=a.tint, font_color=a.soft_ink, border=1, border_color=a.border))
    ws_guide.write_number(15, 4, 0.50, F(font_name=serif, font_size=10.5, align="center", num_format="0%", bg_color=a.paper, font_color=a.primary_dark, border=1, border_color=a.border))
    ws_guide.write(15, 5, "Ngưỡng Stage 4:", F(font_size=9.0, align="right", indent=1, bg_color=a.tint, font_color=a.soft_ink, border=1, border_color=a.border))
    ws_guide.write_number(15, 6, 0.75, F(font_name=serif, font_size=10.5, align="center", num_format="0%", bg_color=a.paper, font_color=a.primary_dark, border=1, border_color=a.border))
    wb.define_name("CFG_THR_1", f"={q_gd}!$C$16")
    wb.define_name("CFG_THR_2", f"={q_gd}!$E$16")
    wb.define_name("CFG_THR_3", f"={q_gd}!$G$16")

    ws_guide.set_row(16, 22)
    ws_guide.set_row(17, 96)
    ws_guide.set_row(18, 28)
    st_subs = ["0% · Khởi điểm", "1–24% · Bước đầu", "25–49% · Vào nhịp", "50–74% · Ổn định", "75–99% · Gần trọn", "100% · Trọn vẹn"]
    static_pics = []
    for k in range(6):
        c = 1 + k
        ws_guide.write(16, c, f"Stage {k}", F(font_name=serif, font_size=9.4, align="center",
                                              bg_color=(a.hdr_band_sec if k == 5 else (a.tint if k % 2 == 0 else a.secondary_tint)),
                                              font_color=a.soft_ink,
                                              border=1, border_color=a.border))
        if is_universal:
            ws_guide.write_blank(17, c, None, F(bg_color=a.paper, border=1, border_color=a.border))
            static_pics.append({"name": f"Guide_Stage{k}", "sheet": SH_GUIDE, "r1": 17, "c1": c, "r2": 17, "c2": c, "formula": f"=_Assets!$B${2 + k}"})
        else:
            ws_guide.write_formula(17, c, f'=IFERROR({q_as}!$B${2 + k},"")', F(align="center", bg_color=a.paper, border=1, border_color=a.border))
        ws_guide.write(18, c, st_subs[k], F(font_name=serif, font_size=8.6, italic=True, align="center", bg_color=(a.warm_fill if k == 5 else a.paper),
                                            font_color=(a.warm_ink if k == 5 else a.muted), border=1, border_color=a.border))

    ws_guide.set_row(19, 10)
    ws_guide.set_row(20, 24)
    ws_guide.merge_range(20, 1, 20, 6, f"Habit & Focus Studio Version 2  ·  by Dyu (Thân Trọng Duy)  ·  {REPO_URL}",
                         F(font_name=serif, font_size=8.6, italic=True, align="center", bg_color=a.canvas, font_color=a.muted))

    # ==================================================================
    #  VISIBLE TAB 2: `Monthly Studio` (4-Layer Editorial Pastel + Anti-Glare Paper Canvas!)
    # ==================================================================
    ws_studio.hide_gridlines(2)
    ws_studio.set_tab_color(a.grad_start)
    ws_studio.set_zoom(64)
    ws_studio.set_column(0, 0, 2.6, f_canvas)       # A: soft anti-glare left margin
    ws_studio.set_column(1, 1, 53.0, f_canvas)      # B: Habit Name (~320pt + WrapText, 0 clipping on 50-char VN habits!)
    ws_studio.set_column(2, 32, 7.3, f_canvas)      # C..AG: Days 1..31 (~45pt wide -> 40pt crisp sprites!)
    ws_studio.set_column(33, 33, 8.0, f_canvas)     # AH: Goal
    ws_studio.set_column(34, 34, 11.5, f_canvas)    # AI: Progress bar
    ws_studio.set_column(35, 35, 7.5, f_canvas)     # AJ: Streak
    ws_studio.set_column(36, 75, 2.8, f_canvas)     # Outer right anti-glare paper canvas!

    ws_studio.set_row(0, 28 if is_pro else 14)   # Row 1: Sleek Gradient Top Nav Bar (~26pt)
    ws_studio.set_row(1, 12)                     # Row 2: Crisp white breathing gutter
    ws_studio.set_row(2, 24)                     # Row 3: Music Eyebrow / Mascot Header / Gallery Header
    ws_studio.set_row(3, 24)                     # Row 4: Track Title / Month-Year / Art Top
    ws_studio.set_row(4, 20)                     # Row 5: Music Live Status / KPI Top
    ws_studio.set_row(5, 22)                     # Row 6: Music Controls Top
    ws_studio.set_row(6, 24)                     # Row 7: Music Controls Bottom
    ws_studio.set_row(7, 11)                     # Row 8: Clean white gutter between Music & Timer
    ws_studio.set_row(8, 25)                     # Row 9: Slim Horizontal Focus Timer Bar (top half)
    ws_studio.set_row(9, 25)                     # Row 10: Slim Horizontal Focus Timer Bar (bottom half = 50pt!)
    ws_studio.set_row(10, 10)                    # Row 11: Clean white gutter between Timer & Butter-Cream Note
    ws_studio.set_row(11, 18)                    # Row 12: Warm Butter-Cream Accent Strip (top)
    ws_studio.set_row(12, 18)                    # Row 13: Warm Butter-Cream Accent Strip (bottom = 36pt)
    ws_studio.set_row(13, 14)                    # Row 14: Clean white gutter above 31-Day Grid

    # --- UPPER LEFT COLUMN (`B3:L13` -> cols 1..11): Music Mini-Card + Slim Timer Bar + Warm Note ---
    # 1) Music Mini-Card (`B3:L7`, Mist Lavender / Secondary Pastel `#EAE6F8`)
    for rr in range(2, 7):
        for cc in range(1, 12):
            ws_studio.write_blank(rr, cc, None, F(
                bg_color=a.secondary_tint,
                top=(1 if rr == 2 else 0), top_color=a.secondary_border,
                bottom=(1 if rr == 6 else 0), bottom_color=a.secondary_border,
                left=(1 if cc == 1 else 0), left_color=a.secondary_border,
                right=(1 if cc == 11 else 0), right_color=a.secondary_border,
            ))
    if is_gs:
        # Clean full-width `B3:L7` card on Google Sheets (flush left at B & flush right at L with Countdown below!)
        ws_studio.merge_range(2, 1, 2, 11, "AMBIENT  FOCUS  AUDIO",
                              F(font_size=7.8, align="left", indent=1, bg_color=a.secondary_tint, font_color=a.muted,
                                top=1, top_color=a.secondary_border, left=1, left_color=a.secondary_border, right=1, right_color=a.secondary_border))
        ws_studio.merge_range(3, 1, 3, 11, "Cozy Focus Loop",
                              F(font_name=serif, font_size=14.0, align="left", indent=1, bg_color=a.secondary_tint, font_color=a.soft_ink,
                                left=1, left_color=a.secondary_border, right=1, right_color=a.secondary_border))
        ws_studio.merge_range(4, 1, 4, 11, "Nhạc nền không lời tập trung (YouTube Lo-Fi)",
                              F(font_name=serif, font_size=9.0, italic=True, align="left", indent=1, bg_color=a.secondary_tint, font_color=a.secondary_dark,
                                left=1, left_color=a.secondary_border, right=1, right_color=a.secondary_border))
        ws_studio.merge_range(5, 1, 6, 11,
                              '=HYPERLINK("https://www.youtube.com/results?search_query=lofi+study+music+no+lyrics","Mở nhạc tập trung Lo-Fi không lời (YouTube)  ->")',
                              F(font_size=9.2, align="left", indent=1, bg_color=a.paper, font_color=a.primary_dark, underline=True,
                                border=1, border_color=a.secondary_border))
    else:
        ws_studio.merge_range(2, 1, 6, 1, "", F(bg_color=a.secondary_tint, top=1, bottom=1, left=1,
                                                top_color=a.secondary_border, bottom_color=a.secondary_border, left_color=a.secondary_border))
        ws_studio.merge_range(2, 2, 2, 11, "AMBIENT  FOCUS  AUDIO",
                              F(font_size=7.8, align="left", indent=1, bg_color=a.secondary_tint, font_color=a.muted,
                                top=1, top_color=a.secondary_border, right=1, right_color=a.secondary_border))
        ws_studio.merge_range(3, 2, 3, 11, "Cozy Focus Loop",
                              F(font_name=serif, font_size=14.0, align="left", indent=1, bg_color=a.secondary_tint, font_color=a.soft_ink,
                                right=1, right_color=a.secondary_border))
        if is_pro:
            ws_studio.merge_range(4, 2, 4, 11, "Sẵn sàng — Bấm Phát để nghe Cozy Focus Loop",
                                  F(font_name=serif, font_size=9.0, italic=True, align="left", indent=1, bg_color=a.secondary_tint, font_color=a.secondary_dark,
                                    right=1, right_color=a.secondary_border))
            ws_studio.merge_range(5, 2, 6, 11, "", F(bg_color=a.secondary_tint, bottom=1, bottom_color=a.secondary_border, right=1, right_color=a.secondary_border))
        else:
            ws_studio.merge_range(4, 2, 4, 11, "Nhạc nền không lời tập trung (YouTube Lo-Fi)",
                                  F(font_name=serif, font_size=9.0, italic=True, align="left", indent=1, bg_color=a.secondary_tint, font_color=a.secondary_dark,
                                    right=1, right_color=a.secondary_border))
            ws_studio.merge_range(5, 2, 6, 11,
                                  '=HYPERLINK("https://www.youtube.com/results?search_query=lofi+study+music+no+lyrics","Mở nhạc tập trung Lo-Fi không lời (YouTube)  ->")',
                                  F(font_size=9.2, align="left", indent=1, bg_color=a.paper, font_color=a.primary_dark, underline=True,
                                    border=1, border_color=a.secondary_border))

    # 2) Slim Horizontal Focus Timer Bar (`B9:L10` -> rows 8..9, exact height = 50pt, Soft Ice Blue `#E6F2FA`)
    for rr in (8, 9):
        for cc in range(1, 12):
            ws_studio.write_blank(rr, cc, None, F(
                bg_color=a.tint,
                top=(1 if rr == 8 else 0), top_color=a.border,
                bottom=(1 if rr == 9 else 0), bottom_color=a.border,
                left=(1 if cc == 1 else 0), left_color=a.border,
                right=(1 if cc == 11 else 0), right_color=a.border,
            ))
    if is_pro:
        ws_studio.merge_range(8, 1, 9, 1, "25 : 00",
                              F(font_name=sans, font_size=23, align="center",
                                bg_color=a.paper, font_color=a.soft_ink, border=1, border_color=a.border, num_format="@"))
        ws_studio.merge_range(8, 2, 9, 11, "", F(bg_color=a.tint, top=1, bottom=1, right=1,
                                                 top_color=a.border, bottom_color=a.border, right_color=a.border))
    else:
        # Flush `B9:L10` countdown bar: `Lora` Regular on Google Sheets, `Segoe UI` Regular on Excel Offline!
        ws_studio.merge_range(8, 1, 9, 1, '=MAX(0,DATE($K$10,$I$10,$G$10)-TODAY())&" ngày"',
                              F(font_name=(serif if is_gs else sans), font_size=20, align="center", valign="vcenter",
                                bg_color=a.paper, font_color=a.soft_ink, border=1, border_color=a.border))
        ws_studio.merge_range(8, 2, 9, 5, "Đếm ngược tới ngày mục tiêu: ",
                              F(font_name=sans, font_size=8.8, align="right", valign="vcenter", indent=1, text_wrap=True,
                                bg_color=a.tint, font_color=a.soft_ink,
                                top=1, bottom=1, right=1, top_color=a.border, bottom_color=a.border, right_color=a.border))
        ws_studio.merge_range(8, 6, 8, 7, "Ngày",
                              F(font_name=sans, font_size=7.8, align="center", valign="vcenter", bg_color=a.tint, font_color=a.muted,
                                top=1, left=1, right=1, top_color=a.border, left_color=a.border, right_color=a.border))
        ws_studio.merge_range(8, 8, 8, 9, "Tháng",
                              F(font_name=sans, font_size=7.8, align="center", valign="vcenter", bg_color=a.tint, font_color=a.muted,
                                top=1, left=1, right=1, top_color=a.border, left_color=a.border, right_color=a.border))
        ws_studio.merge_range(8, 10, 8, 11, "Năm",
                              F(font_name=sans, font_size=7.8, align="center", valign="vcenter", bg_color=a.tint, font_color=a.muted,
                                top=1, left=1, right=1, top_color=a.border, left_color=a.border, right_color=a.border))
        ws_studio.merge_range(9, 6, 9, 7, 31, F(font_name=serif, font_size=11, align="center", valign="vcenter", bg_color=a.paper, font_color=a.primary_dark, border=1, border_color=a.border))
        ws_studio.merge_range(9, 8, 9, 9, 12, F(font_name=serif, font_size=11, align="center", valign="vcenter", bg_color=a.paper, font_color=a.primary_dark, border=1, border_color=a.border))
        ws_studio.merge_range(9, 10, 9, 11, 2026, F(font_name=serif, font_size=11, align="center", valign="vcenter", bg_color=a.paper, font_color=a.primary_dark, border=1, border_color=a.border))

    # 3) Warm Butter-Cream Daily Accent Strip (`B12:L13` -> rows 11..12, `#FDF6DC` warm highlight!)
    if is_pro:
        ws_studio.merge_range(11, 1, 12, 6, "Sẵn sàng  ·  Chọn 15p / 25p / 50p để bắt đầu",
                              F(font_name=serif, font_size=9.2, italic=True, align="left", indent=1,
                                bg_color=a.warm_fill, font_color=a.warm_ink,
                                top=1, bottom=1, left=1, top_color=a.warm_border, bottom_color=a.warm_border, left_color=a.warm_border))
        ws_studio.merge_range(11, 7, 12, 11,
                              f'="Phiên Focus: "&{q_ca}!$C$20&" phiên  ·  "&{q_ca}!$C$21&" phút"',
                              F(font_size=8.6, align="right", indent=1,
                                bg_color=a.warm_fill, font_color=a.warm_ink,
                                top=1, bottom=1, right=1, top_color=a.warm_border, bottom_color=a.warm_border, right_color=a.warm_border))
    else:
        note_m = ("Mẹo Google Sheets: Dán scripts/gs_v2_pomodoro_sidebar.gs để mở đồng hồ Pomodoro."
                  if is_gs else "Bản Offline không Macro — Mở bản Pro (.xlsm) để dùng Đồng hồ phát nhạc tích hợp.")
        ws_studio.merge_range(11, 1, 12, 11, note_m,
                              F(font_name=serif, font_size=8.8, italic=True, align="left", indent=1,
                                bg_color=a.warm_fill, font_color=a.warm_ink, border=1, border_color=a.warm_border))

    # --- UPPER CENTER CARD (`N3:Z13` -> cols 13..25): Mascot Companion Card ---
    ws_studio.merge_range(2, 13, 2, 25, f"      LINH VẬT ĐỒNG HÀNH  ·  {a.en_title}",
                          F(font_name=sans, font_size=8.8, align="left", indent=1,
                            bg_color=a.hdr_band_pri, font_color=a.soft_ink,
                            top=1, top_color=a.border, bottom=1, bottom_color=a.border, left=1, left_color=a.border, right=1, right_color=a.border))
    for rr in range(3, 13):
        for cc in range(13, 26):
            ws_studio.write_blank(rr, cc, None, F(
                bg_color=a.tint,
                right=(1 if cc == 25 else 0), right_color=a.border,
                left=(1 if cc == 13 else 0), left_color=a.border,
                bottom=(1 if rr == 12 else 0), bottom_color=a.border,
            ))

    # Spacious Hero Mascot Portrait Bay (`N4:R12` -> cols 13..17, ~217 x 180pt!)
    dyn_anims = []
    if is_universal:
        ws_studio.merge_range(3, 13, 11, 17, "", F(align="center", bg_color=a.paper, border=1, border_color=a.border))
        dyn_anims.append({
            "name": "Anim_V2_Hero", "refers_to": f"=INDEX({SH_ASSETS}!$B$2:$B$7,{q_ca}!$C$14)",
            "sheet": SH_STUDIO, "r1": 3, "c1": 13, "r2": 11, "c2": 17, "align_bottom": False,
        })
    else:
        ws_studio.merge_range(3, 13, 11, 17, f'=IFERROR(INDEX({q_as}!$B$2:$B$7,MIN(6,MAX(1,{q_ca}!$C$14))),"")',
                              F(align="center", bg_color=a.paper, border=1, border_color=a.border))

    # Month & Year inline dropdowns (`S4:U4` & `V4:W4`) + Space for `<` `>` & Motion toggle (`X4:Z4`)
    ws_studio.merge_range(3, 18, 3, 20, "October",
                          F(font_name=serif, font_size=10.8, align="center", bg_color=a.paper, font_color=a.soft_ink, border=1, border_color=a.border))
    ws_studio.merge_range(3, 21, 3, 22, 2026,
                          F(font_name=serif, font_size=10.8, align="center", bg_color=a.paper, font_color=a.soft_ink, border=1, border_color=a.border))
    ws_studio.data_validation("S4", {"validate": "list", "source": f"={q_ca}!$AJ$1:$AJ$12"})
    ws_studio.data_validation("V4", {"validate": "list", "source": f"={q_ca}!$AK$1:$AK$17"})
    ws_studio.merge_range(3, 23, 3, 25, "" if is_pro else "2024–2040",
                          F(font_size=8.2, align="center", bg_color=a.tint, font_color=a.muted, right=1, right_color=a.border))

    # Big Airy Serif Overall % (`S5:Z7`) + Crisp Progress Bar (`S8:Z8`)
    ws_studio.merge_range(4, 18, 6, 25, f"={q_ca}!$C$6",
                          F(font_name=serif, font_size=32, align="center", num_format="0%",
                            bg_color=a.tint, font_color=a.soft_ink, right=1, right_color=a.border))
    ws_studio.merge_range(7, 18, 7, 25, f"={q_ca}!$C$6",
                          F(align="center", num_format=";;;", bg_color=a.paper, border=1, border_color=a.border))
    ws_studio.conditional_format("S8:Z8", {
        "type": "data_bar", "bar_color": a.primary, "bar_solid": True,
        "min_type": "num", "min_value": 0, "max_type": "num", "max_value": 1,
        "bar_border_color": a.primary,
    })

    # Dual-Pastel Mini KPIs (`S9:V10` Ice Blue Card + `W9:Z10` Mist Lavender Card)
    ws_studio.merge_range(8, 18, 8, 21, "CHUỖI TỐT NHẤT", F(font_size=7.6, align="center", bg_color=a.tint, font_color=a.muted))
    ws_studio.merge_range(9, 18, 9, 21, f'={q_ca}!$C$11&" ngày"', F(font_name=serif, font_size=13.0, align="center", bg_color=a.paper, font_color=a.primary_dark, border=1, border_color=a.border))
    ws_studio.merge_range(8, 22, 8, 25, "NGÀY 100%", F(font_size=7.6, align="center", bg_color=a.secondary_tint, font_color=a.muted, right=1, right_color=a.border))
    ws_studio.merge_range(9, 22, 9, 25, f'={q_ca}!$C$10&" ngày"', F(font_name=serif, font_size=13.0, align="center", bg_color=a.paper, font_color=a.secondary_dark, border=1, border_color=a.secondary_border))

    # Gentle Editorial Whisper (`S11:Z12`)
    w_args = ",".join('"' + w.replace('"', '""') + '"' for w in a.whispers)
    ws_studio.merge_range(10, 18, 11, 25, f"=CHOOSE({q_ca}!$C$14,{w_args})",
                          F(font_name=serif, font_size=9.4, italic=True, align="center", text_wrap=True, bg_color=a.tint, font_color=a.soft_ink, right=1, right_color=a.border))
    ws_studio.merge_range(12, 13, 12, 25, "Tiến hóa qua 6 giai đoạn theo tỷ lệ hoàn thành tháng",
                          F(font_name=serif, font_size=8.4, italic=True, align="left", indent=1, bg_color=a.paper, font_color=a.muted, border=1, border_color=a.border))

    # --- UPPER RIGHT CARD (`AB3:AJ13` -> cols 27..35): Astra Editorial Mood Showcase ---
    ws_studio.merge_range(2, 27, 2, 35, f"   GÓC CẢM HỨNG  ·  {a.en_sub}",
                          F(font_name=sans, font_size=8.8, align="left", indent=1,
                            bg_color=a.hdr_band_sec, font_color=a.soft_ink,
                            top=1, top_color=a.secondary_border, bottom=1, bottom_color=a.secondary_border, left=1, left_color=a.secondary_border, right=1, right_color=a.secondary_border))
    ws_studio.merge_range(3, 27, 9, 35, "", F(bg_color=a.secondary_tint, left=1, right=1, left_color=a.secondary_border, right_color=a.secondary_border))
    ws_studio.merge_range(10, 27, 12, 35, a.vi_tagline,
                          F(font_name=serif, font_size=9.2, italic=True, align="center", text_wrap=True,
                            bg_color=a.warm_fill, font_color=a.warm_ink, border=1, border_color=a.warm_border))

    # --- MIDDLE TIER (`B15:AJ34` -> rows 14..33, cols 1..35): 31-Day Alternating Pastel Grid ---
    ws_studio.set_row(14, 25)  # Row 15: Headers
    ws_studio.set_row(15, 20)  # Row 16: Weekdays
    ws_studio.set_row(16, 50)  # Row 17: BIG Crisp Daily Evolution Sprites (40pt x 40pt!)

    f_ghdr_main = F(font_name=sans, font_size=9.0, align="left", indent=1, bg_color=a.hdr_band_pri, font_color=a.soft_ink,
                    top=1, top_color=a.border, bottom=1, bottom_color=a.border, left=1, left_color=a.border, right=1, right_color=a.border)
    ws_studio.write(14, 1, "THÓI QUEN HÀNG NGÀY", f_ghdr_main)
    ws_studio.write(15, 1, f'="Đang theo dõi: "&{q_ca}!$C$4&" thói quen"', F(font_name=serif, font_size=8.8, italic=True, align="left", indent=1, bg_color=a.tint, font_color=a.muted, left=1, left_color=a.border, right=1, right_color=a.border))
    ws_studio.write(16, 1, f"{a.en_title}  ·  Tiến hóa ngày", F(font_name=serif, font_size=9.8, italic=True, align="left", indent=1, bg_color=a.paper, font_color=a.primary_dark, left=1, left_color=a.border, right=1, right_color=a.border, bottom=1, bottom_color=a.border))

    w_hdrs = a.week_headers
    w_tints = a.week_tints
    for d in range(1, 32):
        c = 1 + d  # C..AG
        wi = min(4, (d - 1) // 7)
        dc_ref = f"{xl_col_to_name(c)}$15"
        ws_studio.write_formula(14, c, f'=IF({d}<={q_ca}!$C$3,{d},"")',
                                F(font_name=serif, font_size=9.8, align="center", bg_color=w_hdrs[wi], font_color=a.soft_ink,
                                  top=1, top_color=a.border, bottom=1, bottom_color=a.border))
        ws_studio.write_formula(15, c, f'=IF({dc_ref}="","",CHOOSE(WEEKDAY(DATE({q_ca}!$C$2,{q_ca}!$C$1,{d}),2),"T2","T3","T4","T5","T6","T7","CN"))',
                                F(font_size=8.0, align="center", bg_color=w_tints[wi], font_color=a.muted))
        if is_universal:
            ws_studio.write_blank(16, c, None, F(bg_color=a.paper, bottom=1, bottom_color=a.border))
            dyn_anims.append({
                "name": f"Anim_V2_Day{d:02d}",
                "refers_to": f"=INDEX({SH_ASSETS}!$B$2:$B$8,{q_ca}!{xl_rowcol_to_cell(14, d, True, True)})",
                "sheet": SH_STUDIO, "r1": 16, "c1": c, "r2": 16, "c2": c, "align_bottom": True,
            })
        else:
            ws_studio.write_formula(16, c, f'=IF({dc_ref}="","",IFERROR(INDEX({q_as}!$B$2:$B$8,MIN(7,MAX(1,{q_ca}!{xl_rowcol_to_cell(14, d, True, True)}))),""))',
                                    F(align="center", bg_color=a.paper, bottom=1, bottom_color=a.border))

    f_ghdr_r = F(font_name=sans, font_size=8.8, align="center", bg_color=a.hdr_band_sec, font_color=a.soft_ink,
                 top=1, top_color=a.secondary_border, bottom=1, bottom_color=a.secondary_border)
    ws_studio.write(14, 33, "Mục tiêu", f_ghdr_r)
    ws_studio.write(14, 34, "Tiến độ", f_ghdr_r)
    ws_studio.write(14, 35, "Chuỗi", F(font_name=sans, font_size=8.8, align="center", bg_color=a.hdr_band_sec, font_color=a.soft_ink,
                                       top=1, top_color=a.secondary_border, bottom=1, bottom_color=a.secondary_border, right=1, right_color=a.secondary_border))
    for rc_i in (33, 34, 35):
        ws_studio.write_blank(15, rc_i, None, F(bg_color=a.secondary_tint, right=(1 if rc_i == 35 else 0), right_color=a.secondary_border))
        ws_studio.write_blank(16, rc_i, None, F(bg_color=a.paper, bottom=1, bottom_color=a.border, right=(1 if rc_i == 35 else 0), right_color=a.secondary_border))

    # 16 Habit Rows (`Rows 18..33` -> 0-based 17..32) — airy 29.5pt height + WrapText for Vietnamese accents!
    for i in range(N_HABITS):
        rr = 17 + i
        ex_r = rr + 1
        ws_studio.set_row(rr, 29.5)
        rbg = a.paper if i % 2 == 0 else a.tint_soft
        has_h = (i < len(a.habits))
        h_name = a.habits[i][0] if has_h else ""
        h_goal = a.habits[i][1] if has_h else ""

        ws_studio.write(rr, 1, h_name, F(font_size=9.6, align="left", indent=1, text_wrap=True, bg_color=rbg, font_color=a.soft_ink,
                                         left=1, left_color=a.border, right=1, right_color=a.border, bottom=1, bottom_color=a.border))
        for d in range(1, 32):
            c = 1 + d
            wi = min(4, (d - 1) // 7)
            chk_col = a.primary_dark if wi % 2 == 0 else a.secondary_dark
            f_chk = F(font_size=11.2, align="center", bg_color=rbg, font_color=chk_col, bottom=1, bottom_color=a.border, right=1, right_color=w_tints[wi])
            val = bool(oct_grid[i][d - 1]) if has_h else False
            if is_gs:
                ws_studio.write_boolean(rr, c, val, f_chk)
            else:
                ws_studio.insert_checkbox(rr, c, val, f_chk)

        if has_h:
            ws_studio.write_number(rr, 33, h_goal, F(font_size=9.0, align="center", bg_color=rbg, font_color=a.muted, bottom=1, bottom_color=a.border, left=1, left_color=a.border))
        else:
            ws_studio.write_blank(rr, 33, None, F(font_size=9.0, align="center", bg_color=rbg, font_color=a.muted, bottom=1, bottom_color=a.border, left=1, left_color=a.border))

        ws_studio.write_formula(rr, 34, f'=IF($B{ex_r}="","",IFERROR(MIN(1,{q_ca}!$AG{ex_r}/{q_ca}!$AH{ex_r}),0))',
                                F(font_size=8.8, align="center", num_format="0%", bg_color=rbg, font_color=a.soft_ink, bottom=1, bottom_color=a.border))
        ws_studio.write_formula(rr, 35, f'=IF($B{ex_r}="","",MAX({q_ca}!$B{ex_r}:$AF{ex_r}))',
                                F(font_name=serif, font_size=9.8, align="center", num_format="0", bg_color=rbg, font_color=a.secondary_dark,
                                  bottom=1, bottom_color=a.border, right=1, right_color=a.secondary_border))

    # Row 34 (0-based 33): Daily % Summary Row
    ws_studio.set_row(33, 25)
    ws_studio.write(33, 1, "Tỉ lệ hoàn thành ngày", F(font_name=serif, font_size=9.6, italic=True, align="left", indent=1, bg_color=a.tint, font_color=a.soft_ink, border=1, border_color=a.border))
    for d in range(1, 32):
        c = 1 + d
        cl = xl_col_to_name(c)
        ws_studio.write_formula(33, c, f'=IF({cl}$15="","",IFERROR(COUNTIFS($B$18:$B$33,"?*",{cl}$18:{cl}$33,TRUE)/{q_ca}!$C$4,0))',
                                F(font_size=8.0, align="center", num_format="0%", bg_color=a.tint, font_color=a.soft_ink, top=1, top_color=a.primary, bottom=1, bottom_color=a.border))
    ws_studio.write_formula(33, 33, f"={q_ca}!$C$7", F(font_size=9.0, align="center", bg_color=a.secondary_tint, font_color=a.muted, top=1, top_color=a.secondary, bottom=1, bottom_color=a.secondary_border))
    ws_studio.write_formula(33, 34, f"={q_ca}!$C$6", F(font_name=serif, font_size=10.2, align="center", num_format="0%", bg_color=a.secondary_tint, font_color=a.primary_dark, top=1, top_color=a.secondary, bottom=1, bottom_color=a.secondary_border))
    ws_studio.write_formula(33, 35, f"={q_ca}!$C$11", F(font_name=serif, font_size=10.2, align="center", num_format="0", bg_color=a.secondary_tint, font_color=a.secondary_dark, top=1, top_color=a.secondary, bottom=1, bottom_color=a.secondary_border, right=1, right_color=a.secondary_border))

    # 4-Layer Alternating Weekly Pastel Conditional Formatting on Grid (`C18:AG33`)
    ws_studio.conditional_format("AE18:AG33", {
        "type": "formula", "criteria": '=AE$15=""',
        "format": wb.add_format({"bg_color": a.paper, "font_color": a.paper}), "stop_if_true": True,
    })
    for wrng, cfill, cfont in (
        ("C18:I33",   a.checked_fill,     a.primary_dark),
        ("J18:P33",   a.checked_fill_alt, a.secondary_dark),
        ("Q18:W33",   a.checked_fill,     a.primary_dark),
        ("X18:AD33",  a.checked_fill_alt, a.secondary_dark),
        ("AE18:AG33", a.checked_fill,     a.primary_dark),
    ):
        ws_studio.conditional_format(wrng, {
            "type": "cell", "criteria": "==", "value": True,
            "format": wb.add_format({"bg_color": cfill, "font_color": cfont}),
        })
    ws_studio.conditional_format("AI18:AI33", {
        "type": "data_bar", "bar_color": a.primary, "bar_solid": True,
        "min_type": "num", "min_value": 0, "max_type": "num", "max_value": 1,
        "bar_border_color": a.primary,
    })
    ws_studio.conditional_format("C34:AG34", {
        "type": "2_color_scale", "min_type": "num", "min_value": 0, "max_type": "num", "max_value": 1,
        "min_color": a.tint, "max_color": a.checked_fill_alt,
    })

    # --- LOWER TIER (`B36:AJ44` -> rows 35..43): Wide Smooth Chart + Warm Reflection Card ---
    ws_studio.set_row(34, 14)  # White editorial gutter
    for rr in range(35, 44):
        ws_studio.set_row(rr, 22)

    ch = wb.add_chart({"type": "area"})
    ch.add_series({
        "name": "Hoàn thành",
        "categories": f"={q_st}!$C$15:$AG$15",
        "values": f"={q_st}!$C$34:$AG$34",
        "fill": {"color": a.primary, "transparency": 74},
        "border": {"none": True},
    })
    ln = wb.add_chart({"type": "line"})
    ln.add_series({
        "name": "Xu hướng",
        "categories": f"={q_st}!$C$15:$AG$15",
        "values": f"={q_st}!$C$34:$AG$34",
        "line": {"color": a.grad_end, "width": 2.1},
        "smooth": True,
        "marker": {"type": "circle", "size": 5, "fill": {"color": a.primary}, "border": {"color": "#FFFFFF", "width": 0.9}},
    })
    ch.combine(ln)
    ch.set_title({"name": f"Nhịp kỷ luật trong tháng  ·  {a.en_title}",
                  "name_font": {"name": serif, "size": 10.5, "bold": False, "color": a.soft_ink}})
    ch.set_y_axis({"min": 0, "max": 1, "major_unit": 0.25, "num_format": "0%",
                   "num_font": {"name": sans, "size": 8.4, "color": a.muted}, "line": {"none": True},
                   "major_gridlines": {"visible": True, "line": {"color": a.border, "width": 0.5, "dash_type": "dash"}}})
    ch.set_x_axis({"num_font": {"name": sans, "size": 8.2, "color": a.muted}, "line": {"color": a.border},
                   "major_tick_mark": "none", "position_axis": "on_tick"})
    ch.set_legend({"none": True})
    ch.set_chartarea({"border": {"color": a.border, "width": 0.85}, "fill": {"color": a.paper}})
    ch.set_plotarea({"layout": {"x": 0.04, "y": 0.18, "width": 0.94, "height": 0.68}, "fill": {"color": a.paper}})
    ch.set_size({"width": 1800, "height": 264})
    ws_studio.insert_chart(35, 1, ch, {"x_offset": 0, "y_offset": 0})

    # Right Editorial Reflection Card (`AB36:AJ44` -> cols 27..35)
    ws_studio.merge_range(35, 27, 35, 35, "GHI CHÚ & SUY NGẪM THÁNG NÀY",
                          F(font_name=sans, font_size=8.8, align="left", indent=1, bg_color=a.hdr_band_sec, font_color=a.soft_ink,
                            top=1, top_color=a.secondary_border, bottom=1, bottom_color=a.secondary_border, left=1, left_color=a.secondary_border, right=1, right_color=a.secondary_border))
    ws_studio.merge_range(36, 27, 39, 35, "", F(bg_color=a.secondary_tint, left=1, left_color=a.secondary_border, right=1, right_color=a.secondary_border))
    ws_studio.merge_range(40, 27, 43, 35,
                          "Ghi lại 1 điều bạn muốn duy trì hoặc 1 bài học dịu dàng trong tháng này...",
                          F(font_name=serif, font_size=9.2, italic=True, align="left", valign="top", indent=1, text_wrap=True,
                            bg_color=a.warm_fill, font_color=a.warm_ink, border=1, border_color=a.warm_border))

    # ==================================================================
    #  VISIBLE TAB 3: `Focus & Tasks` (Daily One-Off Tasks + Focus Log)
    # ==================================================================
    ws_tasks.hide_gridlines(2)
    ws_tasks.set_tab_color(a.grad_start)
    ws_tasks.set_zoom(88)
    ws_tasks.set_column(0, 0, 3.0, f_canvas)
    ws_tasks.set_column(1, 1, 6.5, f_canvas)
    ws_tasks.set_column(2, 2, 48.0, f_canvas)   # C: CÔNG VIỆC TRONG NGÀY (generous + WrapText!)
    ws_tasks.set_column(3, 3, 14.5, f_canvas)
    ws_tasks.set_column(4, 4, 14.5, f_canvas)
    ws_tasks.set_column(5, 5, 32.0, f_canvas)   # F: Ghi chú (generous + WrapText!)
    ws_tasks.set_column(6, 6, 2.8, f_canvas)
    ws_tasks.set_column(7, 7, 31.0, f_canvas)
    ws_tasks.set_column(8, 60, 3.0, f_canvas)
    ws_tasks.set_row(0, 28 if is_pro else 14)
    ws_tasks.set_row(1, 34)
    ws_tasks.set_row(2, 10)
    ws_tasks.set_row(3, 28)
    ws_tasks.set_row(4, 10)
    ws_tasks.set_row(5, 16)
    ws_tasks.set_row(6, 26)

    ws_tasks.merge_range(1, 1, 1, 7, f"Focus & Daily Tasks  —  {a.en_title}",
                         F(font_name=serif, font_size=15, align="left", indent=1, bg_color=a.hdr_band_pri, font_color=a.soft_ink,
                           bottom=1, bottom_color=a.border))
    ws_tasks.merge_range(3, 1, 3, 2, "NGÀY ĐANG GHI CHÉP", F(font_size=8.6, align="center", bg_color=a.tint, font_color=a.soft_ink, border=1, border_color=a.border))
    ws_tasks.write_number(3, 3, 21, F(font_name=serif, font_size=12, align="center", bg_color=a.paper, font_color=a.primary_dark, border=1, border_color=a.border))
    ws_tasks.write(3, 4, "October", F(font_name=serif, font_size=11, align="center", bg_color=a.paper, font_color=a.primary_dark, border=1, border_color=a.border))
    ws_tasks.write_number(3, 5, 2026, F(font_name=serif, font_size=12, align="center", bg_color=a.paper, font_color=a.primary_dark, border=1, border_color=a.border))
    ws_tasks.data_validation("D4", {"validate": "list", "source": f"={q_ca}!$AL$1:$AL$31"})
    ws_tasks.data_validation("E4", {"validate": "list", "source": f"={q_ca}!$AJ$1:$AJ$12"})
    ws_tasks.data_validation("F4", {"validate": "list", "source": f"={q_ca}!$AK$1:$AK$17"})
    ws_tasks.write_formula(3, 7, f'="Phiên Focus hôm nay: "&{q_ca}!$C$20&" phiên ("&{q_ca}!$C$21&"p)"',
                           F(font_size=9.0, align="center", bg_color=a.warm_fill, font_color=a.warm_ink, border=1, border_color=a.warm_border))

    for cc, lbl in ((1, "Xong"), (2, "CÔNG VIỆC TRONG NGÀY"), (3, "Nhóm"), (4, "Ưu tiên"), (5, "Ghi chú")):
        ws_tasks.write(6, cc, lbl, F(font_name=sans, font_size=8.8, align="center", bg_color=a.hdr_band_pri, font_color=a.soft_ink,
                                     top=1, top_color=a.border, bottom=1, bottom_color=a.border, left=1, left_color=a.border, right=1, right_color=a.border))

    for i in range(N_TASKS):
        rr = 7 + i
        ws_tasks.set_row(rr, 34 if i < len(SAMPLE_DAILY_TASKS) else 28)
        rbg = a.paper if i % 2 == 0 else a.tint_soft
        if i < len(SAMPLE_DAILY_TASKS):
            done, tnm, cat, prio, note = SAMPLE_DAILY_TASKS[i]
        else:
            done, tnm, cat, prio, note = False, "", "", "", ""
        f_cb = F(font_size=11, align="center", bg_color=rbg, font_color=a.primary_dark, border=1, border_color=a.border)
        if is_gs:
            ws_tasks.write_boolean(rr, 1, done, f_cb)
        else:
            ws_tasks.insert_checkbox(rr, 1, done, f_cb)
        ws_tasks.write(rr, 2, tnm, F(font_size=9.5, align="left", indent=1, text_wrap=True, bg_color=rbg, font_color=a.soft_ink, border=1, border_color=a.border))
        ws_tasks.write(rr, 3, cat, F(font_size=9, align="center", bg_color=rbg, font_color=a.muted, border=1, border_color=a.border))
        ws_tasks.write(rr, 4, prio, F(font_size=9, align="center", bg_color=rbg, font_color=a.secondary_dark, border=1, border_color=a.border))
        ws_tasks.write(rr, 5, note, F(font_size=9, align="left", indent=1, text_wrap=True, bg_color=rbg, font_color=a.muted, border=1, border_color=a.border))
    ws_tasks.data_validation("D8:D23", {"validate": "list", "source": f"={q_ca}!$AM$1:$AM$4"})
    ws_tasks.data_validation("E8:E23", {"validate": "list", "source": f"={q_ca}!$AN$1:$AN$3"})
    ws_tasks.conditional_format("B8:B23", {
        "type": "cell", "criteria": "==", "value": True,
        "format": wb.add_format({"bg_color": a.checked_fill, "font_color": a.primary_dark}),
    })

    # Right Sidebar on `Focus & Tasks`: Progress Summary + Vignette 2 + Warm Note
    ws_tasks.write(6, 7, "TIẾN ĐỘ NGÀY", F(font_name=sans, font_size=8.8, align="center", bg_color=a.hdr_band_sec, font_color=a.soft_ink, border=1, border_color=a.secondary_border))
    ws_tasks.merge_range(7, 7, 9, 7, f"={q_ca}!$AZ$3", F(font_name=serif, font_size=26, align="center", num_format="0%", bg_color=a.paper, font_color=a.soft_ink, border=1, border_color=a.secondary_border))
    ws_tasks.write_formula(10, 7, f'={q_ca}!$AZ$1&" / "&{q_ca}!$AZ$2&" việc đã hoàn thành"', F(font_size=8.8, align="center", bg_color=a.secondary_tint, font_color=a.secondary_dark, border=1, border_color=a.secondary_border))
    ws_tasks.merge_range(12, 7, 17, 7, "", F(bg_color=a.secondary_tint, border=1, border_color=a.secondary_border))  # mood_card_2
    ws_tasks.write(19, 7, "ĐIỂM NHẤN HÔM NAY", F(font_name=sans, font_size=8.8, align="center", bg_color=a.hdr_band_sec, font_color=a.soft_ink, border=1, border_color=a.secondary_border))
    ws_tasks.merge_range(20, 7, 22, 7, "Hoàn thành gọn 2 việc quan trọng nhất trước 16h để buổi tối thật thảnh thơi.",
                         F(font_name=serif, font_size=9.2, italic=True, align="left", valign="top", indent=1, text_wrap=True, bg_color=a.warm_fill, font_color=a.warm_ink, border=1, border_color=a.warm_border))

    # ==================================================================
    #  VISIBLE TAB 4: `Yearly Goals` (Editorial Annual Goals Planner)
    # ==================================================================
    ws_goals.hide_gridlines(2)
    ws_goals.set_tab_color(a.grad_start)
    ws_goals.set_zoom(86)
    ws_goals.set_column(0, 0, 3.0, f_canvas)
    ws_goals.set_column(1, 1, 6.0, f_canvas)
    for c in range(2, 6):
        ws_goals.set_column(c, c, 28.0, f_canvas)
    ws_goals.set_column(6, 6, 2.8, f_canvas)
    ws_goals.set_column(7, 7, 27.0, f_canvas)
    ws_goals.set_column(8, 60, 3.0, f_canvas)
    ws_goals.set_row(0, 28 if is_pro else 14)
    ws_goals.set_row(1, 34)
    ws_goals.set_row(2, 28)
    ws_goals.set_row(3, 10)
    ws_goals.set_row(5, 26)

    ws_goals.merge_range(1, 1, 1, 5, f"Yearly Goals & Habits  —  {a.en_title}",
                         F(font_name=serif, font_size=15, align="left", indent=1, bg_color=a.hdr_band_pri, font_color=a.soft_ink, bottom=1, bottom_color=a.border))
    ws_goals.write(1, 7, "NĂM MỤC TIÊU", F(font_size=8.6, align="center", bg_color=a.hdr_band_sec, font_color=a.soft_ink, border=1, border_color=a.secondary_border))
    ws_goals.write_number(2, 7, 2026, F(font_name=serif, font_size=14, align="center", bg_color=a.paper, font_color=a.soft_ink, border=1, border_color=a.secondary_border))
    ws_goals.data_validation("H3", {"validate": "list", "source": f"={q_ca}!$AK$1:$AK$17"})
    ws_goals.merge_range(2, 1, 2, 5, "Chuyển hóa mục tiêu năm thành nhịp hành động nhẹ nhàng theo Tháng, Tuần và Ngày.",
                         F(font_name=serif, font_size=9.5, italic=True, align="left", indent=1, bg_color=a.warm_fill, font_color=a.warm_ink, bottom=1, bottom_color=a.warm_border))

    for cc, lbl in ((1, "Đạt"), (2, "MỤC TIÊU NĂM"), (3, "Hành động tháng"), (4, "Hành động tuần"), (5, "Thói quen ngày")):
        ws_goals.write(5, cc, lbl, F(font_name=sans, font_size=8.8, align="center", bg_color=a.hdr_band_pri, font_color=a.soft_ink, border=1, border_color=a.border))

    for i in range(N_GOALS):
        rr = 6 + i
        ws_goals.set_row(rr, 36 if i < len(SAMPLE_YEARLY_GOALS) else 27)
        rbg = a.paper if i % 2 == 0 else a.tint_soft
        if i < len(SAMPLE_YEARLY_GOALS):
            chk, g, m, w, d = SAMPLE_YEARLY_GOALS[i]
        else:
            chk, g, m, w, d = False, "", "", "", ""
        f_cb = F(font_size=11, align="center", bg_color=rbg, font_color=a.primary_dark, border=1, border_color=a.border)
        if is_gs:
            ws_goals.write_boolean(rr, 1, chk, f_cb)
        else:
            ws_goals.insert_checkbox(rr, 1, chk, f_cb)
        ws_goals.write(rr, 2, g, F(font_name=serif, font_size=9.6, align="left", indent=1, text_wrap=True, bg_color=rbg, font_color=a.soft_ink, border=1, border_color=a.border))
        ws_goals.write(rr, 3, m, F(font_size=9.0, align="left", indent=1, text_wrap=True, bg_color=rbg, font_color=a.muted, border=1, border_color=a.border))
        ws_goals.write(rr, 4, w, F(font_size=9.0, align="left", indent=1, text_wrap=True, bg_color=rbg, font_color=a.muted, border=1, border_color=a.border))
        ws_goals.write(rr, 5, d, F(font_size=9.0, align="left", indent=1, text_wrap=True, bg_color=rbg, font_color=a.soft_ink, border=1, border_color=a.border))
    ws_goals.conditional_format("B7:B21", {
        "type": "cell", "criteria": "==", "value": True,
        "format": wb.add_format({"bg_color": a.checked_fill, "font_color": a.primary_dark}),
    })

    ws_goals.write(5, 7, "TIẾN ĐỘ MỤC TIÊU", F(font_name=sans, font_size=8.8, align="center", bg_color=a.hdr_band_sec, font_color=a.soft_ink, border=1, border_color=a.secondary_border))
    ws_goals.merge_range(6, 7, 8, 7, f'={q_ca}!$AZ$6&" / "&{q_ca}!$AZ$7', F(font_name=serif, font_size=24, align="center", bg_color=a.paper, font_color=a.soft_ink, border=1, border_color=a.secondary_border))
    ws_goals.write_formula(9, 7, f"={q_ca}!$AZ$8", F(font_name=serif, font_size=12, align="center", num_format="0%", bg_color=a.secondary_tint, font_color=a.secondary_dark, border=1, border_color=a.secondary_border))
    ws_goals.merge_range(11, 7, 16, 7, "", F(bg_color=a.secondary_tint, border=1, border_color=a.secondary_border))  # mood_card_1

    # ==================================================================
    #  VISIBLE TAB 5: `Yearly Heatmap` (365-Day 4-Layer Pastel Heatmap!)
    # ==================================================================
    ws_hm.hide_gridlines(2)
    ws_hm.set_tab_color(a.grad_end)
    ws_hm.set_zoom(82)
    ws_hm.set_column(0, 0, 2.8, f_canvas)
    ws_hm.set_column(1, 1, 10.5, f_canvas)      # B: Month label / Year picker
    ws_hm.set_column(2, 32, 3.55, f_canvas)     # C..AG: 31 crisp squares
    ws_hm.set_column(33, 65, 2.8, f_canvas)

    ws_hm.set_row(0, 28 if is_pro else 14)
    ws_hm.set_row(1, 10)
    ws_hm.set_row(2, 22)
    ws_hm.set_row(3, 30)  # B4 = Year Selector
    ws_hm.set_row(4, 18)
    ws_hm.set_row(5, 10)
    ws_hm.set_row(6, 20)
    ws_hm.set_row(7, 30)
    ws_hm.set_row(8, 18)
    ws_hm.set_row(9, 12)
    ws_hm.set_row(10, 26)
    ws_hm.set_row(11, 19)

    # Header & Year Selector
    ws_hm.write(2, 1, "CHỌN NĂM", F(font_size=8.0, align="center", bg_color=a.hdr_band_pri, font_color=a.soft_ink, border=1, border_color=a.border))
    ws_hm.write_number(3, 1, 2026, F(font_name=serif, font_size=15, align="center", bg_color=a.paper, font_color=a.soft_ink, border=1, border_color=a.border))
    ws_hm.write(4, 1, "2024–2040", F(font_name=serif, font_size=7.8, italic=True, align="center", bg_color=a.tint, font_color=a.muted, border=1, border_color=a.border))
    ws_hm.data_validation("B4", {"validate": "list", "source": f"={q_ca}!$AK$1:$AK$17"})

    ws_hm.merge_range(2, 2, 3, 32, f"Yearly Discipline Heatmap  —  {a.en_title} · {a.en_sub}",
                      F(font_name=serif, font_size=16, align="left", indent=2, bg_color=a.hdr_band_pri, font_color=a.soft_ink,
                        top=1, top_color=a.border, bottom=1, bottom_color=a.border, right=1, right_color=a.border))
    ws_hm.merge_range(4, 2, 4, 32, '="Bản đồ nhiệt kỷ luật 365 ngày năm "&$B$4&"  ·  5 sắc độ pastel hài hòa tự động cập nhật"',
                      F(font_name=serif, font_size=9.2, italic=True, align="left", indent=2, bg_color=a.warm_fill, font_color=a.warm_ink, bottom=1, bottom_color=a.warm_border))

    # 4 Executive KPI Cards alternating Primary & Secondary Soft Pastel
    kpis = [
        (1, 8,  "TỔNG LƯỢT HOÀN THÀNH",  f"=SUM({q_ca}!$AQ$2:$AQ$13)", "#,##0",  f'="Tích lũy trong năm "&$B$4', a.tint, a.border, a.primary),
        (10, 16, "TRUNG BÌNH CẢ NĂM",     f'=IFERROR(MIN(1,SUM({q_ca}!$AQ$2:$AQ$13)/SUMIF({q_ca}!$AQ$2:$AQ$13,">0",{q_ca}!$AR$2:$AR$13)),0)', "0%", "Tính trên các tháng có dữ liệu", a.secondary_tint, a.secondary_border, a.secondary),
        (18, 24, "NGÀY HOÀN HẢO 100%",    f'=COUNTIF($C$13:$AG$24,">=0.999")', '0" ngày"', f'="Hoạt động: "&COUNTIF($C$13:$AG$24,">0")&" / 365 ngày"', a.tint, a.border, a.primary),
        (26, 32, "CHUỖI DÀI NHẤT NĂM",    f"=MAX(0,{q_ca}!$AV$2:$AV$13)", '0" ngày"', f'="Tháng cao nhất: "&TEXT(MAX(0,{q_ca}!$AS$2:$AS$13),"0%")', a.secondary_tint, a.secondary_border, a.secondary),
    ]
    for c1, c2, lbl, val_f, nfmt, sub_f, kbg, kbd, ktop in kpis:
        ws_hm.merge_range(6, c1, 6, c2, lbl, F(font_size=8.0, align="center", bg_color=kbg, font_color=a.muted, top=1, top_color=ktop, left=1, left_color=kbd, right=1, right_color=kbd))
        ws_hm.merge_range(7, c1, 7, c2, val_f, F(font_name=serif, font_size=19, align="center", num_format=nfmt, bg_color=a.paper, font_color=a.soft_ink, left=1, left_color=kbd, right=1, right_color=kbd))
        ws_hm.merge_range(8, c1, 8, c2, sub_f, F(font_name=serif, font_size=8.2, italic=True, align="center", bg_color=kbg, font_color=a.soft_ink, bottom=1, bottom_color=kbd, left=1, left_color=kbd, right=1, right_color=kbd))

    # 365-Day Pastel Heatmap Grid (`B11:AG25` -> 0-based rows 10..24)
    ws_hm.merge_range(10, 1, 10, 32, "     BẢN ĐỒ NHIỆT KỶ LUẬT 365 NGÀY (12 THÁNG × 31 NGÀY)",
                      F(font_name=sans, font_size=8.8, align="left", indent=1, bg_color=a.hdr_band_pri, font_color=a.soft_ink, border=1, border_color=a.border))
    ws_hm.write(11, 1, "Tháng", F(font_size=8.2, align="center", bg_color=a.tint, font_color=a.soft_ink, border=1, border_color=a.border))
    for d in range(1, 32):
        ws_hm.write_number(11, 1 + d, d, F(font_size=7.6, align="center", bg_color=a.tint, font_color=a.muted, bottom=1, bottom_color=a.border))

    ramp = a.heatmap_5
    f_sq = F(font_size=7, align="center", num_format=";;;", bg_color=ramp[0], font_color=ramp[0],
             top=2, top_color=a.paper, bottom=2, bottom_color=a.paper, left=2, left_color=a.paper, right=2, right_color=a.paper)
    for m in range(1, 13):
        rr = 11 + m  # 0-based 12..23 -> Excel rows 13..24
        ws_hm.set_row(rr, 22)
        ws_hm.write(rr, 1, f"Tháng {m:02d}", F(font_size=8.4, align="center", bg_color=a.paper, font_color=a.soft_ink, left=1, left_color=a.border))
        for d in range(1, 32):
            cc = 1 + d
            st_col = xl_col_to_name(cc)       # C..AG on Monthly Studio
            db_col = xl_col_to_name(4 + d - 1)  # E..AI on _Database
            hm_f = (
                f'=IF({d}>DAY(DATE($B$4,{m + 1},0)),"",'
                f'IF(AND($B$4={q_ca}!$C$2,{m}={q_ca}!$C$1),{q_st}!{st_col}$34,'
                f'IFERROR(COUNTIFS({q_db}!$A$2:$A$601,TEXT($B$4,"0000")&"-"&TEXT({m},"00"),'
                f'{q_db}!$C$2:$C$601,"?*",{q_db}!${db_col}$2:${db_col}$601,TRUE)/'
                f'COUNTIFS({q_db}!$A$2:$A$601,TEXT($B$4,"0000")&"-"&TEXT({m},"00"),'
                f'{q_db}!$C$2:$C$601,"?*"),0)))'
            )
            ws_hm.write_formula(rr, cc, hm_f, f_sq)

    ws_hm.conditional_format("C13:AG24", {
        "type": "formula", "criteria": '=C13=""',
        "format": wb.add_format({"bg_color": a.paper, "font_color": a.paper}), "stop_if_true": True,
    })
    for thr, hex_c in ((0.90, ramp[4]), (0.65, ramp[3]), (0.35, ramp[2]), (0.0001, ramp[1])):
        ws_hm.conditional_format("C13:AG24", {
            "type": "formula", "criteria": f"=AND(ISNUMBER(C13),C13>={thr})",
            "format": wb.add_format({"bg_color": hex_c, "font_color": hex_c}), "stop_if_true": True,
        })

    # Row 25 (0-based 24): 5-Swatch Monochrome Legend
    ws_hm.set_row(24, 23)
    ws_hm.merge_range(24, 1, 24, 4, "Cấp độ đơn sắc:", F(font_size=8.4, align="left", indent=1, bg_color=a.tint, font_color=a.soft_ink, top=1, top_color=a.border, bottom=1, bottom_color=a.border, left=1, left_color=a.border))
    ws_hm.write(24, 5, "Ít", F(font_size=8.0, align="center", bg_color=a.tint, font_color=a.muted, top=1, top_color=a.border, bottom=1, bottom_color=a.border))
    for sw_i, sw_c in enumerate(ramp):
        ws_hm.write_blank(24, 6 + sw_i, None, wb.add_format({"bg_color": sw_c, "top": 2, "top_color": a.tint, "bottom": 2, "bottom_color": a.tint, "left": 2, "left_color": a.tint, "right": 2, "right_color": a.tint}))
    ws_hm.merge_range(24, 11, 24, 12, "Nhiều", F(font_size=8.0, align="center", bg_color=a.tint, font_color=a.muted, top=1, top_color=a.border, bottom=1, bottom_color=a.border))
    ws_hm.merge_range(24, 13, 24, 32,
                      '="Hoạt động: "&COUNTIF($C$13:$AG$24,">0")&" / 365 ngày  ·  Hoàn hảo 100%: "&COUNTIF($C$13:$AG$24,">=0.999")&" ngày"',
                      F(font_size=8.4, align="right", indent=1, bg_color=a.tint, font_color=a.primary_dark, top=1, top_color=a.border, bottom=1, bottom_color=a.border, right=1, right_color=a.border))

    # Lower Row (`Rows 27..35` -> 0-based 26..34): 12-Month Smooth Trend Chart + 5-Tier Breakdown!
    ws_hm.set_row(25, 12)
    for rr in range(26, 35):
        ws_hm.set_row(rr, 22)

    ch_y = wb.add_chart({"type": "area"})
    ch_y.add_series({
        "name": "% Tháng",
        "categories": f"={q_hm}!$B$13:$B$24",
        "values": f"={q_ca}!$AS$2:$AS$13",
        "fill": {"color": a.primary, "transparency": 75},
        "border": {"none": True},
    })
    ln_y = wb.add_chart({"type": "line"})
    ln_y.add_series({
        "name": "Xu hướng",
        "categories": f"={q_hm}!$B$13:$B$24",
        "values": f"={q_ca}!$AS$2:$AS$13",
        "line": {"color": a.primary, "width": 2.1},
        "smooth": True,
        "marker": {"type": "circle", "size": 5, "fill": {"color": a.primary}, "border": {"color": "#FFFFFF", "width": 0.9}},
    })
    ch_y.combine(ln_y)
    ch_y.set_title({"name": f"Xu hướng 12 tháng  ·  {a.en_title}",
                    "name_font": {"name": serif, "size": 10.0, "bold": False, "color": a.soft_ink}})
    ch_y.set_y_axis({"min": 0, "max": 1, "major_unit": 0.25, "num_format": "0%",
                     "num_font": {"name": sans, "size": 8, "color": a.muted}, "line": {"none": True},
                     "major_gridlines": {"visible": True, "line": {"color": a.border, "width": 0.5, "dash_type": "dash"}}})
    ch_y.set_x_axis({"num_font": {"name": sans, "size": 8, "color": a.muted}, "line": {"color": a.border}})
    ch_y.set_legend({"none": True})
    ch_y.set_chartarea({"border": {"color": a.border, "width": 0.75}, "fill": {"color": a.paper}})
    ch_y.set_plotarea({"layout": {"x": 0.07, "y": 0.18, "width": 0.89, "height": 0.68}, "fill": {"color": a.paper}})
    ws_hm.insert_chart(26, 1, ch_y, {"x_offset": 2, "y_offset": 2, "width": 650, "height": 255})

    # 5-Tier Breakdown Table (`W27:AG35` -> cols 22..32)
    ws_hm.merge_range(26, 22, 26, 32, "PHÂN BỔ 5 CẤP ĐỘ KỶ LUẬT",
                      F(font_name=sans, font_size=8.8, align="left", indent=1, bg_color=a.hdr_band_sec, font_color=a.soft_ink, border=1, border_color=a.secondary_border))
    ws_hm.merge_range(27, 22, 27, 28, "Mức độ hoàn thành", F(font_size=8.2, align="left", indent=1, bg_color=a.tint, font_color=a.muted, border=1, border_color=a.border))
    ws_hm.merge_range(27, 29, 27, 30, "Số ngày", F(font_size=8.2, align="center", bg_color=a.tint, font_color=a.muted, border=1, border_color=a.border))
    ws_hm.merge_range(27, 31, 27, 32, "Tỉ trọng", F(font_size=8.2, align="center", bg_color=a.tint, font_color=a.muted, border=1, border_color=a.border))

    tiers = [
        (ramp[4], "Hoàn hảo (90–100%)", '=COUNTIF($C$13:$AG$24,">=0.9")'),
        (ramp[3], "Vững vàng (65–89%)", '=COUNTIFS($C$13:$AG$24,">=0.65",$C$13:$AG$24,"<0.9")'),
        (ramp[2], "Ổn định (35–64%)",   '=COUNTIFS($C$13:$AG$24,">=0.35",$C$13:$AG$24,"<0.65")'),
        (ramp[1], "Khởi động (1–34%)",  '=COUNTIFS($C$13:$AG$24,">0",$C$13:$AG$24,"<0.35")'),
        (ramp[0], "Chưa ghi nhận (0%)", '=COUNTIF($C$13:$AG$24,0)'),
    ]
    for ti, (sw_c, tlbl, tf) in enumerate(tiers):
        rr = 28 + ti
        bg = a.paper if ti % 2 == 0 else a.tint_soft
        ws_hm.write_blank(rr, 22, None, wb.add_format({"bg_color": sw_c, "top": 2, "top_color": bg, "bottom": 2, "bottom_color": bg, "left": 1, "left_color": a.border, "right": 2, "right_color": bg}))
        ws_hm.merge_range(rr, 23, rr, 28, tlbl, F(font_size=8.8, align="left", indent=1, bg_color=bg, font_color=a.soft_ink, bottom=1, bottom_color=a.border))
        ws_hm.merge_range(rr, 29, rr, 30, tf, F(font_name=serif, font_size=9.4, align="center", num_format="0", bg_color=bg, font_color=a.primary_dark, bottom=1, bottom_color=a.border))
        ws_hm.merge_range(rr, 31, rr, 32, f"=IFERROR($AD${rr + 1}/COUNT($C$13:$AG$24),0)",
                          F(font_size=8.6, align="center", num_format="0%", bg_color=bg, font_color=a.soft_ink, bottom=1, bottom_color=a.border, right=1, right_color=a.border))
    ws_hm.merge_range(33, 22, 34, 32,
                      f'="Năm "&$B$4&": "&COUNTIF($C$13:$AG$24,">0")&" ngày hành động  ·  "&COUNTIF($C$13:$AG$24,">=0.9")&" ngày đạt ≥ 90%"',
                      F(font_name=serif, font_size=8.8, italic=True, align="center", text_wrap=True, bg_color=a.warm_fill, font_color=a.warm_ink, border=1, border_color=a.warm_border))

    # ==================================================================
    #  HIDDEN SHEET 2: `_Database` (Multi-month persistence)
    # ==================================================================
    ws_db.hide_gridlines(2)
    f_dh = F(font_size=8.5, align="center", bg_color=a.primary, font_color="#FFFFFF")
    for c, h in enumerate(["Key", "RowIdx", "HabitName", "Goal"] + [f"D{d:02d}" for d in range(1, 32)]):
        ws_db.write(0, c, h, f_dh)
    for off, h in enumerate(["Key", "Year", "Month", "Done", "Goal", "Pct", "Grown", "Perfect", "BestStreak"]):
        ws_db.write(0, 36 + off, h, f_dh)

    raw_r, sum_r = 1, 1
    for yr, mo, grid in seed_months:
        key = f"{yr:04d}-{mo:02d}"
        for i in range(N_HABITS):
            has_h = (i < len(a.habits))
            ws_db.write(raw_r, 0, key)
            ws_db.write_number(raw_r, 1, i + 1)
            ws_db.write(raw_r, 2, a.habits[i][0] if has_h else "")
            if has_h:
                ws_db.write_number(raw_r, 3, a.habits[i][1])
            else:
                ws_db.write(raw_r, 3, "")
            for d in range(31):
                ws_db.write_boolean(raw_r, 4 + d, bool(grid[i][d]))
            raw_r += 1
        s = _month_summary(a.habits, grid, yr, mo)
        ws_db.write(sum_r, 36, s["key"])
        ws_db.write_number(sum_r, 37, s["yr"])
        ws_db.write_number(sum_r, 38, s["mo"])
        ws_db.write_number(sum_r, 39, s["done"])
        ws_db.write_number(sum_r, 40, s["goal"])
        ws_db.write_number(sum_r, 41, s["pct"])
        ws_db.write_number(sum_r, 42, s["grown"])
        ws_db.write_number(sum_r, 43, s["perf"])
        ws_db.write_number(sum_r, 44, s["best"])
        sum_r += 1

    # ==================================================================
    #  HIDDEN SHEET 3: `_Assets` (6 Sprites + Banner URL on GSheets)
    # ==================================================================
    ws_assets.hide_gridlines(2)
    ws_assets.set_column(0, 0, 22)
    ws_assets.set_column(1, 1, 14)
    ws_assets.set_column(2, 2, 62)
    ws_assets.set_row(0, 24)
    ws_assets.write(0, 0, "STAGE", f_dh)
    ws_assets.write(0, 1, "SPRITE (B2:B7)", f_dh)
    ws_assets.write(0, 2, "EDITORIAL ANIMALS VERSION 2 ASSETS", f_dh)
    for k in range(6):
        ws_assets.set_row(1 + k, 68)
        ws_assets.write(1 + k, 0, f"Stage {k}", F(align="center", bg_color=a.tint))
        if is_gs:
            url = f"{RAW_V2_ASSETS}{a.folder}/sprites/stage_{k}.png"
            ws_assets.write_formula(1 + k, 1, f'=IMAGE("{url}",1)', F(align="center"))
            ws_assets.write(1 + k, 2, url, F(font_size=8.5, font_color=a.muted))
        else:
            ws_assets.write_blank(1 + k, 1, None, F(bg_color=a.paper))
            ws_assets.write(1 + k, 2, f"800x800 RGBA Stage {k}", F(font_size=8.5, font_color=a.muted))
    ws_assets.set_row(7, 24)
    ws_assets.write(7, 0, "(Blank)", F(align="center", bg_color=a.tint))
    ws_assets.write_blank(7, 1, None, F(bg_color=a.paper))
    ws_assets.write(7, 2, "Giữ ô B8 trống để ẩn ngày ngoài tháng", F(font_size=8.5, font_color=a.muted))
    if is_gs:
        burl = f"{RAW_V2_ASSETS}{a.folder}/hero_card_banner.png"
        ws_assets.set_row(8, 56)
        ws_assets.write(8, 0, "Banner", F(align="center", bg_color=a.tint))
        ws_assets.write_formula(8, 1, f'=IMAGE("{burl}",1)', F(align="center"))
        ws_assets.write(8, 2, burl, F(font_size=8.5, font_color=a.muted))

    for ws_ign in (ws_guide, ws_studio, ws_tasks, ws_goals, ws_hm):
        ws_ign.ignore_errors({"number_stored_as_text": "A1:AZ55", "formula_differs": "A1:AZ55"})

    ws_calc.hide()
    ws_db.hide()
    ws_assets.hide()
    ws_studio.activate()
    wb.close()

    return {
        "edition": edition, "animal": a, "base_path": str(out_path),
        "dyn_anims": dyn_anims, "static_pics": static_pics,
    }


# =========================================================================== #
#  2. EXCEL COM EDITORIAL UI COMPILER (Pro `.xlsm` & Offline `.xlsx`)
# =========================================================================== #
def _place_pic_fit(ws, img_p: Path, name: str, rng_obj, ratio: float, pad: float = 2.0):
    max_w = max(16.0, float(rng_obj.Width) - 2.0 * pad)
    max_h = max(12.0, float(rng_obj.Height) - 2.0 * pad)
    if max_w / max_h >= ratio:
        ph = max_h; pw = ph * ratio
    else:
        pw = max_w; ph = pw / ratio
    pl = float(rng_obj.Left) + (float(rng_obj.Width) - pw) / 2.0
    pt = float(rng_obj.Top) + (float(rng_obj.Height) - ph) / 2.0
    sh = ws.Shapes.AddPicture(str(img_p.resolve()), False, True, pl, pt, pw, ph)
    sh.Name = name
    sh.LockAspectRatio = -1
    sh.Line.Visible = 0
    sh.Placement = 1
    return sh


def _place_lucide(ws, a: EditorialAnimal, ic: str, variant: str, name: str,
                  left: float, top: float, size: float = 11.5, on_action: str | None = None):
    p = (ICONS_DIR / a.folder / f"{ic}_{variant}.png").resolve()
    if not p.exists():
        return None
    sh = ws.Shapes.AddPicture(str(p), False, True, left, top, size, size)
    sh.Name = name
    sh.LockAspectRatio = -1
    sh.Line.Visible = 0
    sh.Placement = 1
    if on_action:
        sh.OnAction = on_action
    return sh


def _add_editorial_pill(ws, name: str, text: str, left: float, top: float, width: float, height: float,
                        fill_bgr: int, border_bgr: int, font_bgr: int, on_action: str,
                        font_size: float = 8.4, bold: bool = True, align: int = 2, margin_l: float = 4.0):
    sh = ws.Shapes.AddShape(5, left, top, width, height)  # RoundedRectangle
    sh.Name = name
    try:
        sh.Adjustments[1] = 0.28
    except Exception:
        pass
    sh.Fill.Solid()
    sh.Fill.ForeColor.RGB = fill_bgr
    sh.Line.Visible = -1
    sh.Line.ForeColor.RGB = border_bgr
    sh.Line.Weight = 0.85
    tf = sh.TextFrame2
    tf.WordWrap = 0
    tf.VerticalAnchor = 3
    tf.MarginLeft = margin_l
    tf.MarginRight = 4
    tf.MarginTop = 1
    tf.MarginBottom = 1
    tr = tf.TextRange
    tr.Text = text
    tr.ParagraphFormat.Alignment = align
    tr.Font.Name = "Segoe UI"
    tr.Font.Size = font_size
    tr.Font.Bold = -1 if bold else 0
    tr.Font.Fill.ForeColor.RGB = font_bgr
    sh.OnAction = on_action
    sh.Placement = 1
    return sh


def mount_v2_top_nav_and_clock_controls(wb, a: EditorialAnimal):
    """Mount airy 26pt Editorial Pastel Top Navigation Bar across all 5 tabs,
    plus airy spaced Music Mini-Card controls & Slim Horizontal Focus Timer Bar on Monthly Studio."""
    bgr_pri = _hex_bgr(a.btn_accent)
    bgr_sec = _hex_bgr(a.grad_end)
    bgr_brd = _hex_bgr(a.border)
    bgr_sbd = _hex_bgr(a.secondary_border)
    bgr_ink = _hex_bgr(a.soft_ink)
    bgr_mut = _hex_bgr(a.muted)
    bgr_wht = _hex_bgr("#FFFFFF")
    bgr_pap = _hex_bgr(a.paper)
    bgr_nav = _hex_bgr(a.nav_soft_start)

    cdir = CARDS_DIR / a.folder
    nav_grad_p = (cdir / "top_nav_grad.png").resolve()

    nav_defs = [
        (SH_GUIDE,   "HƯỚNG DẪN",      "modFocusClock.NavGuide",   "B1:G1",  92.0),
        (SH_STUDIO,  "MONTHLY STUDIO", "modFocusClock.NavStudio",  "B1:AJ1", 124.0),
        (SH_TASKS,   "FOCUS & TASKS",  "modFocusClock.NavTasks",   "B1:H1",  112.0),
        (SH_GOALS,   "YEARLY GOALS",   "modFocusClock.NavGoals",   "B1:H1",  108.0),
        (SH_HEATMAP, "HEATMAP 365",    "modFocusClock.NavHeatmap", "B1:AG1", 104.0),
    ]
    for act_i, (sname, _, _, bar_span, _) in enumerate(nav_defs):
        ws = wb.Worksheets(sname)
        ws.Rows(1).RowHeight = 28.0
        span_rng = ws.Range(bar_span)
        bar_l = float(span_rng.Left)
        bar_w = max(690.0, float(span_rng.Width))
        bar_t = 1.5
        bar_h = 25.0

        # Airy soft pastel navigation backdrop
        if nav_grad_p.exists():
            bg_sh = ws.Shapes.AddPicture(str(nav_grad_p), False, True, bar_l, bar_t, bar_w, bar_h)
            bg_sh.Name = "NAV_GRAD_BG"
            bg_sh.LockAspectRatio = 0
            bg_sh.Line.Visible = 0
            bg_sh.Placement = 1
        else:
            bg_sh = ws.Shapes.AddShape(5, bar_l, bar_t, bar_w, bar_h)
            bg_sh.Name = "NAV_GRAD_BG"
            bg_sh.Fill.Solid()
            bg_sh.Fill.ForeColor.RGB = bgr_nav
            bg_sh.Line.Visible = 0

        # Light Regular tabs cleanly spaced along the soft pastel bar
        x = bar_l + 14.0
        bh = 19.0
        by = bar_t + (bar_h - bh) / 2.0
        for idx, (_, lbl, mac, _, bw) in enumerate(nav_defs):
            is_act = (idx == act_i)
            sh = ws.Shapes.AddShape(5, x, by, bw, bh)
            sh.Name = f"NAV_V2_{idx}"
            try:
                sh.Adjustments[1] = 0.45
            except Exception:
                pass
            if is_act:
                sh.Fill.Solid()
                sh.Fill.ForeColor.RGB = bgr_pap
                sh.Line.Visible = -1
                sh.Line.ForeColor.RGB = bgr_brd
                sh.Line.Weight = 0.75
            else:
                sh.Fill.Visible = 0
                sh.Line.Visible = 0
            tf = sh.TextFrame2
            tf.WordWrap = 0
            tf.VerticalAnchor = 3
            tf.MarginLeft = 4; tf.MarginRight = 4; tf.MarginTop = 0; tf.MarginBottom = 0
            tr = tf.TextRange
            tr.Text = lbl
            tr.ParagraphFormat.Alignment = 2
            tr.Font.Name = "Segoe UI"
            tr.Font.Size = 8.2
            tr.Font.Bold = 0
            tr.Font.Fill.ForeColor.RGB = bgr_ink
            sh.OnAction = mac
            sh.Placement = 1
            x += bw

            # Delicate editorial dot separator between nav items
            if idx < len(nav_defs) - 1:
                sep = ws.Shapes.AddTextbox(1, x + 2.0, by, 14.0, bh)
                sep.Name = f"NAV_SEP_{idx}"
                sep.Fill.Visible = 0
                sep.Line.Visible = 0
                sep.TextFrame2.VerticalAnchor = 3
                sep.TextFrame2.MarginLeft = 0; sep.TextFrame2.MarginRight = 0
                sep.TextFrame2.TextRange.Text = "·"
                sep.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
                sep.TextFrame2.TextRange.Font.Name = "Segoe UI"
                sep.TextFrame2.TextRange.Font.Size = 9.0
                sep.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = bgr_mut
                sep.Placement = 1
                x += 18.0

        # Right-aligned minimal Zen Mode toggle inside the soft pastel bar
        zen_w = 88.0
        zen_x = bar_l + bar_w - zen_w - 12.0
        sh_z = _add_editorial_pill(
            ws, "BTN_ZEN_V2", "   ZEN MODE", zen_x, by, zen_w, bh,
            bgr_pap, bgr_brd, bgr_ink, "modFocusClock.ToggleZenMode",
            font_size=7.8, bold=False, align=1, margin_l=10.0,
        )
        sh_z.Line.Weight = 0.75
        try:
            sh_z.Adjustments[1] = 0.45
        except Exception:
            pass
        _place_lucide(ws, a, "maximize-2", "ink", "NAV_IC_ZEN", zen_x + 7.5, by + 4.3, 10.2, "modFocusClock.ToggleZenMode")

    # =========================================================================
    #  MOUNT AIRY MUSIC MINI-CARD & SLIM TIMER BAR CONTROLS ON `Monthly Studio`
    # =========================================================================
    ws_s = wb.Worksheets(SH_STUDIO)

    # 1) Minimalist Music Controls (`C6:L7`) — GENEROUS 14-22pt spacing between EVERY button!
    r_mus = ws_s.Range("C6:L7")
    mh = 25.0
    mt = float(r_mus.Top) + (float(r_mus.Height) - mh) / 2.0
    mx = float(r_mus.Left) + 8.0

    # [ ⏮ ] (34pt)
    sh_prev = _add_editorial_pill(ws_s, "BTN_MUSIC_PREV", "", mx, mt, 34.0, mh,
                                  bgr_pap, bgr_sbd, bgr_ink, "modFocusClock.PrevFocusTrack", font_size=8.0, bold=False)
    try:
        sh_prev.Adjustments[1] = 0.45
    except Exception:
        pass
    _place_lucide(ws_s, a, "skip-back", "secondary", "IC_MUS_PREV", mx + 11.2, mt + 6.5, 11.5, "modFocusClock.PrevFocusTrack")
    mx += 34.0 + 16.0  # 16pt breathing gap!

    # [ ▶ Phát / ⏸ Tạm dừng ] (104pt spacious pill, MarginLeft=29 clears icon cleanly with ZERO overlap!)
    sh_play = _add_editorial_pill(ws_s, "BTN_MUSIC_PLAY", "Phát", mx, mt, 104.0, mh,
                                  bgr_sec, bgr_sec, bgr_wht, "modFocusClock.ToggleFocusMusic",
                                  font_size=8.6, bold=False, align=1, margin_l=29.0)
    try:
        sh_play.Adjustments[1] = 0.45
    except Exception:
        pass
    ic_p = _place_lucide(ws_s, a, "play", "white", "icoMusicPlay", mx + 12.0, mt + 6.5, 11.5, "modFocusClock.ToggleFocusMusic")
    if ic_p is not None:
        ic_p.Visible = -1  # msoTrue initially
    ic_s = _place_lucide(ws_s, a, "pause", "white", "icoMusicPause", mx + 12.0, mt + 6.5, 11.5, "modFocusClock.ToggleFocusMusic")
    if ic_s is not None:
        ic_s.Visible = 0   # msoFalse initially (strictly zero overlap!)
    mx += 104.0 + 16.0  # 16pt breathing gap!

    # [ ⏭ ] (34pt)
    sh_next = _add_editorial_pill(ws_s, "BTN_MUSIC_NEXT", "", mx, mt, 34.0, mh,
                                  bgr_pap, bgr_sbd, bgr_ink, "modFocusClock.NextFocusTrack", font_size=8.0, bold=False)
    try:
        sh_next.Adjustments[1] = 0.45
    except Exception:
        pass
    _place_lucide(ws_s, a, "skip-forward", "secondary", "IC_MUS_NEXT", mx + 11.2, mt + 6.5, 11.5, "modFocusClock.NextFocusTrack")
    mx += 34.0 + 22.0  # 22pt editorial breathing gap!

    # [ Chọn MP3 ] (118pt sleek hairline pill)
    sh_pick = _add_editorial_pill(ws_s, "BTN_MUSIC_PICK", "     Chọn MP3", mx, mt, 118.0, mh,
                                  bgr_pap, bgr_sbd, bgr_ink, "modFocusClock.PickAndPlayMusic",
                                  font_size=8.4, bold=False, align=1, margin_l=11.0)
    try:
        sh_pick.Adjustments[1] = 0.45
    except Exception:
        pass
    _place_lucide(ws_s, a, "folder-open", "secondary", "IC_MUS_PICK", mx + 10.5, mt + 6.5, 11.5, "modFocusClock.PickAndPlayMusic")

    # 2) Slim Horizontal Focus Timer Bar (`C9:L10`, height 50pt) — 12pt-20pt spacing between EVERY button!
    r_tmr = ws_s.Range("C9:L10")
    th = 25.0
    tt = float(r_tmr.Top) + (float(r_tmr.Height) - th) / 2.0
    tx = float(r_tmr.Left) + 8.0

    # Small Lucide clock icon softly anchored inside left edge of clock box B9:B10
    r_clk = ws_s.Range("B9:B10")
    _place_lucide(ws_s, a, "clock", "primary", "IC_CLOCK_BADGE",
                  float(r_clk.Left) + 16.0, float(r_clk.Top) + (float(r_clk.Height) - 15.0) / 2.0, 15.0)

    # Presets: 15p | 25p | 50p (42pt each, 12pt gap!) — sleek Regular text
    for pi, (plbl, pmac) in enumerate((("15p", "modFocusClock.SetTimer15"),
                                       ("25p", "modFocusClock.SetTimer25"),
                                       ("50p", "modFocusClock.SetTimer50"))):
        is_def = (pi == 1)
        sh_p = _add_editorial_pill(
            ws_s, f"BTN_PRESET_{pi}", plbl, tx, tt, 42.0, th,
            bgr_pri if is_def else bgr_pap, bgr_pri if is_def else bgr_brd,
            bgr_wht if is_def else bgr_ink, pmac, font_size=8.4, bold=False,
        )
        try:
            sh_p.Adjustments[1] = 0.42
        except Exception:
            pass
        tx += 42.0 + 12.0  # 12pt breathing gap!

    tx += 8.0  # Total 20pt visual separator before Start / Pause / Reset!

    # Transport: Bắt đầu (82pt) + 12pt + Tạm dừng (84pt) + 12pt + Đặt lại (64pt)
    for ci, (clbl, cic, cmac, bw, is_p) in enumerate((
        ("    Bắt đầu",  "play",       "modFocusClock.StartTimer", 82.0, True),
        ("    Tạm dừng", "pause",      "modFocusClock.PauseTimer", 84.0, False),
        ("    Đặt lại",  "rotate-ccw", "modFocusClock.ResetTimer", 64.0, False),
    )):
        sh_c = _add_editorial_pill(
            ws_s, f"BTN_CTL_{ci}", clbl, tx, tt, bw, th,
            bgr_pri if is_p else bgr_pap, bgr_pri if is_p else bgr_brd,
            bgr_wht if is_p else bgr_ink, cmac, font_size=8.2, bold=False, align=1, margin_l=10.0,
        )
        try:
            sh_c.Adjustments[1] = 0.42
        except Exception:
            pass
        _place_lucide(ws_s, a, cic, "white" if is_p else "primary", f"IC_CTL_{ci}", tx + 8.5, tt + 7.0, 10.5, cmac)
        tx += bw + 12.0  # 12pt breathing gap!

    # 3) Mini `<` / `>` Month switch + Motion Toggle cleanly spaced in `X4:Z4`
    r_mnav = ws_s.Range("X4:Z4")
    mn_t = float(r_mnav.Top) + (float(r_mnav.Height) - 18.0) / 2.0
    mx0 = float(r_mnav.Left) + 2.0
    _add_editorial_pill(ws_s, "BTN_PREV_M", "<", mx0, mn_t, 20.0, 18.0,
                        bgr_pap, bgr_brd, bgr_ink, "modEditorialState.BtnPrevMonthV2", font_size=8.5, bold=False)
    _add_editorial_pill(ws_s, "BTN_NEXT_M", ">", mx0 + 25.0, mn_t, 20.0, 18.0,
                        bgr_pap, bgr_brd, bgr_ink, "modEditorialState.BtnNextMonthV2", font_size=8.5, bold=False)
    _add_editorial_pill(ws_s, "BTN_MOTION_TOGGLE", "Hiệu ứng: Bật", mx0 + 52.0, mn_t, 76.0, 18.0,
                        bgr_pap, bgr_brd, bgr_ink, "modFocusClock.ToggleSubtleMotion", font_size=7.6, bold=False)


def mount_v2_editorial_illustrations_and_icons(wb, a: EditorialAnimal):
    """Mount rounded-corner Astra illustrations, subtle Mascot pastel aura, gradient card header,
    and crisp 72x72 Lucide icons across sheets."""
    adir = ASSETS_ED_DIR / a.folder
    cdir = CARDS_DIR / a.folder
    ban_p = BANNERS_DIR / f"{a.folder}_banner.png"
    card1 = cdir / "mood_card_1.png" if (cdir / "mood_card_1.png").exists() else (adir / "mood_vignette_1.png")
    card2 = cdir / "mood_card_2.png" if (cdir / "mood_card_2.png").exists() else (adir / "mood_vignette_2.png")
    aura_p = cdir / "mascot_aura.png"

    # Guide Banner (1400x360 = 3.889 ratio) — auto-match Row 6 height so banner fills B6:G6 100% edge-to-edge!
    ws_g = wb.Worksheets(SH_GUIDE)
    try:
        bw_g = float(ws_g.Range("B6:G6").Width)
        ws_g.Rows(6).RowHeight = round(bw_g / (1400.0 / 360.0), 1) + 2.0
    except Exception:
        pass
    _place_pic_fit(ws_g, ban_p, "ED_BANNER_GUIDE", ws_g.Range("B6:G6"), ratio=1400.0 / 360.0, pad=1.0)

    # Monthly Studio: Rounded Music Cover (`B3:B7`) + Right Mood Gallery (`AB4:AJ10`) + Bottom Reflection Vignette (`AB37:AJ40`)
    ws_s = wb.Worksheets(SH_STUDIO)
    _place_pic_fit(ws_s, card1, "ED_MUSIC_COVER", ws_s.Range("B3:B7"), ratio=1.5, pad=5.0)
    _place_pic_fit(ws_s, card2, "ED_MOOD_GALLERY", ws_s.Range("AB4:AJ10"), ratio=1.5, pad=4.0)
    _place_pic_fit(ws_s, card1, "ED_VIG_STUDIO", ws_s.Range("AB37:AJ40"), ratio=1.5, pad=3.0)

    # Lock Monthly Studio Smooth Chart flush to `B36:Z44` exact pixel geometry!
    try:
        r_ch = ws_s.Range("B36:Z44")
        if ws_s.ChartObjects().Count >= 1:
            co0 = ws_s.ChartObjects(1)
            co0.Left = float(r_ch.Left)
            co0.Top = float(r_ch.Top)
            co0.Width = float(r_ch.Width)
            co0.Height = float(r_ch.Height)
    except Exception:
        pass

    # Soft circular pastel aura behind the Hero Mascot (`N4:R12`) -> send behind sprites!
    if aura_p.exists():
        au = _place_pic_fit(ws_s, aura_p, "ED_MASCOT_AURA", ws_s.Range("N4:R12"), ratio=1.0, pad=8.0)
        try:
            au.ZOrder(1)  # msoSendToBack (strictly behind SPR_MHERO_S0..5!)
        except Exception:
            pass

    n3 = ws_s.Range("N3")
    _place_lucide(ws_s, a, "sparkles", "primary", "IC_HDR_MASCOT", float(n3.Left) + 8.0, float(n3.Top) + (float(n3.Height) - 12.0) / 2.0, 12.0)

    # Focus & Tasks Vignette 2 (`H13:H18`)
    ws_t = wb.Worksheets(SH_TASKS)
    _place_pic_fit(ws_t, card2, "ED_VIG_TASKS", ws_t.Range("H13:H18"), ratio=1.5, pad=4.0)

    # Yearly Goals Vignette 1 (`H12:H17`)
    ws_gl = wb.Worksheets(SH_GOALS)
    _place_pic_fit(ws_gl, card1, "ED_VIG_GOALS", ws_gl.Range("H12:H17"), ratio=1.5, pad=4.0)

    # Yearly Heatmap Lucide header icon (`B11`) + lock 12-Month Smooth Chart flush to `B27:U35`!
    ws_hm = wb.Worksheets(SH_HEATMAP)
    b11 = ws_hm.Range("B11")
    _place_lucide(ws_hm, a, "layout-grid", "primary", "IC_HDR_HM", float(b11.Left) + 7.0, float(b11.Top) + (float(b11.Height) - 12.0) / 2.0, 12.0)
    try:
        r_chy = ws_hm.Range("B27:U35")
        if ws_hm.ChartObjects().Count >= 1:
            co_y = ws_hm.ChartObjects(1)
            co_y.Left = float(r_chy.Left)
            co_y.Top = float(r_chy.Top)
            co_y.Width = float(r_chy.Width)
            co_y.Height = float(r_chy.Height)
    except Exception:
        pass

    # Ensure Smooth = True & refined hairline card framing on charts
    for sname in (SH_STUDIO, SH_HEATMAP):
        ws = wb.Worksheets(sname)
        for co in ws.ChartObjects():
            try:
                ch = co.Chart
                ch.ChartArea.Format.Line.ForeColor.RGB = _hex_bgr(a.border)
                ch.ChartArea.Format.Line.Weight = 0.85
                for si in range(1, ch.SeriesCollection().Count + 1):
                    ser = ch.SeriesCollection(si)
                    if int(ser.ChartType) in (4, 65):
                        ser.Smooth = True
            except Exception:
                pass


def _dedup_v2_media(path: Path, a: EditorialAnimal) -> tuple[int, int]:
    """Sprite-aware + SHA-256 OOXML media deduplication for crisp compact .xlsm files."""
    sdir = ASSETS_ED_DIR / a.folder / "sprites"
    stage_bytes = [(sdir / f"stage_{k}.png").read_bytes() for k in range(6)]
    with zipfile.ZipFile(path, "r") as zin:
        infos = zin.infolist()
        blobs = {info.filename: zin.read(info.filename) for info in infos}

    raw_media = [n for n in blobs if n.startswith("xl/media/")]
    rels_rid_to_stage: dict[str, dict[str, int]] = {}
    for fname, data in blobs.items():
        if not (fname.startswith("xl/drawings/drawing") and fname.endswith(".xml")):
            continue
        rels_name = f"xl/drawings/_rels/{os.path.basename(fname)}.rels"
        rmap: dict[str, int] = {}
        try:
            root = ET.fromstring(data)
            for pic in root.iter():
                if not pic.tag.endswith("}pic"):
                    continue
                sn, rid = "", ""
                for el in pic.iter():
                    if el.tag.endswith("}cNvPr") and not sn:
                        sn = el.attrib.get("name", "")
                    elif el.tag.endswith("}blip") and not rid:
                        for ak, av in el.attrib.items():
                            if ak.endswith("}embed"):
                                rid = av; break
                if rid and sn:
                    m = re.search(r"(?:_S|Guide_Stage|ASSET_S)([0-5])$", sn)
                    if m:
                        rmap[rid] = int(m.group(1))
        except Exception:
            pass
        if rmap:
            rels_rid_to_stage[rels_name] = rmap

    rel_pat = re.compile(r'(<Relationship\b[^>]*>)')
    id_pat = re.compile(r'\bId="([^"]+)"')
    tgt_pat = re.compile(r'\bTarget="([^"]+)"')
    dedup_other: dict[str, bytes] = {}
    updated: dict[str, bytes] = {}
    for fname, data in blobs.items():
        if fname.endswith(".rels") and b"media/" in data:
            txt = data.decode("utf-8")
            rmap = rels_rid_to_stage.get(fname, {})
            def _sub(m):
                tag = m.group(1)
                im, tm = id_pat.search(tag), tgt_pat.search(tag)
                if not im or not tm:
                    return tag
                rid, tgt = im.group(1), tm.group(1)
                if rid in rmap:
                    return tgt_pat.sub(f'Target="../media/image{rmap[rid] + 1}.png"', tag, count=1)
                if "media/" in tgt:
                    om = "xl/media/" + os.path.basename(tgt)
                    if om in blobs:
                        ext = Path(om).suffix or ".png"
                        h10 = hashlib.sha256(blobs[om]).hexdigest()[:10]
                        dn = f"xl/media/ed_{h10}{ext}"
                        dedup_other[dn] = blobs[om]
                        return tgt_pat.sub(f'Target="../media/ed_{h10}{ext}"', tag, count=1)
                return tag
            updated[fname] = rel_pat.sub(_sub, txt).encode("utf-8")

    canon = {f"xl/media/image{k + 1}.png": stage_bytes[k] for k in range(6)}
    canon.update(dedup_other)
    tmp_p = path.with_suffix(".dedup.tmp")
    with zipfile.ZipFile(tmp_p, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zout:
        written = set()
        for info in infos:
            fn = info.filename
            if fn.startswith("xl/media/"):
                if fn in canon:
                    zout.writestr(fn, canon[fn]); written.add(fn)
                continue
            zout.writestr(info, updated.get(fn, blobs[fn]))
        for cn, cb in canon.items():
            if cn not in written:
                zout.writestr(cn, cb); written.add(cn)
    tmp_p.replace(path)
    return len(raw_media), len(written)


def _apply_v2_pro_protection(wb):
    """Protect structural cells with UserInterfaceOnly=True while leaving ALL user inputs unlocked."""
    ws_s = wb.Worksheets(SH_STUDIO)
    ws_s.Cells.Locked = True
    for r_str in ("S4:U4", "V4:W4", "B18:B33", "C18:AG33", "AH18:AH33", "AB41:AJ44"):
        ws_s.Range(r_str).Locked = False

    ws_t = wb.Worksheets(SH_TASKS)
    ws_t.Cells.Locked = True
    for r_str in ("D4:F4", "B8:F23", "H21:H23"):
        ws_t.Range(r_str).Locked = False

    ws_gl = wb.Worksheets(SH_GOALS)
    ws_gl.Cells.Locked = True
    for r_str in ("H3", "B7:F21"):
        ws_gl.Range(r_str).Locked = False

    ws_hm = wb.Worksheets(SH_HEATMAP)
    ws_hm.Cells.Locked = True
    ws_hm.Range("B4").Locked = False

    ws_gd = wb.Worksheets(SH_GUIDE)
    ws_gd.Cells.Locked = True
    for c_str in ("C16", "E16", "G16"):
        ws_gd.Range(c_str).Locked = False

    for ws in (ws_gd, ws_s, ws_t, ws_gl, ws_hm):
        ws.Protect(Password="", DrawingObjects=False, Contents=True, Scenarios=False,
                   UserInterfaceOnly=True, AllowFormattingCells=False)


def compile_v2_com_one(xl, meta: dict):
    t0 = time.perf_counter()
    a: EditorialAnimal = meta["animal"]
    is_pro = (meta["edition"] == "pro")
    base_p = Path(meta["base_path"])

    if is_pro:
        PRO_DIR.mkdir(parents=True, exist_ok=True)
        final_p = PRO_DIR / f"{a.stem}_Pro.xlsm"
        fmt = 52
    else:
        OFF_DIR.mkdir(parents=True, exist_ok=True)
        final_p = OFF_DIR / f"{a.stem}.xlsx"
        fmt = 51
    if final_p.exists():
        final_p.unlink()

    sdir = ASSETS_ED_DIR / a.folder / "sprites"
    img_paths = [str((sdir / f"stage_{k}.png").resolve()) for k in range(6)]
    tmp_off: list[Path] = []

    wb = xl.Workbooks.Open(str(base_p.resolve()))
    try:
        xl.ScreenUpdating = False
        xl.EnableEvents = False
        xl.Calculation = -4135  # xlCalculationManual

        ws_a = wb.Worksheets(SH_ASSETS)
        ws_a.Visible = -1

        def _embed_assets():
            ws_a.Activate()
            xl.ActiveWindow.DisplayGridlines = False
            for k in range(6):
                cobj = ws_a.Cells(2 + k, 2)
                side = min(float(cobj.Width), float(cobj.Height)) - 4.0
                use_p = Path(img_paths[k])
                if not is_pro:
                    with Image.open(use_p) as im:
                        im_s = im.convert("RGBA").resize((360, 360), Image.Resampling.LANCZOS)
                        tp = base_p.parent / f"_off360_{a.folder}_s{k}.png"
                        im_s.save(tp, optimize=True)
                        use_p = tp.resolve()
                        tmp_off.append(tp)
                sh = ws_a.Shapes.AddPicture(
                    str(use_p), False, True,
                    float(cobj.Left) + (float(cobj.Width) - side) / 2.0,
                    float(cobj.Top) + (float(cobj.Height) - side) / 2.0, side, side,
                )
                sh.Name = f"ASSET_S{k}"
                sh.Placement = 1
                sh.Line.Visible = 0

        if is_pro:
            _embed_assets()

        for ws in wb.Worksheets:
            if ws.Name not in HIDDEN_SHEETS:
                ws.Activate()
                xl.ActiveWindow.DisplayGridlines = False
                ws.DisplayPageBreaks = False

        # Dynamic Sprites: Pro Native Stacks vs Offline Empty-Assets-First Duplicate Linked Pictures!
        pic_cnt = 0
        if is_pro:
            ws_s = wb.Worksheets(SH_STUDIO)
            ws_s.Activate()
            for it in meta["dyn_anims"]:
                dst = ws_s.Range(ws_s.Cells(it["r1"] + 1, it["c1"] + 1), ws_s.Cells(it["r2"] + 1, it["c2"] + 1))
                ab = it["align_bottom"]
                pad = 2.0 if ab else 8.0
                side = min(max(10.0, float(dst.Width) - 2 * pad), max(10.0, float(dst.Height) - 2 * pad))
                left = float(dst.Left) + (float(dst.Width) - side) / 2.0
                top = (float(dst.Top) + float(dst.Height) - side - 1.5) if ab else (float(dst.Top) + (float(dst.Height) - side) / 2.0)
                pref = "SPR_MHERO_S" if it["name"] == "Anim_V2_Hero" else f"SPR_D{it['name'][-2:]}_S"
                for k in range(6):
                    sh = ws_s.Shapes.AddPicture(img_paths[k], False, True, left, top, side, side)
                    sh.Name = f"{pref}{k}"
                    sh.LockAspectRatio = -1
                    sh.Line.Visible = 0
                    sh.Placement = 1
                    sh.Visible = -1 if k == 0 else 0
                    pic_cnt += 1

            ws_g = wb.Worksheets(SH_GUIDE)
            for sp in meta["static_pics"]:
                st_i = int(sp["name"][-1])
                dst = ws_g.Range(ws_g.Cells(sp["r1"] + 1, sp["c1"] + 1), ws_g.Cells(sp["r2"] + 1, sp["c2"] + 1))
                side = min(max(12.0, float(dst.Width) - 10.0), max(12.0, float(dst.Height) - 10.0))
                sh = ws_g.Shapes.AddPicture(
                    img_paths[st_i], False, True,
                    float(dst.Left) + (float(dst.Width) - side) / 2.0,
                    float(dst.Top) + (float(dst.Height) - side) / 2.0, side, side,
                )
                sh.Name = sp["name"]
                sh.LockAspectRatio = -1
                sh.Line.Visible = 0
                sh.Placement = 1
                pic_cnt += 1
        else:
            for it in meta["dyn_anims"]:
                wb.Names.Add(Name=it["name"], RefersTo=it["refers_to"])
            groups: dict[str, list[dict]] = {}
            for it in meta["dyn_anims"]:
                groups.setdefault(it["sheet"], []).append({**it, "formula": f"={it['name']}"})
            for sp in meta["static_pics"]:
                groups.setdefault(sp["sheet"], []).append({**sp, "align_bottom": False})
            src_a = ws_a.Range("B2")
            for sname, items in groups.items():
                ws_d = wb.Worksheets(sname)
                ws_d.Activate()
                src_a.Copy()
                time.sleep(0.02)
                p0 = None
                for idx, it in enumerate(items):
                    dst = ws_d.Range(ws_d.Cells(it["r1"] + 1, it["c1"] + 1), ws_d.Cells(it["r2"] + 1, it["c2"] + 1))
                    pic = ws_d.Pictures().Paste(Link=True) if idx == 0 else p0.Duplicate()
                    if idx == 0:
                        p0 = pic
                    pic.Formula = it["formula"]
                    pic.Name = it["name"]
                    pic.ShapeRange.Line.Visible = 0
                    pic.ShapeRange.LockAspectRatio = -1
                    ab = it.get("align_bottom", False)
                    pad = 2.0 if ab else 6.0
                    max_w = max(8.0, float(dst.Width) - 2 * pad)
                    max_h = max(8.0, float(dst.Height) - 2 * pad)
                    sc = min(max_w / max(1.0, float(pic.Width)), max_h / max(1.0, float(pic.Height)))
                    pic.Width = float(pic.Width) * sc
                    pic.Left = float(dst.Left) + (float(dst.Width) - float(pic.Width)) / 2.0
                    pic.Top = (float(dst.Top) + float(dst.Height) - float(pic.Height) - 1.5) if ab else (float(dst.Top) + (float(dst.Height) - float(pic.Height)) / 2.0)
                    pic.Placement = 1
                    pic_cnt += 1
                xl.CutCopyMode = False

        # Mount Illustrations, Lucide Icons, Smooth Charts, and Pro VBA + Nav Bar + Clock Controls!
        mount_v2_editorial_illustrations_and_icons(wb, a)

        if is_pro:
            vbp = wb.VBProject
            vbp.VBComponents.Import(str(VBA_CLOCK_PATH.resolve()))
            vbp.VBComponents.Import(str(VBA_STATE_PATH.resolve()))
            for comp, code in ((wb, THISWORKBOOK_V2_VBA), (wb.Worksheets(SH_STUDIO), STUDIO_EVENT_VBA)):
                cm = vbp.VBComponents(comp.CodeName).CodeModule
                if cm.CountOfLines > 0:
                    cm.DeleteLines(1, cm.CountOfLines)
                cm.AddFromString(code)
            mount_v2_top_nav_and_clock_controls(wb, a)
        else:
            _embed_assets()

        # Single final recalculation + Pro initial sprite sync & protection
        xl.Calculation = -4105  # xlCalculationAutomatic
        xl.CalculateFullRebuild()

        if is_pro:
            ws_c = wb.Worksheets(SH_CALC)
            ws_s = wb.Worksheets(SH_STUDIO)
            for d in range(1, 32):
                st = int(round(float(ws_c.Cells(15, 1 + d).Value2 or 1)))
                for k in range(6):
                    ws_s.Shapes(f"SPR_D{d:02d}_S{k}").Visible = -1 if (st <= 6 and k == st - 1) else 0
            hst = int(round(float(ws_c.Range("C14").Value2 or 1)))
            for k in range(6):
                ws_s.Shapes(f"SPR_MHERO_S{k}").Visible = -1 if (k == hst - 1) else 0
            _apply_v2_pro_protection(wb)

        for hn in HIDDEN_SHEETS:
            wb.Worksheets(hn).Visible = 0

        wb.Worksheets(SH_STUDIO).Activate()
        wb.Worksheets(SH_STUDIO).Range("A1").Select()
        xl.ScreenUpdating = True
        xl.EnableEvents = True
        wb.SaveAs(str(final_p.resolve()), FileFormat=fmt)
    finally:
        xl.EnableEvents = True
        wb.Close(SaveChanges=False)
        for tp in tmp_off:
            try:
                tp.unlink()
            except Exception:
                pass

    if is_pro:
        rm, um = _dedup_v2_media(final_p, a)
        print(f"  ✓ [pro_v2]   {final_p.name} ({final_p.stat().st_size:,} B, pics={pic_cnt}, media={um}/{rm}, {time.perf_counter()-t0:.1f}s)", flush=True)
    else:
        print(f"  ✓ [off_stg]  {final_p.name} ({final_p.stat().st_size:,} B, pics={pic_cnt}, {time.perf_counter()-t0:.1f}s)", flush=True)


def inject_v2_offline_form_checkboxes(xl, path: Path):
    """Convert Excel 365 cell checkboxes -> 527 Universal Excel 2016-365 Form Control Checkboxes
    (`Monthly Studio` C18:AG33 = 496, `Focus & Tasks` B8:B23 = 16, `Yearly Goals` B7:B21 = 15)."""
    t0 = time.perf_counter()
    wb = xl.Workbooks.Open(str(path.resolve()))
    try:
        xl.ScreenUpdating = False
        xl.EnableEvents = False
        xl.Calculation = -4135

        ws_s = wb.Worksheets(SH_STUDIO)
        ws_t = wb.Worksheets(SH_TASKS)
        ws_g = wb.Worksheets(SH_GOALS)
        for ws in (ws_s, ws_t, ws_g):
            if ws.CheckBoxes().Count > 0:
                ws.CheckBoxes().Delete()

        s_rng = ws_s.Range("C18:AG33"); s_rng.RemoveControls(); s_rng.NumberFormat = ";;;"
        t_rng = ws_t.Range("B8:B23");   t_rng.RemoveControls(); t_rng.NumberFormat = ";;;"
        g_rng = ws_g.Range("B7:B21");   g_rng.RemoveControls(); g_rng.NumberFormat = ";;;"

        specs = {
            SH_STUDIO: off_conv._read_sheet_specs_com(ws_s, [(r, c) for r in range(17, 33) for c in range(2, 33)]),
            SH_TASKS:  off_conv._read_sheet_specs_com(ws_t, [(r, 1) for r in range(7, 23)]),
            SH_GOALS:  off_conv._read_sheet_specs_com(ws_g, [(r, 1) for r in range(6, 21)]),
        }
        # Seed 1 Form Checkbox per sheet so Excel writes valid vmlDrawing relationships before OOXML bulk inject!
        for ws_seed in (ws_s, ws_t, ws_g):
            ws_seed.CheckBoxes().Add(10, 10, 12, 12)
        xl.Calculation = -4105
        xl.ScreenUpdating = True
        xl.EnableEvents = True
        wb.Save()
    finally:
        xl.EnableEvents = True
        wb.Close(SaveChanges=False)

    off_conv._step2_inject_form_checkboxes_ooxml(path, specs)

    wb2 = xl.Workbooks.Open(str(path.resolve()))
    try:
        xl.ScreenUpdating = False
        xl.EnableEvents = False
        # Remove the 1 unlinked seed checkbox per sheet created purely to materialize vmlDrawing
        for ws_cl in (wb2.Worksheets(SH_STUDIO), wb2.Worksheets(SH_TASKS), wb2.Worksheets(SH_GOALS)):
            for ci_cb in range(ws_cl.CheckBoxes().Count, 0, -1):
                if not str(ws_cl.CheckBoxes(ci_cb).LinkedCell or "").strip():
                    ws_cl.CheckBoxes(ci_cb).Delete()
        cbs = (
            wb2.Worksheets(SH_STUDIO).CheckBoxes().Count,
            wb2.Worksheets(SH_TASKS).CheckBoxes().Count,
            wb2.Worksheets(SH_GOALS).CheckBoxes().Count,
        )
        if cbs != (496, 16, 15):
            raise RuntimeError(f"{path.name}: checkbox count mismatch {cbs}")
        xl.Calculation = -4105
        xl.CalculateFullRebuild()
        wb2.Worksheets(SH_STUDIO).Activate()
        wb2.Worksheets(SH_STUDIO).Range("A1").Select()
        xl.ScreenUpdating = True
        xl.EnableEvents = True
        wb2.Save()
    finally:
        xl.EnableEvents = True
        wb2.Close(SaveChanges=False)
    print(f"  ✓ [off_cbs]  {path.name} (cbs=496+16+15=527, {path.stat().st_size:,} B, {time.perf_counter()-t0:.1f}s)", flush=True)


# =========================================================================== #
#  3. MOBILE PORTRAIT EDITION (`templates_v2/mobile_portrait_sheets/`)
# =========================================================================== #
@dataclass
class EditorialMobileTheme(Theme):
    ed_folder: str = ""

    @property
    def img_base(self) -> str:
        return f"{RAW_V2_ASSETS}{self.ed_folder}/sprites/"


def build_v2_mobile(a: EditorialAnimal):
    MOB_DIR.mkdir(parents=True, exist_ok=True)
    # 4-Layer Alternating Pastel Weekly Progression on Anti-Glare Tinted Paper Canvas!
    w_head = list(a.week_headers)
    w_tint = list(a.week_tints)
    w_chk = [a.primary_dark, a.secondary_dark, a.primary_dark, a.secondary_dark, a.primary_dark]
    theme = EditorialMobileTheme(
        slug=f"editorial_{a.folder}", ed_folder=a.folder,
        name=f"{a.en_title} · {a.en_sub}", emoji="",
        tagline_vi=a.vi_tagline,
        page=a.canvas, card=a.paper, ink=a.soft_ink, muted=a.muted, line=a.border,
        primary=a.hdr_band_pri, primary_dark=a.primary_dark, on_primary=a.soft_ink, soft=a.tint,
        chart_fill=blend_hex(a.primary, "#FFFFFF", 0.72), chart_line=a.grad_end,
        week_head=w_head, week_tint=w_tint, week_check=w_chk, week_on=[a.soft_ink] * 5,
        streak_lo=a.heatmap_5[0], streak_mid=a.heatmap_5[2], streak_hi=a.heatmap_5[4],
        bar=a.primary, donut_rest=a.border,
        chart_title=f"Daily Progress · {a.en_title}", chart_kind="area",
        warn_fill=a.warm_fill, warn_line=a.warm_border,
    )
    habits = [Habit(nm, goal=g, p=p) for (nm, g, p) in a.habits]
    out_p = MOB_DIR / f"{a.stem}_Mobile.xlsx"
    tdef = SimpleNamespace(
        stem=a.stem, short_key=a.folder, theme=theme, habits=habits,
        seed=a.num * 19, tracker_name=SH_STUDIO,
        label_tag=f"{a.en_title} Studio", garden_label=a.en_title,
        grown_label="Tháng này,\nđạt chuẩn:",
    )
    build_mobile_workbook(tdef, out_p, editorial_v2=True)
    print(f"  ✓ [mob_v2]   {out_p.name} ({out_p.stat().st_size:,} B)", flush=True)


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
            print(f"  ! [TIMEOUT] Killing EXCEL PID {pid}: {reason}", flush=True)
        subprocess.run(["taskkill", "/F", "/PID", str(pid)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


@contextlib.contextmanager
def _excel_timeout(pid: int, seconds: float = 60.0, label: str = ""):
    def _boom():
        _kill_pid(pid, f"{label} exceeded {seconds:.0f}s hard timeout")
    t = threading.Timer(seconds, _boom)
    t.daemon = True
    t.start()
    try:
        yield
    finally:
        t.cancel()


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
    return xl, _get_excel_pid(xl)


def _quit_excel_safe(xl, pid: int):
    try:
        xl.DisplayAlerts = False
        xl.Quit()
    except Exception:
        _kill_pid(pid, "Excel Quit failed")
    del xl
    gc.collect()
    time.sleep(0.3)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--only", nargs="*", type=int, default=None)
    ap.add_argument("--editions", nargs="*", default=["pro", "offline", "gsheets", "mobile"])
    args = ap.parse_args()

    verify_editorial_contrast()
    targets = [a for a in EDITORIAL_ANIMALS if (not args.only or a.num in args.only)]
    eds = set(args.editions)
    print(f"=== BUILDING VERSION 2 EDITORIAL STUDIO ({len(targets)} themes × {sorted(eds)}) ===", flush=True)

    if "gsheets" in eds:
        print("\n--- [1] Google Sheets Edition (templates_v2/google_sheets_edition/) ---", flush=True)
        for a in targets:
            m = build_v2_base(a, "gsheets")
            p = Path(m["base_path"])
            print(f"  ✓ [gs_v2]    {p.name} ({p.stat().st_size:,} B)", flush=True)

    if "mobile" in eds:
        print("\n--- [2] Mobile Portrait Edition (templates_v2/mobile_portrait_sheets/) ---", flush=True)
        for a in targets:
            build_v2_mobile(a)

    if "pro" in eds:
        print("\n--- [3] Pro Interactive Focus Studio (templates_v2/pro_macro/) ---", flush=True)
        pro_metas = [build_v2_base(a, "pro") for a in targets]
        for ci in range(0, len(pro_metas), 5):
            xl, pid = _new_excel()
            try:
                for m in pro_metas[ci:ci + 5]:
                    with _excel_timeout(pid, 60.0, f"build pro {m['animal'].stem}"):
                        compile_v2_com_one(xl, m)
            finally:
                _quit_excel_safe(xl, pid)

    if "offline" in eds:
        print("\n--- [4] Universal Offline No-Macro (templates_v2/excel_universal_offline/) ---", flush=True)
        off_metas = [build_v2_base(a, "offline") for a in targets]
        for ci in range(0, len(off_metas), 5):
            xl, pid = _new_excel()
            try:
                for m in off_metas[ci:ci + 5]:
                    with _excel_timeout(pid, 60.0, f"build offline {m['animal'].stem}"):
                        compile_v2_com_one(xl, m)
            finally:
                _quit_excel_safe(xl, pid)

        print("\n--- [4B] Injecting 527 Universal Form Control Checkboxes ---", flush=True)
        off_paths = [OFF_DIR / f"{a.stem}.xlsx" for a in targets]
        for ci in range(0, len(off_paths), 5):
            xl, pid = _new_excel()
            try:
                for p in off_paths[ci:ci + 5]:
                    with _excel_timeout(pid, 60.0, f"offline cbs {p.name}"):
                        inject_v2_offline_form_checkboxes(xl, p)
            finally:
                _quit_excel_safe(xl, pid)

    if BUILD_TMP.exists():
        shutil.rmtree(BUILD_TMP, ignore_errors=True)
        print(f"\n✓ Cleaned temporary staging directory: {BUILD_TMP}", flush=True)
    print("\n=== VERSION 2 EDITORIAL STUDIO BUILD COMPLETE! ===", flush=True)


if __name__ == "__main__":
    main()
