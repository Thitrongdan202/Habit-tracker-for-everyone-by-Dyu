"""
build_v6_animals_121_130.py — Unified v6.0 Next-Gen App-Grade UI Builder for #121-#130 (40 files).

Builds ALL 4 editions strictly for the 10 original cute animals (#121-#130) WITHOUT touching #01-#120:
  1. `templates/pro_macro/121..130_*_Pro.xlsm` (10 files):
       - Top Pill Navigation Bar + `App Mode (Zen)` toggle in Row 1 (38pt) across all 5 visible tabs
         with 3x (96x96) Lucide PNG icons (`lucide-icons/lucide`)
       - `modHabitState.bas` + `modMotionEngine.bas` (60 FPS Win32 Easing + 10 bespoke choreographies
         using Microsoft Fluent UI Emoji 3D PNGs + Slide-in Toast + Workbook_BeforeClose UI restore)
       - Floating Cards over 1920x1080 Blurred HD Wallpaper + Soft Drop Shadows + Smooth Area/Line Charts
       - GitHub-Style 365-Day Discipline Heatmap (`P16:AU31`) + Q1-Q4 Overview + 5-Tier Breakdown
       - Minimalist `v6.0` Banner HD (`BANNER_HD_GUIDE`) + Illustrated Bottom Strips
       - 800x800 Native Pre-Placed Sprite Stacks + OOXML Sprite-Aware & SHA-256 Media Deduplication
  2. `templates/excel_universal_offline/121..130_*.xlsx` (10 files):
       - 100% Macro-Free Universal Excel 2016-365 (Win/Mac): Dynamic Offline Linked Pictures +
         660 Universal Form Control Checkboxes (`convert_offline_v30`), Floating Cards, Blurred BG,
         Smooth Charts, 365-Day GitHub Heatmap, Lucide Card Icons, Banner HD & Bottom Strips
  3. `templates/google_sheets_edition/121..130_*.xlsx` (10 files):
       - Zero `_xludf.IMAGE(` (`=IMAGE(".../main/assets/animals_121_130/<folder>/sprites/stage_X.png",1)`),
         `_Assets!B9` Banner HD, Smooth Chart, 365-Day GitHub Heatmap, Clean 5-Tab Cloud Layout
  4. `templates/mobile_portrait_sheets/121..130_*_Mobile.xlsx` (10 files):
       - Portrait 8-col mobile layout (7-col T2-CN pre-colored checkboxes + `=C$20=""`, 0 `_xludf.IMAGE(`)

Usage:
    python -u scripts/build_v6_animals_121_130.py [--only 121 127] [--editions pro offline gsheets mobile]
"""
from __future__ import annotations

import argparse
import gc
import hashlib
import os
import random
import re
import shutil
import sys
import time
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from pathlib import Path

from PIL import Image
import win32com.client as win32
import xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell, xl_col_to_name

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
sys.path.insert(0, str(ROOT / "scripts" / "external_ui_kit"))

from design_tokens import ANIMALS_V6, AnimalV6Token, verify_all_wcag_contrast
from hx.core import (
    Theme, Styles, Canvas, REPO_RAW, REPO_URL, MONTHS_EN,
    acell, cell, colname, qs, rng, text_lines, checked_pastel_bg,
)
from hx.typography import TypographySpec, THEME_TYPOGRAPHY
from hx.tracker import (
    Habit, TrackerSpec, build_tracker, init_calc_sheet, _sample_matrix_v2,
    CALC_SHEET, CALC_ANN_COL0, CALC_FX_LBL_COL, CALC_FX_VAL_COL,
    R_TOT, day_col, N_HABITS,
)
from hx.guide import GUIDE_SHEET
from hx.daily_tasks import build_daily_tasks_sheet, DAILY_TASKS_SHEET
from hx.annual import (
    build_yearly_goals_v21, build_annual_achievements_sheet,
    build_database_sheet, build_year_history_sheet,
    YEARLY_GOALS_SHEET, ANNUAL_SHEET, ASSETS_SHEET, DATABASE_SHEET, HISTORY_SHEET,
)
from hx.annual_lore import ANNUAL_LORE as ANNUAL_LORE_REGISTRY
from hx.addons import add_cactus_weekly_strip
from hx.mobile import build_mobile_workbook

import excel_com_enhancer as com_enh
import convert_offline_v30 as off_conv

ASSETS_121_DIR = ROOT / "assets" / "animals_121_130"
KIT_DIR = ROOT / "scripts" / "external_ui_kit"
FLUENT_DIR = KIT_DIR / "fluent_fx"
ICONS_DIR = KIT_DIR / "rendered_icons"
VBA_STATE_PATH = ROOT / "vba_scripts" / "modHabitState.bas"
VBA_MOTION_PATH = ROOT / "vba_scripts" / "modMotionEngine.bas"

BUILD_TMP = ROOT / "_build_tmp"
PRO_OUT_DIR = ROOT / "templates" / "pro_macro"
OFF_OUT_DIR = ROOT / "templates" / "excel_universal_offline"
GS_OUT_DIR = ROOT / "templates" / "google_sheets_edition"
MOB_OUT_DIR = ROOT / "templates" / "mobile_portrait_sheets"

HIDDEN_SHEETS = {CALC_SHEET, DATABASE_SHEET, ASSETS_SHEET, HISTORY_SHEET}

# Excel COM constants
XL_CONTINUOUS = 1
XL_HAIRLINE = 1
XL_THIN = 2
XL_MEDIUM = -4138
XL_EDGE_LEFT = 7
XL_EDGE_TOP = 8
XL_EDGE_BOTTOM = 9
XL_EDGE_RIGHT = 10
XL_INSIDE_H = 12
XL_NONE = -4142

THISWORKBOOK_V6_VBA = (
    "Option Explicit\r\n"
    "Private Sub Workbook_Open()\r\n"
    "    modHabitState.InitWorkbookFastMode\r\n"
    "End Sub\r\n"
    "Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)\r\n"
    "    modHabitState.FlushAllDirty\r\n"
    "End Sub\r\n"
    "Private Sub Workbook_BeforeClose(Cancel As Boolean)\r\n"
    "    modHabitState.FlushAllDirty\r\n"
    "    modHabitState.CleanupAllFX\r\n"
    "    modMotionEngine.RestoreExcelUISafe\r\n"
    "End Sub\r\n"
    "Private Sub Workbook_Deactivate()\r\n"
    "    modMotionEngine.RestoreExcelUISafe\r\n"
    "End Sub\r\n"
    "Private Sub Workbook_SheetActivate(ByVal Sh As Object)\r\n"
    "    modHabitState.HandleSheetActivate Sh\r\n"
    "End Sub\r\n"
)


def _hex_to_bgr(hex_str: str, fallback: int = 0x555555) -> int:
    s = hex_str.strip().lstrip("#")
    if len(s) != 6:
        return fallback
    r, g, b = int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)
    return r + (g << 8) + (b << 16)


def _blend_hex(hex_a: str, hex_b: str, t: float) -> str:
    a = hex_a.lstrip("#")
    b = hex_b.lstrip("#")
    ra, ga, ba = int(a[0:2], 16), int(a[2:4], 16), int(a[4:6], 16)
    rb, gb, bb = int(b[0:2], 16), int(b[2:4], 16), int(b[4:6], 16)
    r = int(round(ra * (1 - t) + rb * t))
    g = int(round(ga * (1 - t) + gb * t))
    bl = int(round(ba * (1 - t) + bb * t))
    return f"#{r:02X}{g:02X}{bl:02X}"


@dataclass
class AnimalV6Theme(Theme):
    """Theme subclass pointing `img_base` cleanly to `assets/animals_121_130/<folder>/sprites/`."""
    asset_folder: str = ""
    is_dark_cozy: bool = False

    @property
    def img_base(self) -> str:
        return f"{REPO_RAW}animals_121_130/{self.asset_folder}/sprites/"


def _make_v6_theme(tk: AnimalV6Token) -> AnimalV6Theme:
    # Register clean modern UI typography & bespoke annual lore in memory (ZERO edits to hx/!)
    THEME_TYPOGRAPHY[tk.slug] = TypographySpec(
        display_en="Segoe UI Semibold",
        display_caps="Segoe UI Semibold",
        title_vn="Segoe UI",
        num_font="Segoe UI Semibold",
        body_ui="Segoe UI",
    )
    ANNUAL_LORE_REGISTRY[tk.slug] = tk.annual_lore if tk.annual_lore else {
        "banner": f"{tk.emoji}  {tk.banner_title} — ĐẠI SẢNH KỶ LUẬT & 365 HEATMAP",
        "subtitle": tk.banner_sub_vi,
        "kpi1": f"{tk.emoji}  TỔNG LƯỢT HOÀN THÀNH CẢ NĂM",
        "kpi1_unit": "ngày đạt chuẩn ≥ ",
        "garden": f"{tk.emoji}  HÀNH TRÌNH 12 THÁNG CÙNG {tk.banner_title}",
        "chart_title": f"XU HƯỚNG KỶ LUẬT 12 THÁNG • {tk.banner_title}",
        "chart_style": "area",
        "wall": f"🏆  8 HUY HIỆU KỶ LUẬT • {tk.banner_title}",
        "counter": f"{tk.emoji}  HUY HIỆU ĐÃ MỞ",
        "badges": [
            (f"{tk.emoji} Bước Chân Đầu Tiên",    "Hoàn thành tối thiểu 1 ngày đạt chuẩn ≥ 75%"),
            ("🔥 Nhịp Điệu 7 Ngày",                "Duy trì chuỗi kỷ luật 7 ngày liên tiếp"),
            ("💎 Bản Lĩnh 21 Ngày",                "Duy trì chuỗi 21 ngày không bỏ lỡ"),
            ("👑 Huyền Thoại 30 Ngày",             "Chinh phục chuỗi 30 ngày bất bại"),
            ("🌟 Tháng Rực Rỡ ≥ 80%",              "Đạt tỉ lệ hoàn thành tối thiểu 80% trong 1 tháng"),
            ("🏅 Bậc Thầy 100 Ngày",               "Tích lũy 100 ngày đạt chuẩn ≥ 75% trong năm"),
            ("🎯 Chinh Phục Mục Tiêu",             "Hoàn thành tối thiểu 50% Yearly Goals"),
            (f"✨ Đỉnh Cao {tk.banner_title}",     "Đạt trung bình năm ≥ 80% hoặc ≥ 250 ngày chuẩn"),
        ],
        "ranks": (
            f"✨ Sẵn sàng khởi hành cùng {tk.banner_title}!",
            f"🌱 Tân Binh {tk.banner_title} (Đang vào nhịp)",
            f"🌟 Chuyên Gia {tk.banner_title} (Bền bỉ ấn tượng)",
            f"👑 Huyền Thoại {tk.banner_title} (Kỷ luật tối thượng!)",
        ),
    }

    wp = list(tk.week_head)
    wt = list(tk.week_tint)
    stage_names_6 = ["Khởi điểm", "Bước đầu", "Vào nhịp", "Ổn định", "Bứt phá", "Tối thượng ✨"]
    if tk.is_dark:
        # High-contrast Dark Cozy Mode (#127 Fennec Fox): bright gold primary_dark & vivid dark-mode tints!
        w_chk = ["#D8B4FE", "#FDE68A", "#93C5FD", "#F9A8D4", "#A7F3D0"]
        w_on = ["#FFFFFF", "#141422", "#FFFFFF", "#141422", "#FFFFFF"]
        return AnimalV6Theme(
            slug=tk.slug,
            asset_folder=tk.folder,
            is_dark_cozy=True,
            name=f"{tk.banner_title} — {tk.label_tag}",
            emoji=tk.emoji,
            tagline_vi=tk.banner_sub_vi,
            page=tk.canvas_tint,
            card=tk.card_bg,
            ink=tk.text_primary,
            muted=tk.text_muted,
            line=tk.border_subtle,
            primary=tk.accent_primary,
            primary_dark="#F4CE6A",         # Bright warm desert gold on dark cards (10.4:1 contrast!)
            on_primary=tk.on_accent,
            soft=tk.card_elevated,
            chart_fill="#6E58A8",
            chart_line="#F4CE6A",
            week_head=wp,
            week_tint=wt,
            week_check=w_chk,
            week_on=w_on,
            streak_lo="#252540",
            streak_mid="#5B4A8A",
            streak_hi="#8B6FC2",
            bar="#7C5CE0",                  # Rich royal violet: white text on Data Bars has 5.8:1 WCAG AA contrast!
            donut_rest="#353555",
            chart_markers=True,
            chart_title=f"DAILY PROGRESS • {tk.banner_title}",
            chart_kind="area",
            check_fill_override="#38325E",
            hero_header_bg=tk.card_elevated,
            hero_header_fg="#F4CE6A",
            warn_fill="#2C2747",
            warn_line="#E5B95C",
            stage_names=stage_names_6,
        )

    w_chk = [_blend_hex(c, "#1F2937", 0.16) for c in wp]
    w_on = ["#FFFFFF"] * 5
    return AnimalV6Theme(
        slug=tk.slug,
        asset_folder=tk.folder,
        is_dark_cozy=False,
        name=f"{tk.banner_title} — {tk.label_tag}",
        emoji=tk.emoji,
        tagline_vi=tk.banner_sub_vi,
        page=tk.canvas_tint,
        card=tk.card_bg,
        ink=tk.text_primary,
        muted=tk.text_muted,
        line=tk.border_subtle,
        primary=tk.accent_primary,
        primary_dark=tk.accent_dark,
        on_primary=tk.on_accent,
        soft=tk.accent_soft,
        chart_fill=_blend_hex(tk.accent_primary, "#FFFFFF", 0.62),
        chart_line=tk.accent_primary,
        week_head=wp,
        week_tint=wt,
        week_check=w_chk,
        week_on=w_on,
        streak_lo=tk.heatmap_5[0],
        streak_mid=tk.heatmap_5[2],
        streak_hi=tk.heatmap_5[4],
        bar=tk.accent_primary,
        donut_rest=tk.border_subtle,
        chart_markers=True,
        chart_title=f"DAILY PROGRESS • {tk.banner_title}",
        chart_kind="area",
        hero_header_bg=tk.accent_soft,
        hero_header_fg=tk.accent_dark,
        warn_fill=tk.card_elevated,
        warn_line=tk.accent_secondary,
        stage_names=stage_names_6,
    )


def _v6_habits(tk: AnimalV6Token) -> list[Habit]:
    return [Habit(nm, goal=g, p=p) for (nm, g, p) in tk.habits]


def _seed_v6_multi_month_grid(seed: int, habits: list[Habit], month: int) -> list[list[bool]]:
    """Generate realistic multi-month habit grids (Jun-Oct 2026) so the 365-Day GitHub Heatmap
    immediately lights up all 5 Catppuccin intensity tiers right on first open!"""
    rnd = random.Random(seed + month * 37)
    n = len(habits)
    dim = {6: 30, 7: 31, 8: 31, 9: 30, 10: 31}.get(month, 30)
    grid = [[False] * 31 for _ in range(N_HABITS)]
    # Mix of 0%, 25%, 50%, 75%, 100% days so every tier of the GitHub heatmap shines!
    tier_pool = [0.0, 0.25, 0.38, 0.50, 0.62, 0.75, 0.88, 1.00, 1.00, 0.75, 0.50, 0.88]
    for d in range(dim):
        if month == 10 and d >= 22:
            ratio = 0.0
        else:
            ratio = tier_pool[(d + month * 3 + rnd.randint(0, 2)) % len(tier_pool)]
        k = 0 if ratio <= 0 else (n if ratio >= 0.99 else max(1, min(n - 1, int(round(ratio * n)))))
        idxs = list(range(n))
        rnd.shuffle(idxs)
        for i in idxs[:k]:
            grid[i][d] = True
    return grid


# =========================================================================== #
#  1. CUSTOM v6.0 GUIDE BUILDER (Banner HD + v6.0 Next-Gen UI + Credits!)
# =========================================================================== #
def build_v6_guide(wb, styles: Styles, tk: AnimalV6Token, tracker_sheet: str,
                   extra_tabs: list[tuple[str, str]], edition: str) -> dict:
    t = styles.t
    universal = edition in ("pro_xlsm", "offline")
    gsheets = (edition == "gsheets")
    ws = wb.add_worksheet(GUIDE_SHEET)
    cv = Canvas(wb, ws, styles, GUIDE_SHEET, universal=universal, gsheets=gsheets)
    q = qs(GUIDE_SHEET)

    last_c = 6  # B:G (6 cols)
    cv.col(0, 3.0)
    for c in range(1, last_c + 1):
        cv.col(c, 22.0)
    cv.col(last_c + 1, 3.0)
    cv.row(0, 38 if edition == "pro_xlsm" else 14)

    # Rows 2..4: Minimalist Hero Header
    cv.row(1, 40)
    cv.row(2, 24)
    cv.row(3, 24)
    ver_tag = "v6.0 Next-Gen Pro" if edition == "pro_xlsm" else ("v6.0 Universal" if edition == "offline" else "v6.0 Cloud")
    cv.merge(1, 1, 1, last_c, f"{t.emoji}  {t.name}  —  HƯỚNG DẪN SỬ DỤNG ({ver_tag})",
             font_name="Segoe UI", font_size=15.5, bold=True, align="center",
             bg_color=t.primary, font_color=t.on_primary)
    cv.merge(2, 1, 2, last_c, t.tagline_vi, font_size=10, italic=True, align="center",
             bg_color=t.soft, font_color=t.ink)
    if edition == "pro_xlsm":
        mode_txt = "⚡ BẢN PRO v6.0 NEXT-GEN UI (.XLSM)  •  Top Pill Navigation Bar + Zen App Mode + 60 FPS Easing FX + 365-Day Heatmap"
    elif edition == "offline":
        mode_txt = "✨ BẢN EXCEL OFFLINE KHÔNG MACRO (v6.0 .XLSX)  •  660 Form Checkboxes + 365-Day Heatmap + Floating Cards + 0 cảnh báo bảo mật"
    else:
        mode_txt = "☁️ BẢN GOOGLE SHEETS EDITION (v6.0)  •  Cache _Assets + INDEX siêu mượt + 365-Day Heatmap + Script 1-Click!"
    cv.merge(3, 1, 3, last_c, mode_txt, font_size=9, bold=True, align="center",
             bg_color=t.card, font_color=t.primary_dark)
    cv.box(1, 1, 3, last_c, t.line)

    # Row 5: Dedicated 1800x340 Minimalist v6.0 Banner HD Showcase
    r = 4
    cv.row(r, 134)
    if gsheets:
        cv.merge(r, 1, r, last_c, "=_Assets!$B$9", align="center", bg_color=t.card)
    else:
        cv.merge(r, 1, r, last_c, "", align="center", bg_color=t.card)
    cv.box(r, 1, r, last_c, t.line)
    r += 1

    if gsheets:
        cv.row(r, 10); r += 1
        cv.row(r, 46)
        cv.merge(
            r, 1, r, last_c,
            "💡 Mẹo mở trên Google Sheets (3 giây): Chọn vùng ô TRUE/FALSE → Chèn (Insert) → Hộp kiểm (Checkbox) "
            "— HOẶC vào Tiện ích mở rộng (Extensions) → Apps Script → dán file google_sheets_1click_setup.gs và chạy setupHabitTracker()!",
            font_size=9.5, align="left", indent=1, text_wrap=True,
            bg_color=t.warn_fill, font_color=t.ink,
        )
        cv.box(r, 1, r, last_c, t.warn_line)
        r += 1

    cv.row(r, 12); r += 1

    # Tab Map Card
    cv.row(r, 28)
    cv.merge(r, 1, r, last_c, f"🗂️  CẤU TRÚC 5 SHEET APP-GRADE UI ({ver_tag})",
             bold=True, font_size=10.5, align="left", indent=1,
             bg_color=t.primary, font_color=t.on_primary)
    tracker_desc = (
        "Bảng theo dõi 31 ngày App-Grade UI: đổi Tháng/Năm tự lưu _Database, biểu đồ Smooth Curve & 60 FPS Motion FX!"
        if edition == "pro_xlsm"
        else "Bảng theo dõi 31 ngày gọn nhẹ: lịch động, hoạt ảnh 6 giai đoạn, biểu đồ Smooth Curve & Streak Heatmap!"
    )
    tab_rows = [
        (GUIDE_SHEET, "Trang chào mừng, banner v6.0, hướng dẫn nhanh & bảng tùy chỉnh ngưỡng tiến hóa 6 giai đoạn."),
        (tracker_sheet, tracker_desc),
    ] + extra_tabs
    for idx, (tname, desc) in enumerate(tab_rows):
        rr = r + 1 + idx
        cv.row(rr, max(32, text_lines(desc, 78, factor=0.80) * 16 + 14))
        bg = t.card if idx % 2 == 0 else t.page
        cv.merge(rr, 1, rr, 2, tname, bold=True, font_size=10, align="left", indent=1,
                 bg_color=bg, font_color=t.primary_dark)
        cv.merge(rr, 3, rr, last_c, desc, font_size=10, align="left", indent=1, text_wrap=True,
                 bg_color=bg, font_color=t.ink)
        cv.hline(rr, 1, last_c, t.line)
    cv.box(r, 1, r + len(tab_rows), last_c, t.line)
    r = r + len(tab_rows) + 2
    cv.row(r - 1, 12)

    def info_card(start_r: int, c1: int, c2: int, title: str, bullets: list[str]) -> int:
        cv.row(start_r, 28)
        cv.merge(start_r, c1, start_r, c2, title, bold=True, font_size=10, align="left", indent=1,
                 bg_color=t.primary, font_color=t.on_primary)
        span_w = sum(cv.widths.get(c, 22.0) for c in range(c1, c2 + 1)) - 4
        cur = start_r + 1
        for b in bullets:
            h = max(48, text_lines(b, span_w, factor=0.76) * 16 + 18)
            cv.row(cur, max(cv.heights.get(cur, 0), h))
            cv.merge(cur, c1, cur, c2, b, font_size=9.6, align="left", text_wrap=True,
                     bg_color=t.card, font_color=t.ink, indent=1)
            cv.hline(cur, c1, c2, t.line)
            cur += 1
        cv.box(start_r, c1, cur - 1, c2, t.line)
        return cur

    # 2x2 Feature Cards
    c1_end = info_card(r, 1, 3, "🚀  1. CÁCH SỬ DỤNG NHANH (v6.0 APP UI)", [
        "1️⃣  Dùng thanh Pill Navigation Bar ở hàng đầu tiên (bản Pro) để chuyển mượt giữa 5 trang như ứng dụng desktop; bấm App Mode (Zen) để ẩn thanh công thức/tiêu đề cột (tự khôi phục an toàn khi đóng file!).",
        "2️⃣  Mở tab Tracker, sửa tên 8 thói quen mẫu ở cột B17:B36 theo mục tiêu của bạn và click trực tiếp ô Checkbox (☑ / ☐) mỗi ngày.",
        "3️⃣  Đạt 100% ngày hoặc bấm Thử Hiệu Ứng Pro để kích hoạt 60 FPS Easing Motion Engine (Fluent 3D FX + Slide-in Toast)!",
    ])
    c2_end = info_card(r, 4, 6, "📊  2. 365-DAY HEATMAP & DỮ LIỆU MẪU", [
        "🗓️  Mở tab 🏆 Tổng Kết & Thành Tựu Năm để xem Bản đồ nhiệt kỷ luật 365 ngày (GitHub-Style Heatmap 5 sắc độ) & Tổng quan 4 Quý!",
        "⚡  File điền sẵn dữ liệu mẫu 5 tháng (T6–T10/2026) để Heatmap rực rỡ ngay khi mở. Muốn bắt đầu mới: chọn năm 2027 hoặc xóa vùng C17:AG36!",
        "↩  Bản Pro hỗ trợ Ctrl+Z hoàn tác tức thì, tự lưu nhiều Tháng/Năm vào _Database và tự động mở khóa 8 Huy hiệu kỷ luật.",
    ])
    r = max(c1_end, c2_end) + 1
    cv.row(r - 1, 12)

    # Section 5: 6-Stage Evolution Preview & Threshold Config (CFG_THR_1/2/3!)
    r_cfg = r
    cv.row(r_cfg, 28)
    cv.merge(r_cfg, 1, r_cfg, last_c,
             f"✨  5. HOẠT ẢNH 6 GIAI ĐOẠN {tk.banner_title} & NGƯỠNG TÙY CHỈNH",
             bold=True, font_size=10.5, align="left", indent=1,
             bg_color=t.primary, font_color=t.on_primary)

    r_thr = r_cfg + 1
    cv.row(r_thr, 26)
    cv.put(r_thr, 1, "Ngưỡng Stage 2:", bold=True, font_size=9.2, align="right", bg_color=t.soft, font_color=t.ink, indent=1)
    cv.put(r_thr, 2, 0.25, bold=True, font_size=10, align="center", num_format="0%", bg_color=t.card, font_color=t.primary_dark)
    cv.put(r_thr, 3, "Ngưỡng Stage 3:", bold=True, font_size=9.2, align="right", bg_color=t.soft, font_color=t.ink, indent=1)
    cv.put(r_thr, 4, 0.50, bold=True, font_size=10, align="center", num_format="0%", bg_color=t.card, font_color=t.primary_dark)
    cv.put(r_thr, 5, "Ngưỡng Stage 4:", bold=True, font_size=9.2, align="right", bg_color=t.soft, font_color=t.ink, indent=1)
    cv.put(r_thr, 6, 0.75, bold=True, font_size=10, align="center", num_format="0%", bg_color=t.card, font_color=t.primary_dark)
    wb.define_name("CFG_THR_1", f"={q}!{acell(r_thr, 2)}")
    wb.define_name("CFG_THR_2", f"={q}!{acell(r_thr, 4)}")
    wb.define_name("CFG_THR_3", f"={q}!{acell(r_thr, 6)}")
    cv.grid(r_thr, 1, r_thr, last_c, t.line)

    r_shead = r_thr + 1
    r_simg = r_thr + 2
    r_sdesc = r_thr + 3
    cv.row(r_shead, 24)
    cv.row(r_simg, 96)
    cv.row(r_sdesc, 34)
    pct_subs = ["0% (Khởi điểm)", "1%–24% (Bắt đầu)", "25%–49% (Vào nhịp)",
                "50%–74% (Ổn định)", "75%–99% (Sắp trọn)", "100% (Hoàn hảo ✨)"]
    guide_sprite_slots = []
    st_lbls = t.stage_names or ["Khởi điểm", "Bước đầu", "Vào nhịp", "Ổn định", "Bứt phá", "Tối thượng ✨"]
    for idx in range(6):
        c = 1 + idx
        cv.put(r_shead, c, f"S{idx} • {st_lbls[idx]}", bold=True, font_size=9.0, align="center",
               bg_color=(t.primary if idx == 5 else t.soft),
               font_color=(t.on_primary if idx == 5 else t.ink))
        if universal:
            cv.put(r_simg, c, "", align="center", bg_color=t.card)
            guide_sprite_slots.append({
                "name": f"Guide_Stage{idx}", "sheet": GUIDE_SHEET,
                "r1": r_simg, "c1": c, "r2": r_simg, "c2": c,
                "formula": f"=_Assets!$B${2 + idx}",
            })
        else:
            cv.put(r_simg, c, f"=_Assets!$B${2 + idx}", align="center", bg_color=t.card)
        cv.put(r_sdesc, c, pct_subs[idx], bold=(idx == 5), font_size=8.5, align="center", text_wrap=True,
               bg_color=(t.soft if idx == 5 else t.card),
               font_color=(t.primary_dark if idx == 5 else t.muted))
    cv.grid(r_shead, 1, r_sdesc, last_c, t.line)

    r_tip = r_sdesc + 1
    tip_txt = (
        "✨  TÙY BIẾN ẢNH RIÊNG: Chuột phải tên tab → Unhide → _Assets → thay ảnh PNG trong B2:B7 → "
        + ("bấm nút 🔄 SyncSprites ngay trên _Assets rồi ẩn lại!" if edition == "pro_xlsm" else "ẩn lại _Assets để tự động đồng bộ toàn bộ file!")
    )
    cv.row(r_tip, 44)
    cv.merge(r_tip, 1, r_tip, last_c, tip_txt, font_size=9.2, align="left", text_wrap=True,
             bg_color=t.warn_fill, font_color=t.ink, indent=1)
    cv.box(r_cfg, 1, r_tip, last_c, t.line)

    # Footer & Open-Source UI Kit Attribution
    r_foot = r_tip + 2
    cv.row(r_foot - 1, 10)
    cv.row(r_foot, 28)
    cv.merge(r_foot, 1, r_foot, last_c,
             f"💛  © 2026 Dyu (Thân Trọng Duy)  •  Habit Tracker Collection v6.0 Next-Gen UI  •  {REPO_URL}",
             font_size=9.2, italic=True, align="center", bg_color=t.page, font_color=t.muted)

    r_cred = r_foot + 1
    cv.row(r_cred, 26)
    cv.merge(
        r_cred, 1, r_cred, last_c,
        "🎨  UI Kit: Lucide Icons (ISC) • Microsoft Fluent UI Emoji 3D (MIT) • Catppuccin-inspired Layered Tokens • Original Cute Animal Art (v6.0).",
        font_size=8.4, italic=True, align="center", bg_color=t.soft, font_color=t.ink,
    )
    cv.box(r_cred, 1, r_cred, last_c, t.line)

    wb.define_name("ANCHOR_GUIDE", f"={q}!$B$2")
    ws.hide_gridlines(2)
    ws.set_zoom(88)
    ws.set_tab_color(t.primary_dark)
    ws.set_landscape()
    ws.set_paper(9)
    ws.fit_to_pages(1, 0)
    ws.set_margins(0.3, 0.3, 0.35, 0.35)
    cv.flush()

    return {
        "linked_pictures": guide_sprite_slots,
        "guide_last_row": r_cred + 1,  # 1-based row of credit line
        "sec5_row": r_cfg + 1,         # 1-based row of Section 5 header
    }


# =========================================================================== #
#  2. GITHUB-STYLE 365-DAY DISCIPLINE HEATMAP + QUARTER OVERVIEW (`P2:AU42`)
# =========================================================================== #
def append_v6_annual_heatmap_dashboard(
    wb, ws_ann, styles: Styles, tk: AnimalV6Token, tracker_sheet_name: str,
    pro_tr,
):
    """Mount the GitHub-Style 365-Day Discipline Heatmap (`P16:AU31`), Quarterly Overview (`P6:AU11`),
    and 5-Tier Intensity Breakdown (`P33:AU42`) cleanly onto `🏆 Tổng Kết & Thành Tựu Năm`
    with ZERO overlap on existing `B2:N42` & `H35:H42` badges!"""
    t = styles.t
    tr_q = qs(tracker_sheet_name)
    db_q = qs(DATABASE_SHEET)
    cq = qs(CALC_SHEET)
    ramp = tk.heatmap_5  # (c0, c1, c2, c3, c4)

    # Column widths: O (14) gutter 2.4 | P (15) Month label 5.6 | Q..AU (16..46) 31 squares 2.72 | AV (47) gutter 2.4
    ws_ann.set_column(14, 14, 2.4)
    ws_ann.set_column(15, 15, 5.6)
    ws_ann.set_column(16, 46, 2.72)
    ws_ann.set_column(47, 47, 2.4)
    # Uniform 20pt row height on Row 21 (0-based 20) so all 12 heatmap months (Rows 18..29) are uniform squares!
    ws_ann.set_row(20, 20)

    def _f(**kw):
        base = {"font_name": "Segoe UI", "valign": "vcenter", "font_color": t.ink, "bg_color": t.card}
        base.update(kw)
        return wb.add_format(base)

    # --- A. RIGHT HEADER BANNER (`P2:AU4` -> rows 1..3, cols 15..46) ---
    f_hdr_top = _f(font_size=13.5, bold=True, align="left", indent=2, bg_color=t.primary, font_color=t.on_primary,
                   top=1, top_color=t.line, left=1, left_color=t.line, right=1, right_color=t.line)
    f_hdr_sub = _f(font_size=9.2, italic=True, align="left", indent=2, bg_color=t.soft, font_color=t.ink,
                   bottom=1, bottom_color=t.line, left=1, left_color=t.line, right=1, right_color=t.line)
    ws_ann.merge_range(1, 15, 2, 46, f"{tk.emoji}  BẢN ĐỒ NHIỆT 365 NGÀY & TỔNG QUAN QUÝ  •  v6.0", f_hdr_top)
    ws_ann.merge_range(3, 15, 3, 46,
                       '="GitHub-Style 365-Day Discipline Heatmap năm "&$B$3&"  •  Tự động đồng bộ _Database & tháng đang mở"',
                       f_hdr_sub)

    # --- B. 4 QUARTERLY OVERVIEW CARDS (`P6:AU11` -> rows 5..10, cols 15..46: 4 cards × 8 cols each!) ---
    q_meta = [
        ("QUÝ 1  •  T01–T03", 1, 3),
        ("QUÝ 2  •  T04–T06", 4, 6),
        ("QUÝ 3  •  T07–T09", 7, 9),
        ("QUÝ 4  •  T10–T12", 10, 12),
    ]
    f_qh = _f(font_size=8.8, bold=True, align="center", bg_color=t.soft, font_color=t.ink,
              top=1, top_color=t.line, bottom=1, bottom_color=t.line, left=1, left_color=t.line, right=1, right_color=t.line)
    f_qv = _f(font_size=21, bold=True, align="center", num_format="0%", bg_color=t.card, font_color=t.primary_dark,
              left=1, left_color=t.line, right=1, right_color=t.line)
    f_qs = _f(font_size=8.3, align="center", bg_color=t.card, font_color=t.muted,
              bottom=1, bottom_color=t.line, left=1, left_color=t.line, right=1, right_color=t.line)
    for qi, (qlab, m1, m2) in enumerate(q_meta):
        c1 = 15 + qi * 8
        c2 = c1 + 7
        done_q = f"{cq}!{rng(m1, CALC_ANN_COL0 + 2, m2, CALC_ANN_COL0 + 2)}"
        goal_q = f"{cq}!{rng(m1, CALC_ANN_COL0 + 3, m2, CALC_ANN_COL0 + 3)}"
        prf_q = f"{cq}!{rng(m1, CALC_ANN_COL0 + 6, m2, CALC_ANN_COL0 + 6)}"
        ws_ann.merge_range(5, c1, 5, c2, qlab, f_qh)
        ws_ann.merge_range(6, c1, 9, c2, f'=IFERROR(MIN(1,SUM({done_q})/SUMIF({done_q},">0",{goal_q})),0)', f_qv)
        ws_ann.merge_range(10, c1, 10, c2, f'="✨ "&SUM({prf_q})&" ngày 100%"', f_qs)

    # --- C. GITHUB-STYLE 365-DAY DISCIPLINE HEATMAP (`P16:AU31` -> rows 15..30, cols 15..46) ---
    # Row 16 (0-based 15): Section Title Bar
    f_hm_hdr = _f(font_size=10.2, bold=True, align="left", indent=3, bg_color=t.primary, font_color=t.on_primary,
                  top=1, top_color=t.line, left=1, left_color=t.line, right=1, right_color=t.line)
    ws_ann.merge_range(15, 15, 15, 46,
                       f"BẢN ĐỒ NHIỆT KỶ LUẬT 365 NGÀY (12 THÁNG × 31 NGÀY)  •  {tk.banner_title}",
                       f_hm_hdr)

    # Row 17 (0-based 16): Day numbers 1..31
    f_hm_mlbl_h = _f(font_size=8.0, bold=True, align="center", bg_color=t.soft, font_color=t.ink,
                     left=1, left_color=t.line, bottom=1, bottom_color=t.line)
    f_hm_day_h = _f(font_size=7.4, bold=True, align="center", bg_color=t.soft, font_color=t.muted,
                    bottom=1, bottom_color=t.line)
    ws_ann.write(16, 15, "Tháng", f_hm_mlbl_h)
    for d in range(1, 32):
        ws_ann.write_number(16, 15 + d, d, f_hm_day_h)

    # Rows 18..29 (0-based 17..28): 12 Months × 31 Crisp GitHub Squares!
    f_hm_mlbl = _f(font_size=8.4, bold=True, align="center", bg_color=t.card, font_color=t.ink,
                   left=1, left_color=t.line)
    # White/card-colored thin inner borders create sleek separated GitHub rounded-look squares!
    f_hm_tile = _f(font_size=7, align="center", num_format=";;;",
                   bg_color=ramp[0], font_color=ramp[0],
                   top=1, top_color=t.card, bottom=1, bottom_color=t.card,
                   left=1, left_color=t.card, right=1, right_color=t.card)

    live_m_ref = pro_tr.s["m"]  # _Calc!$C$1
    live_y_ref = pro_tr.s["y"]  # _Calc!$C$2
    for m in range(1, 13):
        rr = 16 + m  # 0-based 17..28 -> Excel Rows 18..29
        ws_ann.write(rr, 15, f"T{m:02d}", f_hm_mlbl)
        for d in range(1, 32):
            cc = 15 + d  # 0-based 16..46 -> Cols Q..AU
            tr_day_col = colname(day_col(d))  # C..AG
            db_day_col = colname(4 + d - 1)   # E..AI
            f_str = (
                f'=IF({d}>DAY(DATE($B$3,{m + 1},0)),"",'
                f'IF(AND($B$3={live_y_ref},{m}={live_m_ref}),{tr_q}!{tr_day_col}$12,'
                f'IFERROR(COUNTIFS({db_q}!$A$2:$A$601,TEXT($B$3,"0000")&"-"&TEXT({m},"00"),'
                f'{db_q}!$C$2:$C$601,"?*",{db_q}!${db_day_col}$2:${db_day_col}$601,TRUE)/'
                f'COUNTIFS({db_q}!$A$2:$A$601,TEXT($B$3,"0000")&"-"&TEXT({m},"00"),'
                f'{db_q}!$C$2:$C$601,"?*"),0)))'
            )
            ws_ann.write_formula(rr, cc, f_str, f_hm_tile)

    # 5-Level GitHub Heatmap Conditional Formatting on Q18:AU29 (strictly ordered high -> low + stop_if_true!)
    hm_rng = "Q18:AU29"
    ws_ann.conditional_format(hm_rng, {
        "type": "formula", "criteria": '=Q18=""',
        "format": wb.add_format({"bg_color": t.card, "font_color": t.card}),
        "stop_if_true": True,
    })
    for thr, col_hex in ((0.90, ramp[4]), (0.65, ramp[3]), (0.35, ramp[2]), (0.0001, ramp[1])):
        ws_ann.conditional_format(hm_rng, {
            "type": "formula",
            "criteria": f"=AND(ISNUMBER(Q18),Q18>={thr})",
            "format": wb.add_format({"bg_color": col_hex, "font_color": col_hex}),
            "stop_if_true": True,
        })

    # Row 30 (0-based 29): 5-Swatch Visual Legend + Live Active Days Counter
    f_leg_bg = _f(font_size=8.4, bold=True, align="left", indent=1, bg_color=t.card, font_color=t.ink,
                  left=1, left_color=t.line, top=1, top_color=t.line)
    f_leg_lbl = _f(font_size=8.2, bold=True, align="center", bg_color=t.card, font_color=t.muted,
                   top=1, top_color=t.line)
    f_leg_cnt = _f(font_size=8.6, bold=True, align="right", indent=1, bg_color=t.card, font_color=t.primary_dark,
                   right=1, right_color=t.line, top=1, top_color=t.line)
    ws_ann.merge_range(29, 15, 29, 20, "Mức độ kỷ luật:", f_leg_bg)
    ws_ann.merge_range(29, 21, 29, 22, "Ít", f_leg_lbl)
    for sw_i, sw_hex in enumerate(ramp):
        f_sw = wb.add_format({
            "bg_color": sw_hex,
            "top": 1, "top_color": t.card, "bottom": 1, "bottom_color": t.card,
            "left": 1, "left_color": t.card, "right": 1, "right_color": t.card,
        })
        ws_ann.write_blank(29, 23 + sw_i, None, f_sw)
    ws_ann.merge_range(29, 28, 29, 30, "Nhiều", f_leg_lbl)
    ws_ann.merge_range(
        29, 31, 29, 46,
        '="🔥 Hoạt động: "&COUNTIF($Q$18:$AU$29,">0")&" / 365 ngày  •  ✨ 100%: "&COUNTIF($Q$18:$AU$29,">=0.999")&" ngày"',
        f_leg_cnt,
    )

    # Row 31 (0-based 30): Subtle Heatmap Hint Footer
    f_hm_foot = _f(font_size=8.0, italic=True, align="center", bg_color=t.soft, font_color=t.muted,
                   bottom=1, bottom_color=t.line, left=1, left_color=t.line, right=1, right_color=t.line)
    ws_ann.merge_range(30, 15, 30, 46,
                       "Đổi năm ở ô B3 (2024–2040) để soi lại toàn bộ 365 ngày — mỗi ô vuông phản ánh % hoàn thành trong ngày đó!",
                       f_hm_foot)

    # --- D. 5-TIER DISCIPLINE INTENSITY BREAKDOWN CARD (`P33:AU42` -> rows 32..41, cols 15..46) ---
    ws_ann.merge_range(32, 15, 32, 46,
                       "📊  PHÂN BỔ 5 CẤP ĐỘ KỶ LUẬT TRONG NĂM (HEATMAP BREAKDOWN)",
                       _f(font_size=10.0, bold=True, align="left", indent=1, bg_color=t.primary, font_color=t.on_primary,
                          top=1, top_color=t.line, left=1, left_color=t.line, right=1, right_color=t.line))
    ws_ann.merge_range(33, 15, 33, 17, "MÀU", _f(font_size=8.4, bold=True, align="center", bg_color=t.soft, font_color=t.ink, left=1, left_color=t.line, bottom=1, bottom_color=t.line))
    ws_ann.merge_range(33, 18, 33, 32, "CẤP ĐỘ HOÀN THÀNH NGÀY", _f(font_size=8.4, bold=True, align="left", indent=1, bg_color=t.soft, font_color=t.ink, bottom=1, bottom_color=t.line))
    ws_ann.merge_range(33, 33, 33, 39, "SỐ NGÀY", _f(font_size=8.4, bold=True, align="center", bg_color=t.soft, font_color=t.ink, bottom=1, bottom_color=t.line))
    ws_ann.merge_range(33, 40, 33, 46, "TỈ TRỌNG", _f(font_size=8.4, bold=True, align="center", bg_color=t.soft, font_color=t.ink, right=1, right_color=t.line, bottom=1, bottom_color=t.line))

    tier_defs = [
        (ramp[4], "Cấp 4 • Hoàn hảo (90% – 100%)",  '=COUNTIF($Q$18:$AU$29,">=0.9")'),
        (ramp[3], "Cấp 3 • Bứt phá (65% – 89%)",    '=COUNTIFS($Q$18:$AU$29,">=0.65",$Q$18:$AU$29,"<0.9")'),
        (ramp[2], "Cấp 2 • Ổn định (35% – 64%)",    '=COUNTIFS($Q$18:$AU$29,">=0.35",$Q$18:$AU$29,"<0.65")'),
        (ramp[1], "Cấp 1 • Khởi động (1% – 34%)",   '=COUNTIFS($Q$18:$AU$29,">0",$Q$18:$AU$29,"<0.35")'),
        (ramp[0], "Cấp 0 • Chưa ghi nhận (0%)",     '=COUNTIF($Q$18:$AU$29,0)'),
    ]
    for ti, (sw_hex, t_lbl, cnt_f) in enumerate(tier_defs):
        rr = 34 + ti  # Rows 35..39 (0-based 34..38)
        bg = t.card if ti % 2 == 0 else t.page
        ws_ann.merge_range(rr, 15, rr, 17, "", wb.add_format({
            "bg_color": sw_hex, "top": 2, "top_color": bg, "bottom": 2, "bottom_color": bg,
            "left": 1, "left_color": t.line, "right": 2, "right_color": bg,
        }))
        ws_ann.merge_range(rr, 18, rr, 32, t_lbl, _f(font_size=9.4, bold=(ti == 0), align="left", indent=1, bg_color=bg, bottom=1, bottom_color=t.line))
        ws_ann.merge_range(rr, 33, rr, 39, cnt_f, _f(font_size=10.0, bold=True, align="center", num_format='0" ngày"', bg_color=bg, font_color=t.primary_dark, bottom=1, bottom_color=t.line))
        cnt_cell = f"$AH${rr + 1}"
        ws_ann.merge_range(rr, 40, rr, 46, f"=IFERROR({cnt_cell}/COUNT($Q$18:$AU$29),0)",
                           _f(font_size=9.5, bold=True, align="center", num_format="0.0%", bg_color=bg, font_color=t.ink, right=1, right_color=t.line, bottom=1, bottom_color=t.line))

    # Bottom motivational highlight note inside P40:AU42 (rows 39..41)
    ws_ann.merge_range(
        39, 15, 41, 46,
        f'="{tk.emoji}  Tổng kết năm "&$B$3&": Bạn đã duy trì "&COUNTIF($Q$18:$AU$29,">0")&" ngày hành động và "&COUNTIF($Q$18:$AU$29,">=0.9")&" ngày kỷ luật xuất sắc ≥ 90%!"',
        _f(font_size=10.2, bold=True, align="center", text_wrap=True, bg_color=t.soft, font_color=t.primary_dark,
           top=1, top_color=t.line, bottom=1, bottom_color=t.line, left=1, left_color=t.line, right=1, right_color=t.line),
    )

    ws_ann.set_zoom(64)
    ws_ann.ignore_errors({"number_stored_as_text": "A1:AZ60", "formula_differs": "A1:AZ60"})


# =========================================================================== #
#  3. BASE XLSXWRITER BUILDER (Pro Stage, Offline Stage, Google Sheets Final)
# =========================================================================== #
def _add_v6_assets_sheet(wb, styles: Styles, tk: AnimalV6Token, gsheets: bool):
    t = styles.t
    ws = wb.add_worksheet(ASSETS_SHEET)
    ws.hide_gridlines(2)
    ws.set_column(0, 0, 28)
    ws.set_column(1, 1, 14)
    ws.set_column(2, 2, 62)
    hdr = wb.add_format({"font_name": "Segoe UI", "font_size": 10, "bold": True,
                         "bg_color": t.primary, "font_color": t.on_primary, "align": "center", "valign": "vcenter"})
    lab = wb.add_format({"font_name": "Segoe UI", "font_size": 9.5, "bold": True,
                         "bg_color": t.soft, "font_color": t.ink, "align": "center", "valign": "vcenter"})
    slot = wb.add_format({"bg_color": t.card, "align": "center", "valign": "vcenter"})
    tip = wb.add_format({"font_name": "Segoe UI", "font_size": 9, "font_color": t.muted,
                         "bg_color": t.page, "valign": "vcenter", "text_wrap": True})
    ws.set_row(0, 26)
    ws.write(0, 0, "STAGE", hdr)
    ws.write(0, 1, "SPRITE (B2:B7)", hdr)
    ws.write(0, 2, "CUTE ANIMALS v6.0 NEXT-GEN UI ASSETS", hdr)

    st_lbls = t.stage_names or ["Khởi điểm", "Bước đầu", "Vào nhịp", "Ổn định", "Bứt phá", "Tối thượng ✨"]
    for i in range(6):
        r = 1 + i
        ws.set_row(r, 68)
        ws.write(r, 0, f"Stage {i} ({st_lbls[i]})", lab)
        if gsheets:
            url = f"{t.img_base}stage_{i}.png"
            ws.write_formula(r, 1, f'=IMAGE("{url}",1)', slot)
            ws.write(r, 2, url, tip)
        else:
            ws.write_blank(r, 1, None, slot)
            ws.write(r, 2, f"800x800 RGBA Sprite Stage {i} ({st_lbls[i]})", tip)

    ws.set_row(7, 28)
    ws.write(7, 0, "(Ô trống ngoài tháng)", lab)
    ws.write(7, 1, "", slot)
    ws.write(7, 2, "GIỮ NGUYÊN Ô TRẮNG B8 — dùng để ẩn ngày ngoài tháng", tip)

    if gsheets:
        ban_url = f"{REPO_RAW}animals_121_130/{tk.folder}/banner_hd.png"
        ws.set_row(8, 56)
        ws.write(8, 0, "Banner HD (v6.0)", lab)
        ws.write_formula(8, 1, f'=IMAGE("{ban_url}",1)', slot)
        ws.write(8, 2, ban_url, tip)
        ws.hide()
    return ws


def build_base_v6(tk: AnimalV6Token, edition: str) -> dict:
    """Build base workbook via xlsxwriter for `pro_xlsm`, `offline`, or `gsheets`."""
    theme = _make_v6_theme(tk)
    habits = _v6_habits(tk)
    universal = edition in ("pro_xlsm", "offline")
    gsheets = (edition == "gsheets")
    pro_mode = (edition == "pro_xlsm")

    if gsheets:
        GS_OUT_DIR.mkdir(parents=True, exist_ok=True)
        out_path = GS_OUT_DIR / f"{tk.stem}.xlsx"
    else:
        stage_dir = BUILD_TMP / "v6_animals" / edition
        stage_dir.mkdir(parents=True, exist_ok=True)
        out_path = stage_dir / f"{tk.stem}_base.xlsx"

    wb = xlsxwriter.Workbook(str(out_path))
    styles = Styles(wb, theme, gsheets=gsheets)

    ws_calc = init_calc_sheet(wb, active_year=2026, last_loaded_key="2026-10", last_goal_year=2026, theme=theme)
    # Write v6.0 Motion Engine config into _Calc!BA27:BA31
    ws_calc.write(26, CALC_FX_VAL_COL, tk.fx_mode)
    ws_calc.write(27, CALC_FX_VAL_COL, tk.theme_icon.upper())
    ws_calc.write(28, CALC_FX_VAL_COL, tk.fx_toast_perfect)
    ws_calc.write(29, CALC_FX_VAL_COL, tk.fx_toast_demo)
    ws_calc.write(30, CALC_FX_LBL_COL, "CFG_ZEN_ACTIVE")
    ws_calc.write_boolean(30, CALC_FX_VAL_COL, False)

    extra_tabs = [
        (DAILY_TASKS_SHEET, "Quản lý công việc lẻ phát sinh theo từng ngày (Date Picker + Priority + 60 FPS FX)."),
        (YEARLY_GOALS_SHEET, "Lập Mục tiêu năm & bẻ nhỏ thành Thói quen Tháng → Tuần → Ngày."),
        (ANNUAL_SHEET, "Tổng kết 12 tháng, Bản đồ nhiệt kỷ luật 365 ngày (GitHub Heatmap) & 8 Huy hiệu!"),
    ]
    g_info = build_v6_guide(wb, styles, tk, tk.tracker_tab, extra_tabs, edition=edition)

    # Monthly Tracker
    ws_tr = wb.add_worksheet(tk.tracker_tab)
    cv_tr = Canvas(wb, ws_tr, styles, tk.tracker_tab, universal=universal, gsheets=gsheets)
    spec = TrackerSpec(
        sheet=tk.tracker_tab,
        habits=habits,
        month="October",
        year=2026,
        seed=tk.num * 17,
        label_tag=tk.label_tag,
        garden_label=tk.garden_label,
        grown_label=tk.grown_label,
        name_width=41.5,
        universal=universal,
        gsheets=gsheets,
        pro_mode=pro_mode,
        sample_mode="oct",
        calc_slot=0,
    )
    tr = build_tracker(wb, styles, cv_tr, spec, ws_calc=ws_calc)
    # Add clean Weekly Quick Summary block below Total Row (`B39:AM43`)
    add_cactus_weekly_strip(wb, cv_tr, tr)
    # Reserve Row 1 height for Top Pill Navigation Bar on Pro (38pt), clean 14pt margin on Offline/Cloud!
    cv_tr.row(0, 38 if pro_mode else 14)
    cv_tr.flush()

    # Daily One-Off Tasks
    dt_info = build_daily_tasks_sheet(wb, styles, ws_calc, universal=universal, gsheets=gsheets, pro_mode=pro_mode)
    # Yearly Goals & Habits
    yg_info = build_yearly_goals_v21(wb, styles, ws_calc, year=2026, universal=universal, gsheets=gsheets, pro_mode=pro_mode)
    # Annual Achievements + 365-Day GitHub Heatmap Executive Dashboard!
    ann_info = build_annual_achievements_sheet(
        wb, styles, ws_calc, mode=("pro_xlsm" if pro_mode else "offline_12m"),
        pro_tr=tr, year=2026, universal=universal, gsheets=gsheets,
    )
    ws_ann = wb.get_worksheet_by_name(ANNUAL_SHEET)
    append_v6_annual_heatmap_dashboard(wb, ws_ann, styles, tk, tk.tracker_tab, tr)

    # Seed 5 vibrant months (Jun..Oct 2026) in `_Database` so 365-Day Heatmap is immediately rich!
    seed_months = [
        (2026, 6, _seed_v6_multi_month_grid(tk.num * 17, habits, 6)),
        (2026, 7, _seed_v6_multi_month_grid(tk.num * 17, habits, 7)),
        (2026, 8, _seed_v6_multi_month_grid(tk.num * 17, habits, 8)),
        (2026, 9, _seed_v6_multi_month_grid(tk.num * 17, habits, 9)),
        (2026, 10, tr.ticks_2d),
    ]
    build_database_sheet(wb, styles, habits, seed_months, seed_goal_year=2026)
    if not pro_mode:
        build_year_history_sheet(wb, styles)
    _add_v6_assets_sheet(wb, styles, tk, gsheets=gsheets)

    ws_calc.hide()
    wb.close()

    # Collect dynamic animations manifest (for Pro Native Sprite Stacks & Offline Linked Pictures!)
    dyn_anims = []
    if universal:
        for k in range(1, 32):
            c = day_col(k)
            st_ref = f"{qs(CALC_SHEET)}!{acell(tr.stage_row, k)}"
            dyn_anims.append({
                "name": f"Anim_Day{k:02d}",
                "refers_to": f"=INDEX({ASSETS_SHEET}!{theme.assets_range},{st_ref})",
                "sheet": tk.tracker_tab, "r1": 8, "c1": c, "r2": 8, "c2": c,
                "align_bottom": True,
            })
        r1, c1, r2, c2 = tr.hero_icon_box
        dyn_anims.append({
            "name": "Anim_MonthlyHero",
            "refers_to": f"=INDEX({ASSETS_SHEET}!{theme.assets_range},{tr.hero_stage_cell})",
            "sheet": tk.tracker_tab, "r1": r1, "c1": c1, "r2": r2, "c2": c2,
            "align_bottom": False,
        })
        dyn_anims.extend(dt_info["dyn_anims"])
        dyn_anims.extend(yg_info["dyn_anims"])
        dyn_anims.extend(ann_info["dyn_anims"])

    return {
        "edition": edition,
        "tk": tk,
        "theme": theme,
        "stem": tk.stem,
        "slug": tk.slug,
        "tracker_sheet": tk.tracker_tab,
        "base_path": str(out_path),
        "num_stages": 6,
        "dyn_anims": dyn_anims,
        "static_pics": g_info["linked_pictures"],
        "guide_last_row": g_info["guide_last_row"],
        "sec5_row": g_info["sec5_row"],
        "tracker_unlock_ranges": cv_tr.unlock_ranges,
        "theme_primary": theme.primary,
        "theme_primary_dark": theme.primary_dark,
        "theme_soft": theme.soft,
        "theme_ink": theme.ink,
        "theme_on_primary": theme.on_primary,
    }


# =========================================================================== #
#  4. EXCEL COM APP-GRADE UI ENHANCER (Top Pill Nav + Shadows + Smooth Charts)
# =========================================================================== #
def _apply_soft_shadow(shp, blur: float = 8.0, offset_y: float = 2.0, transparency: float = 0.76):
    try:
        sh = shp.Shadow
        sh.Type = 21  # msoShadow21 (drop shadow)
        sh.Visible = -1
        sh.Blur = blur
        sh.OffsetX = 0.0
        sh.OffsetY = offset_y
        sh.Transparency = transparency
    except Exception:
        pass


def _com_card_border(rng_obj, border_bgr: int, top_accent_bgr: int | None = None):
    """Subtle App-Grade 1px card border + refined accent top hairline (zero heavy clunky borders!)."""
    for edge in (XL_EDGE_LEFT, XL_EDGE_TOP, XL_EDGE_BOTTOM, XL_EDGE_RIGHT):
        b = rng_obj.Borders(edge)
        b.LineStyle = XL_CONTINUOUS
        if edge == XL_EDGE_TOP and top_accent_bgr is not None:
            b.Weight = XL_MEDIUM
            b.Color = top_accent_bgr
        else:
            b.Weight = XL_THIN
            b.Color = border_bgr


def _place_fitted_pic(ws, img_path: Path, name: str, rng_obj, ratio: float, pad: float = 2.0):
    try:
        ws.Shapes(name).Delete()
    except Exception:
        pass
    max_w = max(20.0, float(rng_obj.Width) - 2.0 * pad)
    max_h = max(12.0, float(rng_obj.Height) - 2.0 * pad)
    if max_w / max_h >= ratio:
        ph = max_h
        pw = ph * ratio
    else:
        pw = max_w
        ph = pw / ratio
    pl = float(rng_obj.Left) + (float(rng_obj.Width) - pw) / 2.0
    pt = float(rng_obj.Top) + (float(rng_obj.Height) - ph) / 2.0
    shp = ws.Shapes.AddPicture(
        Filename=str(img_path.resolve()), LinkToFile=False, SaveWithDocument=True,
        Left=pl, Top=pt, Width=pw, Height=ph,
    )
    shp.Name = name
    shp.Placement = 1
    shp.LockAspectRatio = -1
    shp.Line.Visible = 0
    return shp


def _place_lucide_icon(ws, tk: AnimalV6Token, icon_name: str, variant: str,
                       shp_name: str, left: float, top: float, size: float = 13.0,
                       on_action: str | None = None):
    p = (ICONS_DIR / tk.folder / f"{icon_name}_{variant}.png").resolve()
    if not p.exists():
        return None
    try:
        ws.Shapes(shp_name).Delete()
    except Exception:
        pass
    shp = ws.Shapes.AddPicture(
        Filename=str(p), LinkToFile=False, SaveWithDocument=True,
        Left=left, Top=top, Width=size, Height=size,
    )
    shp.Name = shp_name
    shp.LockAspectRatio = -1
    shp.Line.Visible = 0
    shp.Placement = 1
    if on_action:
        shp.OnAction = on_action
    return shp


def mount_top_pill_nav_bar(wb, tk: AnimalV6Token, theme: AnimalV6Theme, tracker_sheet: str):
    """Mount sleek floating Top App Pill Navigation Bar + `App Mode (Zen)` toggle in Row 1 (38pt)
    across all 5 visible tabs of Pro `.xlsm` with 3x (96x96) Lucide PNG icons!"""
    nav_specs = [
        (GUIDE_SHEET,       "book-open",      "    Hướng Dẫn",     "NavGoGuide",   98.0),
        (tracker_sheet,     "calendar",       "    Monthly",       "NavGoTracker", 94.0),
        (DAILY_TASKS_SHEET, "check-circle-2", "    Việc Ngày",     "NavGoDaily",   98.0),
        (YEARLY_GOALS_SHEET,"target",         "    Mục Tiêu",      "NavGoGoals",   94.0),
        (ANNUAL_SHEET,      "trophy",         "    365 Heatmap",   "NavGoAnnual", 112.0),
    ]
    zen_w = 120.0
    gap = 5.0
    pad_x = 8.0
    dock_w = sum(s[4] for s in nav_specs) + zen_w + gap * 5 + 8.0 + pad_x * 2  # ~657pt (fits inside ALL 5 tabs!)
    dock_h = 29.0
    dock_top = 4.5

    bgr_card = _hex_to_bgr(tk.card_bg)
    bgr_elev = _hex_to_bgr(tk.card_elevated)
    bgr_brd = _hex_to_bgr(tk.border_subtle)
    bgr_pri = _hex_to_bgr(tk.accent_primary)
    bgr_dk = _hex_to_bgr(tk.accent_dark if not tk.is_dark else "#F4CE6A")
    bgr_onp = _hex_to_bgr(tk.on_accent)
    bgr_ink = _hex_to_bgr(tk.text_primary)
    bgr_sft = _hex_to_bgr(tk.accent_soft)

    for active_idx, (target_sheet, _, _, _, _) in enumerate(nav_specs):
        ws = wb.Worksheets(target_sheet)
        ws.Rows(1).RowHeight = 38.0
        dock_left = float(ws.Range("B1").Left)

        # 1. Floating Glassmorphic Dock Strip with Soft Drop Shadow
        dock = ws.Shapes.AddShape(5, dock_left, dock_top, dock_w, dock_h)
        dock.Name = "NAV_DOCK_BG"
        try:
            dock.Adjustments[1] = 0.48
        except Exception:
            pass
        dock.Fill.Solid()
        dock.Fill.ForeColor.RGB = bgr_card
        dock.Line.Visible = -1
        dock.Line.ForeColor.RGB = bgr_brd
        dock.Line.Weight = 0.9
        _apply_soft_shadow(dock, blur=9.0, offset_y=2.0, transparency=0.78)
        dock.Placement = 1

        # 2. 5 Navigation Pill Buttons + Lucide PNG Icons
        cur_x = dock_left + pad_x
        btn_h = 21.5
        btn_t = dock_top + (dock_h - btn_h) / 2.0
        for idx, (_, ic_name, lbl, macro, bw) in enumerate(nav_specs):
            is_act = (idx == active_idx)
            btn = ws.Shapes.AddShape(5, cur_x, btn_t, bw, btn_h)
            btn.Name = f"NAV_TAB_{idx}"
            try:
                btn.Adjustments[1] = 0.45
            except Exception:
                pass
            btn.Fill.Solid()
            btn.Fill.ForeColor.RGB = bgr_pri if is_act else bgr_elev
            btn.Line.Visible = -1
            btn.Line.ForeColor.RGB = bgr_pri if is_act else bgr_brd
            btn.Line.Weight = 0.75
            tf2 = btn.TextFrame2
            tf2.WordWrap = 0
            tf2.VerticalAnchor = 3
            tf2.MarginLeft = 8
            tf2.MarginRight = 4
            tf2.MarginTop = 1
            tf2.MarginBottom = 1
            tr = tf2.TextRange
            tr.Text = lbl
            tr.ParagraphFormat.Alignment = 1  # msoAlignLeft
            tr.Font.Name = "Segoe UI"
            tr.Font.Size = 8.2
            tr.Font.Bold = -1 if is_act else 0
            tr.Font.Fill.ForeColor.RGB = bgr_onp if is_act else bgr_ink
            btn.OnAction = macro
            btn.Placement = 1
            if is_act:
                _apply_soft_shadow(btn, blur=6.0, offset_y=1.5, transparency=0.72)

            _place_lucide_icon(
                ws, tk, ic_name, ("on_accent" if is_act else "accent"),
                f"NAV_ICON_{idx}", cur_x + 7.0, btn_t + (btn_h - 11.5) / 2.0,
                size=11.5, on_action=macro,
            )
            cur_x += bw + gap

        # 3. Right-side `App Mode (Zen)` Pill Button + Lucide `maximize-2` icon
        cur_x += 8.0
        zen = ws.Shapes.AddShape(5, cur_x, btn_t, zen_w, btn_h)
        zen.Name = "BTN_ZEN_MODE"
        try:
            zen.Adjustments[1] = 0.45
        except Exception:
            pass
        zen.Fill.Solid()
        zen.Fill.ForeColor.RGB = bgr_sft
        zen.Line.Visible = -1
        zen.Line.ForeColor.RGB = bgr_pri
        zen.Line.Weight = 0.85
        tf2 = zen.TextFrame2
        tf2.WordWrap = 0
        tf2.VerticalAnchor = 3
        tf2.MarginLeft = 9
        tf2.MarginRight = 4
        tr = tf2.TextRange
        tr.Text = "   App Mode (Zen)"
        tr.ParagraphFormat.Alignment = 1
        tr.Font.Name = "Segoe UI"
        tr.Font.Size = 8.0
        tr.Font.Bold = -1
        tr.Font.Fill.ForeColor.RGB = bgr_dk
        zen.OnAction = "ToggleZenAppMode"
        zen.Placement = 1
        _place_lucide_icon(
            ws, tk, "maximize-2", ("accent" if not tk.is_dark else "ink"),
            "NAV_ICON_ZEN", cur_x + 7.5, btn_t + (btn_h - 11.0) / 2.0,
            size=11.0, on_action="ToggleZenAppMode",
        )


def upgrade_v6_charts_and_icons(wb, tk: AnimalV6Token, theme: AnimalV6Theme, tracker_sheet: str, is_pro: bool):
    """Upgrade charts to Next-Gen Smooth Area/Line (`Smooth=True`, no gray border, pastel gradient,
    Dark Cozy legible styling) & embed crisp Lucide card icons across key floating KPI headers."""
    bgr_card = _hex_to_bgr(tk.card_bg)
    bgr_pri = _hex_to_bgr(tk.accent_primary)
    bgr_sec = _hex_to_bgr(tk.accent_secondary)
    bgr_ink = _hex_to_bgr(tk.text_primary)
    bgr_mut = _hex_to_bgr(tk.text_muted)
    bgr_brd = _hex_to_bgr(tk.border_subtle)

    for sname in (tracker_sheet, ANNUAL_SHEET):
        ws = wb.Worksheets(sname)
        for co in ws.ChartObjects():
            ch = co.Chart
            try:
                # 1. Donut charts (ChartType -4120 = xlDoughnut): KEEP TRANSPARENT so center % text shines cleanly!
                if int(ch.ChartType) == -4120:
                    ch.ChartArea.Format.Line.Visible = 0
                    ch.ChartArea.Format.Fill.Visible = 0
                    try:
                        ch.PlotArea.Format.Line.Visible = 0
                        ch.PlotArea.Format.Fill.Visible = 0
                    except Exception:
                        pass
                    continue

                # 2. Remove clunky gray outer border & apply soft card fill on Area/Line charts
                ch.ChartArea.Format.Line.Visible = 0
                ch.ChartArea.Format.Fill.Solid()
                ch.ChartArea.Format.Fill.ForeColor.RGB = bgr_card
                try:
                    ch.PlotArea.Format.Line.Visible = 0
                    ch.PlotArea.Format.Fill.Solid()
                    ch.PlotArea.Format.Fill.ForeColor.RGB = bgr_card
                except Exception:
                    pass

                # 3. Title & Axis contrast (essential for Dark Cozy Mode #127!)
                if ch.HasTitle:
                    ch.ChartTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = bgr_ink
                    ch.ChartTitle.Format.TextFrame2.TextRange.Font.Name = "Segoe UI"
                for ax_id in (1, 2):
                    try:
                        ax = ch.Axes(ax_id)
                        ax.TickLabels.Font.Color = bgr_mut
                        ax.TickLabels.Font.Name = "Segoe UI"
                        if ax_id == 2:
                            ax.HasMajorGridlines = True
                            ax.MajorGridlines.Format.Line.ForeColor.RGB = bgr_brd
                            ax.MajorGridlines.Format.Line.Transparency = 0.65
                            ax.MajorGridlines.Format.Line.Weight = 0.5
                            ax.Format.Line.Visible = 0
                        else:
                            ax.Format.Line.ForeColor.RGB = bgr_brd
                            ax.Format.Line.Transparency = 0.45
                    except Exception:
                        pass

                # 4. Smooth Area/Line series upgrade (`Smooth = True` + soft gradient fill!)
                for si in range(1, ch.SeriesCollection().Count + 1):
                    ser = ch.SeriesCollection(si)
                    st = int(ser.ChartType)
                    # Line charts (4, 65) -> Smooth curve!
                    if st in (4, 65):
                        ser.Smooth = True
                        ser.Format.Line.Weight = 2.25
                        ser.Format.Line.ForeColor.RGB = _hex_to_bgr("#F4CE6A" if tk.is_dark else tk.accent_primary)
                    # Area charts (1) -> Subtle 2-stop vertical pastel gradient!
                    elif st == 1:
                        ser.Format.Line.Visible = 0
                        ser.Format.Fill.TwoColorGradient(1, 1)  # msoGradientHorizontal, variant 1
                        ser.Format.Fill.ForeColor.RGB = bgr_pri
                        ser.Format.Fill.BackColor.RGB = bgr_card
                        ser.Format.Fill.Transparency = 0.62 if not tk.is_dark else 0.55
            except Exception:
                pass

    # Embed subtle 3x Lucide card header icons (strictly in empty left corner padding, ZERO text collision!)
    ws_tr = wb.Worksheets(tracker_sheet)
    ai2 = ws_tr.Range("AI2")
    _place_lucide_icon(ws_tr, tk, "sparkles", "accent", "UI_ICON_TR_PROG",
                       float(ai2.Left) + 5.0, float(ai2.Top) + (float(ai2.Height) - 11.0) / 2.0, size=11.0)
    b39 = ws_tr.Range("B39")
    _place_lucide_icon(ws_tr, tk, "bar-chart-3", "on_accent", "UI_ICON_TR_QUICK",
                       float(b39.Left) + float(b39.Width) - 18.0,
                       float(b39.Top) + (float(b39.Height) - 12.0) / 2.0, size=12.0)

    ws_ann = wb.Worksheets(ANNUAL_SHEET)
    p16 = ws_ann.Range("P16")
    _place_lucide_icon(ws_ann, tk, "bar-chart-3", "on_accent", "UI_ICON_ANN_HM",
                       float(p16.Left) + 5.0, float(p16.Top) + (float(p16.Height) - 12.0) / 2.0, size=12.0)
    if is_pro:
        # Sleek Annual FX button tucked cleanly on right end of Right Header (`AL2:AU3`)
        r_btn = ws_ann.Range("AL2:AU3")
        bw = min(142.0, max(118.0, float(r_btn.Width) - 8.0))
        bh = 23.0
        bl = float(r_btn.Left) + float(r_btn.Width) - bw - 8.0
        bt = float(r_btn.Top) + (float(r_btn.Height) - bh) / 2.0
        shp = com_enh._add_pill_button(
            ws_ann, "BTN_ANNUAL_FX", "   Hiệu Ứng Thành Tựu",
            bl, bt, bw, bh,
            _hex_to_bgr(tk.card_bg), _hex_to_bgr(tk.accent_secondary),
            _hex_to_bgr(theme.primary_dark), "BtnAnnualMilestoneFX", font_size=8.0,
        )
        _apply_soft_shadow(shp, blur=6.0, offset_y=1.5, transparency=0.72)
        _place_lucide_icon(ws_ann, tk, "sparkles", "accent", "UI_ICON_ANN_FX",
                           bl + 7.0, bt + (bh - 11.5) / 2.0, size=11.5, on_action="BtnAnnualMilestoneFX")


def apply_v6_floating_wallpaper_and_strips(wb, tk: AnimalV6Token, meta: dict):
    """Apply 1920x1080 Blurred HD Wallpaper, `xlNone` Floating Card gutters, subtle 1px card frames,
    minimalist `v6.0` Banner HD (`1800x340`), and illustrated Bottom Strips (`1800x110`)."""
    adir = ASSETS_121_DIR / tk.folder
    bg_p = (adir / "wallpaper_blur_bg.png").resolve()
    ban_p = (adir / "banner_hd.png").resolve()
    strip_p = (adir / "bottom_strip.png").resolve()

    bgr_brd = _hex_to_bgr(tk.border_subtle)
    bgr_pri = _hex_to_bgr(tk.accent_primary)
    bgr_sec = _hex_to_bgr(tk.accent_secondary)

    tracker_sheet = meta["tracker_sheet"]
    guide_last_r = int(meta["guide_last_row"])

    for ws in wb.Worksheets:
        if ws.Name in HIDDEN_SHEETS:
            continue
        ws.DisplayPageBreaks = False
        ws.SetBackgroundPicture(str(bg_p))

        sname = ws.Name
        if sname == GUIDE_SHEET:
            ws.Range("A1:A52").Interior.ColorIndex = XL_NONE
            ws.Range("A1:P1").Interior.ColorIndex = XL_NONE
            ws.Range("H1:P52").Interior.ColorIndex = XL_NONE
            for sep_r in (6, 12, 17):
                if ws.Cells(sep_r, 2).Value is None and not ws.Cells(sep_r, 2).MergeCells:
                    ws.Range(f"B{sep_r}:G{sep_r}").Interior.ColorIndex = XL_NONE
            # Mount crisp 1800x340 Banner HD inside B5:G5 (exact 5.294:1, 0% stretch!)
            rng_b = ws.Range("B5:G5")
            _com_card_border(rng_b, bgr_brd, top_accent_bgr=bgr_pri)
            _place_fitted_pic(ws, ban_p, "BANNER_HD_GUIDE", rng_b, ratio=1800.0 / 340.0, pad=2.0)

            _com_card_border(ws.Range("B2:G4"), bgr_brd, top_accent_bgr=bgr_pri)
            # Mount illustrated Bottom Strip cleanly below credit line
            gap_r = guide_last_r + 1
            strip_r = guide_last_r + 2
            ws.Rows(gap_r).RowHeight = 10.0
            ws.Rows(strip_r).RowHeight = 42.0
            ws.Range(f"A{gap_r}:P{strip_r + 10}").Interior.ColorIndex = XL_NONE
            _place_fitted_pic(ws, strip_p, "BOTTOM_STRIP_GD", ws.Range(f"B{strip_r}:G{strip_r}"),
                              ratio=1800.0 / 110.0, pad=2.0)

        elif sname == DAILY_TASKS_SHEET:
            ws.Range("A1:A50").Interior.ColorIndex = XL_NONE
            ws.Range("A1:R1").Interior.ColorIndex = XL_NONE
            ws.Range("G1:G50").Interior.ColorIndex = XL_NONE
            ws.Range("I1:R50").Interior.ColorIndex = XL_NONE
            ws.Range("A36:R50").Interior.ColorIndex = XL_NONE
            for sep_r in (3, 7, 29):
                if ws.Cells(sep_r, 2).Value is None and not ws.Cells(sep_r, 2).MergeCells:
                    ws.Range(f"B{sep_r}:F{sep_r}").Interior.ColorIndex = XL_NONE
            _com_card_border(ws.Range("B8:F28"), bgr_brd, top_accent_bgr=bgr_pri)

        elif sname == YEARLY_GOALS_SHEET:
            ws.Range("A1:A45").Interior.ColorIndex = XL_NONE
            ws.Range("A1:R1").Interior.ColorIndex = XL_NONE
            ws.Range("G1:G45").Interior.ColorIndex = XL_NONE
            ws.Range("J1:R45").Interior.ColorIndex = XL_NONE
            ws.Range("A27:R45").Interior.ColorIndex = XL_NONE
            _com_card_border(ws.Range("B4:F25"), bgr_brd, top_accent_bgr=bgr_pri)

        elif sname == ANNUAL_SHEET:
            ws.Range("A1:A55").Interior.ColorIndex = XL_NONE
            ws.Range("A1:BB1").Interior.ColorIndex = XL_NONE
            ws.Range("O1:O55").Interior.ColorIndex = XL_NONE
            ws.Range("AV1:BB55").Interior.ColorIndex = XL_NONE
            ws.Range("A43:BB55").Interior.ColorIndex = XL_NONE
            # Transparent gutters between right-column floating cards (P2:AU4 | P6:AU11 | P16:AU31 | P33:AU42)
            ws.Range("B5:N5").Interior.ColorIndex = XL_NONE
            ws.Range("P5:AU5").Interior.ColorIndex = XL_NONE
            ws.Range("B12:N12").Interior.ColorIndex = XL_NONE
            ws.Range("P12:AU15").Interior.ColorIndex = XL_NONE
            ws.Range("B21:N21").Interior.ColorIndex = XL_NONE
            ws.Range("B32:N32").Interior.ColorIndex = XL_NONE
            ws.Range("P32:AU32").Interior.ColorIndex = XL_NONE
            # Refined floating card frames
            _com_card_border(ws.Range("B13:N20"), bgr_brd, top_accent_bgr=bgr_pri)
            _com_card_border(ws.Range("B33:N42"), bgr_brd, top_accent_bgr=bgr_pri)
            _com_card_border(ws.Range("P2:AU4"), bgr_brd, top_accent_bgr=bgr_pri)
            _com_card_border(ws.Range("P6:AU11"), bgr_brd, top_accent_bgr=bgr_sec)
            _com_card_border(ws.Range("P16:AU31"), bgr_brd, top_accent_bgr=bgr_pri)
            _com_card_border(ws.Range("P33:AU42"), bgr_brd, top_accent_bgr=bgr_sec)

        elif sname == tracker_sheet:
            ws.Range("A1:A62").Interior.ColorIndex = XL_NONE
            ws.Range("A1:AX1").Interior.ColorIndex = XL_NONE
            ws.Range("B8:AM8").Interior.ColorIndex = XL_NONE
            ws.Range("B13:AM13").Interior.ColorIndex = XL_NONE
            ws.Range("B38:AM38").Interior.ColorIndex = XL_NONE
            ws.Range("AH1:AH62").Interior.ColorIndex = XL_NONE
            ws.Range("AN1:AX62").Interior.ColorIndex = XL_NONE
            ws.Range("A44:AX62").Interior.ColorIndex = XL_NONE

            _com_card_border(ws.Range("B2:AG7"), bgr_brd, top_accent_bgr=bgr_pri)
            _com_card_border(ws.Range("AI2:AM7"), bgr_brd, top_accent_bgr=bgr_sec)
            _com_card_border(ws.Range("B9:AG12"), bgr_brd)
            _com_card_border(ws.Range("AI9:AM12"), bgr_brd, top_accent_bgr=bgr_sec)
            _com_card_border(ws.Range("B14:AG37"), bgr_brd, top_accent_bgr=bgr_pri)
            _com_card_border(ws.Range("AI14:AM37"), bgr_brd, top_accent_bgr=bgr_sec)
            _com_card_border(ws.Range("B39:AG43"), bgr_brd)
            _com_card_border(ws.Range("AI39:AM43"), bgr_brd, top_accent_bgr=bgr_sec)

            ws.Rows(44).RowHeight = 10.0
            ws.Rows(45).RowHeight = 44.0
            ws.Range("B45:AM45").Interior.ColorIndex = XL_NONE
            _place_fitted_pic(ws, strip_p, "BOTTOM_STRIP_TR", ws.Range("B45:AM45"),
                              ratio=1800.0 / 110.0, pad=2.0)


def _embed_v6_fluent_fx_pool(wb, tk: AnimalV6Token, tracker_sheet: str):
    """Embed 4 hidden Microsoft Fluent UI Emoji 3D PNGs (`FXSRC_1..4`) on all 5 visible sheets."""
    sheet_names = [tracker_sheet, DAILY_TASKS_SHEET, YEARLY_GOALS_SHEET, ANNUAL_SHEET, GUIDE_SHEET]
    for s_name in sheet_names:
        ws = wb.Worksheets(s_name)
        for idx, fx_key in enumerate(tk.fx_sprites[:4], start=1):
            p = (FLUENT_DIR / f"{fx_key}.png").resolve()
            if not p.exists():
                continue
            shp_name = f"FXSRC_{idx}"
            try:
                ws.Shapes(shp_name).Delete()
            except Exception:
                pass
            shp = ws.Shapes.AddPicture(
                Filename=str(p), LinkToFile=False, SaveWithDocument=True,
                Left=2.0, Top=2.0, Width=26.0, Height=26.0,
            )
            shp.Name = shp_name
            shp.LockAspectRatio = -1
            shp.Line.Visible = 0
            shp.Visible = 0


def _deduplicate_v6_media(xlsx_or_xlsm: Path, tk: AnimalV6Token) -> tuple[int, int]:
    """Sprite-aware + SHA-256 OOXML media deduplication preserving wallpapers, banners, strips,
    Lucide icons & Fluent 3D sprites while deduplicating all repeated `stage_0..5` copies!"""
    sdir = ASSETS_121_DIR / tk.folder / "sprites"
    stage_bytes = [(sdir / f"stage_{k}.png").read_bytes() for k in range(6)]

    with zipfile.ZipFile(xlsx_or_xlsm, "r") as zin:
        infos = zin.infolist()
        blobs = {info.filename: zin.read(info.filename) for info in infos}

    raw_media = [n for n in blobs if n.startswith("xl/media/")]
    rels_rid_to_stage: dict[str, dict[str, int]] = {}
    for fname, data in blobs.items():
        if not (fname.startswith("xl/drawings/drawing") and fname.endswith(".xml")):
            continue
        rels_name = f"xl/drawings/_rels/{os.path.basename(fname)}.rels"
        rid_map: dict[str, int] = {}
        try:
            root = ET.fromstring(data)
            for pic in root.iter():
                if not pic.tag.endswith("}pic"):
                    continue
                shp_name, rid = "", ""
                for elem in pic.iter():
                    if elem.tag.endswith("}cNvPr") and not shp_name:
                        shp_name = elem.attrib.get("name", "")
                    elif elem.tag.endswith("}blip") and not rid:
                        for ak, av in elem.attrib.items():
                            if ak.endswith("}embed"):
                                rid = av
                                break
                if rid and shp_name:
                    m_st = re.search(r"(?:_S|Guide_Stage|ASSET_S)([0-5])$", shp_name)
                    if m_st:
                        rid_map[rid] = int(m_st.group(1))
        except Exception:
            pass
        if rid_map:
            rels_rid_to_stage[rels_name] = rid_map

    rel_tag_pat = re.compile(r'(<Relationship\b[^>]*>)')
    id_pat = re.compile(r'\bId="([^"]+)"')
    tgt_pat = re.compile(r'\bTarget="([^"]+)"')

    dedup_other: dict[str, bytes] = {}
    updated_blobs: dict[str, bytes] = {}
    for fname, data in blobs.items():
        if fname.endswith(".rels") and b"media/" in data:
            txt = data.decode("utf-8")
            rid_map = rels_rid_to_stage.get(fname, {})

            def _fix_rel(m: re.Match) -> str:
                tag = m.group(1)
                im = id_pat.search(tag)
                tm = tgt_pat.search(tag)
                if not im or not tm:
                    return tag
                rid, tgt = im.group(1), tm.group(1)
                if rid in rid_map:
                    return tgt_pat.sub(f'Target="../media/image{rid_map[rid] + 1}.png"', tag, count=1)
                if "media/" in tgt:
                    orig_media = "xl/media/" + os.path.basename(tgt)
                    if orig_media in blobs:
                        ext = Path(orig_media).suffix or ".png"
                        h10 = hashlib.sha256(blobs[orig_media]).hexdigest()[:10]
                        d_name = f"xl/media/asset_{h10}{ext}"
                        dedup_other[d_name] = blobs[orig_media]
                        return tgt_pat.sub(f'Target="../media/asset_{h10}{ext}"', tag, count=1)
                return tag

            updated_blobs[fname] = rel_tag_pat.sub(_fix_rel, txt).encode("utf-8")

    canon_media = {f"xl/media/image{k + 1}.png": stage_bytes[k] for k in range(6)}
    canon_media.update(dedup_other)

    tmp_p = xlsx_or_xlsm.with_suffix(".dedup.tmp")
    with zipfile.ZipFile(tmp_p, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zout:
        written = set()
        for info in infos:
            fn = info.filename
            if fn.startswith("xl/media/"):
                if fn in canon_media:
                    zout.writestr(fn, canon_media[fn])
                    written.add(fn)
                continue
            zout.writestr(info, updated_blobs.get(fn, blobs[fn]))
        for cname, cbytes in canon_media.items():
            if cname not in written:
                zout.writestr(cname, cbytes)
                written.add(cname)
    tmp_p.replace(xlsx_or_xlsm)
    return len(raw_media), len(written)


def compile_v6_com_one(xl, meta: dict):
    """Compile one v6.0 Pro `.xlsm` or Offline `.xlsx` workbook via Excel COM."""
    t0 = time.perf_counter()
    edition = meta["edition"]
    tk: AnimalV6Token = meta["tk"]
    theme: AnimalV6Theme = meta["theme"]
    base_path = Path(meta["base_path"])
    is_pro = (edition == "pro_xlsm")

    if is_pro:
        PRO_OUT_DIR.mkdir(parents=True, exist_ok=True)
        final_path = PRO_OUT_DIR / f"{tk.stem}_Pro.xlsm"
        file_fmt = 52
    else:
        OFF_OUT_DIR.mkdir(parents=True, exist_ok=True)
        final_path = OFF_OUT_DIR / f"{tk.stem}.xlsx"
        file_fmt = 51

    if final_path.exists():
        final_path.unlink()

    sprite_dir = ASSETS_121_DIR / tk.folder / "sprites"
    img_paths = [str((sprite_dir / f"stage_{k}.png").resolve()) for k in range(6)]

    wb = xl.Workbooks.Open(str(base_path.resolve()))
    tmp_off_imgs: list[Path] = []
    try:
        xl.ScreenUpdating = False
        xl.EnableEvents = False
        xl.Calculation = -4135  # xlCalculationManual

        # 1. Helper to embed 6 sprites into `_Assets!B2:B7`
        ws_a = wb.Worksheets(ASSETS_SHEET)
        ws_a.Visible = -1

        def _embed_assets_b2_b7():
            ws_a.Activate()
            xl.ActiveWindow.DisplayGridlines = False
            for idx in range(6):
                cell_obj = ws_a.Cells(2 + idx, 2)
                side = min(float(cell_obj.Width), float(cell_obj.Height)) - 5.0
                left = float(cell_obj.Left) + (float(cell_obj.Width) - side) / 2.0
                top = float(cell_obj.Top) + (float(cell_obj.Height) - side) / 2.0
                use_p = Path(img_paths[idx])
                if not is_pro:
                    with Image.open(use_p) as _im:
                        _im_s = _im.convert("RGBA").resize((360, 360), Image.Resampling.LANCZOS)
                        _tp = base_path.parent / f"_off360_{tk.folder}_s{idx}.png"
                        _im_s.save(_tp, optimize=True)
                        use_p = _tp.resolve()
                        tmp_off_imgs.append(_tp)
                shp = ws_a.Shapes.AddPicture(
                    Filename=str(use_p), LinkToFile=False, SaveWithDocument=True,
                    Left=left, Top=top, Width=side, Height=side,
                )
                shp.Name = f"ASSET_S{idx}"
                shp.Placement = 1
                shp.Line.Visible = 0

        if is_pro:
            _embed_assets_b2_b7()

        for ws in wb.Worksheets:
            if ws.Name not in HIDDEN_SHEETS:
                ws.Activate()
                xl.ActiveWindow.DisplayGridlines = False
                ws.Rows(1).RowHeight = 38.0 if is_pro else 14.0

        # 2. Place Dynamic Visuals:
        #    - Pro: Native Pre-Placed 800x800 Sprite Stacks (`SPR_*_S0..S5`) + `Guide_Stage0..5`
        #    - Offline: Ultra-fast Linked Pictures via `Duplicate()` WHILE `_Assets!B2:B7` is empty (33x faster!)
        stack_slots: list[dict] = []
        pic_count = 0
        if is_pro:
            by_sh: dict[str, list[dict]] = {}
            for item in meta["dyn_anims"]:
                by_sh.setdefault(item["sheet"], []).append(item)
            for sname, items in by_sh.items():
                ws_dst = wb.Worksheets(sname)
                ws_dst.Activate()
                for it in items:
                    prefix, calc_cell, allow_hide = com_enh._map_anim_to_stack_info(it["name"])
                    dst = ws_dst.Range(ws_dst.Cells(it["r1"] + 1, it["c1"] + 1),
                                       ws_dst.Cells(it["r2"] + 1, it["c2"] + 1))
                    align_bot = it.get("align_bottom", False)
                    px = 1.5 if align_bot else 4.5
                    py = 2.5 if align_bot else 4.5
                    side = min(max(8.0, float(dst.Width) - 2 * px), max(8.0, float(dst.Height) - 2 * py))
                    left = float(dst.Left) + (float(dst.Width) - side) / 2.0
                    top = (float(dst.Top) + float(dst.Height) - side - 2.0) if align_bot else (float(dst.Top) + (float(dst.Height) - side) / 2.0)
                    for k in range(6):
                        sh = ws_dst.Shapes.AddPicture(
                            Filename=img_paths[k], LinkToFile=False, SaveWithDocument=True,
                            Left=left, Top=top, Width=side, Height=side,
                        )
                        sh.Name = f"{prefix}{k}"
                        sh.Line.Visible = 0
                        sh.LockAspectRatio = -1
                        sh.Placement = 1
                        sh.Visible = -1 if k == 0 else 0
                        pic_count += 1
                    stack_slots.append({"sheet": sname, "prefix": prefix, "calc_cell": calc_cell, "allow_hide": allow_hide})

            for sp in meta["static_pics"]:
                ws_dst = wb.Worksheets(sp["sheet"])
                st_idx = int(sp["name"][-1])
                dst = ws_dst.Range(ws_dst.Cells(sp["r1"] + 1, sp["c1"] + 1),
                                   ws_dst.Cells(sp["r2"] + 1, sp["c2"] + 1))
                side = min(max(8.0, float(dst.Width) - 9.0), max(8.0, float(dst.Height) - 9.0))
                left = float(dst.Left) + (float(dst.Width) - side) / 2.0
                top = float(dst.Top) + (float(dst.Height) - side) / 2.0
                sh = ws_dst.Shapes.AddPicture(
                    Filename=img_paths[st_idx], LinkToFile=False, SaveWithDocument=True,
                    Left=left, Top=top, Width=side, Height=side,
                )
                sh.Name = sp["name"]
                sh.Line.Visible = 0
                sh.LockAspectRatio = -1
                sh.Placement = 1
                sh.Visible = -1
                pic_count += 1
        else:
            for item in meta["dyn_anims"]:
                wb.Names.Add(Name=item["name"], RefersTo=item["refers_to"])
            pic_groups: dict[str, list[dict]] = {}
            for item in meta["dyn_anims"]:
                pic_groups.setdefault(item["sheet"], []).append({
                    "name": item["name"], "r1": item["r1"], "c1": item["c1"],
                    "r2": item["r2"], "c2": item["c2"],
                    "formula": f"={item['name']}", "align_bottom": item.get("align_bottom", False),
                })
            for sp in meta["static_pics"]:
                pic_groups.setdefault(sp["sheet"], []).append({
                    "name": sp["name"], "r1": sp["r1"], "c1": sp["c1"],
                    "r2": sp["r2"], "c2": sp["c2"],
                    "formula": sp["formula"], "align_bottom": False,
                })
            src_anchor = ws_a.Range("B2")
            for sname, items in pic_groups.items():
                ws_dst = wb.Worksheets(sname)
                ws_dst.Activate()
                src_anchor.Copy()
                time.sleep(0.02)
                p_seed = None
                for idx_p, it in enumerate(items):
                    dst = ws_dst.Range(ws_dst.Cells(it["r1"] + 1, it["c1"] + 1),
                                       ws_dst.Cells(it["r2"] + 1, it["c2"] + 1))
                    if idx_p == 0:
                        pic = ws_dst.Pictures().Paste(Link=True)
                        p_seed = pic
                    else:
                        pic = p_seed.Duplicate()
                    pic.Formula = it["formula"]
                    pic.Name = it["name"]
                    pic.ShapeRange.Line.Visible = 0
                    pic.ShapeRange.LockAspectRatio = -1
                    align_bot = it["align_bottom"]
                    px = 1.5 if align_bot else 4.5
                    py = 2.5 if align_bot else 4.5
                    max_w = max(8.0, float(dst.Width) - 2.0 * px)
                    max_h = max(8.0, float(dst.Height) - 2.0 * py)
                    scale = min(max_w / max(1.0, float(pic.Width)), max_h / max(1.0, float(pic.Height)))
                    pic.Width = float(pic.Width) * scale
                    pic.Left = float(dst.Left) + (float(dst.Width) - float(pic.Width)) / 2.0
                    pic.Top = (float(dst.Top) + float(dst.Height) - float(pic.Height) - 2.0) if align_bot else (float(dst.Top) + (float(dst.Height) - float(pic.Height)) / 2.0)
                    pic.Placement = 1
                    pic_count += 1
                xl.CutCopyMode = False

        # 3. Pro `.xlsm`: Import `modHabitState.bas` + `modMotionEngine.bas`, inject events,
        #    mount Quick-Action buttons, Fluent 3D FX Pool, and Top Pill Navigation Bar + Zen Mode!
        if is_pro:
            vbp = wb.VBProject
            vbp.VBComponents.Import(str(VBA_STATE_PATH.resolve()))
            vbp.VBComponents.Import(str(VBA_MOTION_PATH.resolve()))

            for comp_obj, code_str in (
                (wb, THISWORKBOOK_V6_VBA),
                (wb.Worksheets(tk.tracker_tab), com_enh.TRACKER_EVENT_VBA),
                (wb.Worksheets(YEARLY_GOALS_SHEET), com_enh.YEARLY_GOALS_EVENT_VBA),
                (wb.Worksheets(DAILY_TASKS_SHEET), com_enh.DAILY_TASKS_EVENT_VBA),
                (wb.Worksheets(ANNUAL_SHEET), com_enh.ANNUAL_EVENT_VBA),
            ):
                cm = vbp.VBComponents(comp_obj.CodeName).CodeModule
                if cm.CountOfLines > 0:
                    cm.DeleteLines(1, cm.CountOfLines)
                cm.AddFromString(code_str)

            com_enh.add_pro_pill_buttons(wb, meta)
            _embed_v6_fluent_fx_pool(wb, tk, tk.tracker_tab)
            mount_top_pill_nav_bar(wb, tk, theme, tk.tracker_tab)

            # Soft drop shadows on Tracker Quick-Action buttons
            ws_tr_b = wb.Worksheets(tk.tracker_tab)
            for bnm in ("BTN_PREV_MONTH", "BTN_NEXT_MONTH", "BTN_FX_TOGGLE", "BTN_UNDO"):
                try:
                    _apply_soft_shadow(ws_tr_b.Shapes(bnm), blur=5.0, offset_y=1.2, transparency=0.80)
                except Exception:
                    pass

        # 4. Apply ALL Floating Cards, Blurred Wallpaper, Smooth Charts & Lucide Icons
        #    WHILE xlCalculationManual & ScreenUpdating=False (and before Offline _Assets PNGs!)
        apply_v6_floating_wallpaper_and_strips(wb, tk, meta)
        upgrade_v6_charts_and_icons(wb, tk, theme, tk.tracker_tab, is_pro=is_pro)
        com_enh.clamp_pro_top_chart(wb, meta)

        # For Offline: embed 6 PNG sprites into `_Assets!B2:B7` LAST so 54 Linked Pictures render ONCE!
        if not is_pro:
            _embed_assets_b2_b7()

        # Single final recalculation + sprite visibility sync + sheet protection!
        xl.Calculation = -4105  # xlCalculationAutomatic
        xl.CalculateFullRebuild()

        if is_pro:
            com_enh.sync_initial_pro_sprite_visibility(wb, stack_slots, n_stages=6)
            com_enh.apply_pro_sheet_protection(wb, meta)

        # Hide internal sheets cleanly
        for hname in HIDDEN_SHEETS:
            try:
                wb.Worksheets(hname).Visible = 0
            except Exception:
                pass

        for ws in wb.Worksheets:
            if ws.Visible == -1:
                ws.Activate()
                ws.Range("A1").Select()
        wb.Worksheets(tk.tracker_tab).Activate()
        wb.Worksheets(tk.tracker_tab).Range("A1").Select()

        xl.ScreenUpdating = True
        xl.EnableEvents = True
        wb.SaveAs(str(final_path.resolve()), FileFormat=file_fmt)
    finally:
        xl.EnableEvents = True
        wb.Close(SaveChanges=False)
        for tp in tmp_off_imgs:
            try:
                tp.unlink()
            except Exception:
                pass

    # 5. Media deduplication (Pro) or Universal Form Control Checkbox conversion (Offline)
    if is_pro:
        raw_m, uniq_m = _deduplicate_v6_media(final_path, tk)
        dt = time.perf_counter() - t0
        print(f"  ✓ [pro_xlsm] {final_path.name} ({final_path.stat().st_size:,} B, pics={pic_count}, media={uniq_m}/{raw_m}, {dt:.1f}s)", flush=True)
    else:
        dt = time.perf_counter() - t0
        print(f"  ✓ [offline_stage] {final_path.name} ({final_path.stat().st_size:,} B, pics={pic_count}, {dt:.1f}s)", flush=True)


def build_mobile_v6(tk: AnimalV6Token):
    """Build 4th Edition: Mobile Portrait Google Sheets (`templates/mobile_portrait_sheets/121..130_*_Mobile.xlsx`)."""
    from types import SimpleNamespace
    MOB_OUT_DIR.mkdir(parents=True, exist_ok=True)
    theme = _make_v6_theme(tk)
    habits = _v6_habits(tk)
    out_p = MOB_OUT_DIR / f"{tk.stem}_Mobile.xlsx"
    tdef = SimpleNamespace(
        stem=tk.stem,
        short_key=tk.short_key,
        theme=theme,
        habits=habits,
        seed=tk.num * 17,
        tracker_name=tk.tracker_tab,
        label_tag=tk.label_tag,
        garden_label=tk.garden_label,
        grown_label=tk.grown_label,
    )
    build_mobile_workbook(tdef, out_p)
    print(f"  ✓ [mobile]   {out_p.name} ({out_p.stat().st_size:,} B)", flush=True)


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


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--only", nargs="*", type=int, default=None, help="Specific animal numbers e.g. 121 127")
    ap.add_argument("--editions", nargs="*", default=["pro", "offline", "gsheets", "mobile"])
    args = ap.parse_args()

    verify_all_wcag_contrast()
    targets = [tk for tk in ANIMALS_V6 if (not args.only or tk.num in args.only)]
    eds = set(args.editions)
    print(f"=== BUILDING v6.0 NEXT-GEN UI ANIMALS ({len(targets)} themes × {sorted(eds)}) ===", flush=True)

    # 1. Pure xlsxwriter editions first (Google Sheets + Mobile Portrait — super fast!)
    if "gsheets" in eds:
        print("\n--- [EDITION 3] Google Sheets Edition (.xlsx) ---", flush=True)
        for tk in targets:
            meta = build_base_v6(tk, "gsheets")
            p = Path(meta["base_path"])
            print(f"  ✓ [gsheets]  {p.name} ({p.stat().st_size:,} B)", flush=True)

    if "mobile" in eds:
        print("\n--- [EDITION 4] Mobile Portrait Sheets (.xlsx) ---", flush=True)
        for tk in targets:
            build_mobile_v6(tk)

    # 2. Pro Interactive `.xlsm` (stage base -> COM compile, recycle EXCEL every 5!)
    if "pro" in eds:
        print("\n--- [EDITION 1] Pro Interactive Next-Gen UI (.xlsm) ---", flush=True)
        pro_metas = [build_base_v6(tk, "pro_xlsm") for tk in targets]
        for ci in range(0, len(pro_metas), 5):
            xl = _new_excel()
            try:
                for m in pro_metas[ci:ci + 5]:
                    compile_v6_com_one(xl, m)
            finally:
                xl.Quit()
                del xl
                gc.collect()
                time.sleep(0.5)

    # 3. Universal Offline No-Macro `.xlsx` (stage base -> COM Linked Pictures -> Form Control Checkboxes!)
    if "offline" in eds:
        print("\n--- [EDITION 2] Universal Offline No-Macro (.xlsx) ---", flush=True)
        off_metas = [build_base_v6(tk, "offline") for tk in targets]
        for ci in range(0, len(off_metas), 5):
            xl = _new_excel()
            try:
                for m in off_metas[ci:ci + 5]:
                    compile_v6_com_one(xl, m)
            finally:
                xl.Quit()
                del xl
                gc.collect()
                time.sleep(0.5)

        # Convert Excel 365 cell checkboxes -> 660 Universal Excel 2016-365 Form Control Checkboxes!
        print("\n--- [EDITION 2B] Injecting 660 Universal Form Control Checkboxes (Win/Mac 2016-365) ---", flush=True)
        off_paths = [OFF_OUT_DIR / f"{tk.stem}.xlsx" for tk in targets]
        for ci in range(0, len(off_paths), 5):
            xl = _new_excel()
            try:
                for p in off_paths[ci:ci + 5]:
                    t_cb = time.perf_counter()
                    specs = off_conv._step1_strip_controls_and_collect(xl, p)
                    off_conv._step2_inject_form_checkboxes_ooxml(p, specs)
                    # Validate & finalize cleanly via COM (allows >= 54 pics for v6 Banner + Strips + Lucide icons!)
                    wb_v = xl.Workbooks.Open(str(p.resolve()))
                    try:
                        xl.ScreenUpdating = False
                        xl.EnableEvents = False
                        tr_cbs = wb_v.Worksheets(3).CheckBoxes().Count
                        dt_cbs = wb_v.Worksheets(DAILY_TASKS_SHEET).CheckBoxes().Count
                        yg_cbs = wb_v.Worksheets(YEARLY_GOALS_SHEET).CheckBoxes().Count
                        if (tr_cbs, dt_cbs, yg_cbs) != (620, 20, 20):
                            raise RuntimeError(f"{p.name}: checkbox mismatch ({tr_cbs}, {dt_cbs}, {yg_cbs})")
                        pic_tot = sum(w.Pictures().Count for w in wb_v.Worksheets if w.Visible == -1)
                        if pic_tot < 54:
                            raise RuntimeError(f"{p.name}: too few pictures ({pic_tot} < 54)")
                        xl.Calculation = -4105
                        xl.CalculateFullRebuild()
                        wb_v.Worksheets(3).Activate()
                        wb_v.Worksheets(3).Range("A1").Select()
                        xl.ScreenUpdating = True
                        xl.EnableEvents = True
                        wb_v.Save()
                    finally:
                        xl.EnableEvents = True
                        wb_v.Close(SaveChanges=False)
                    print(f"  ✓ [offline_cbs] {p.name} (cbs=620+20+20, pics={pic_tot}, {p.stat().st_size:,} B, {time.perf_counter()-t_cb:.1f}s)", flush=True)
            finally:
                xl.Quit()
                del xl
                gc.collect()
                time.sleep(0.5)

    # 4. Zero temp debris policy: remove `_build_tmp/` immediately!
    if BUILD_TMP.exists():
        shutil.rmtree(BUILD_TMP, ignore_errors=True)
        print(f"\n✓ Cleaned temporary staging folder: {BUILD_TMP}", flush=True)

    print("\n=== ALL v6.0 CUTE ANIMAL BUILDS COMPLETE! ===", flush=True)


if __name__ == "__main__":
    main()
