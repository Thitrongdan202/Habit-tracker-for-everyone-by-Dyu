"""
hx.tracker — Version 2.1 unified monthly habit-tracker engine.

Supports 3 clean editions from one single codebase:
  1. Pro Interactive (`.xlsm`, single tracker tab + hidden `_Database` + VBA persistence)
     - 100% offline Linked Pictures (`_Assets!B2:B8`) + Form Control Checkboxes
     - Dynamic 6-stage Monthly Hero (`Anim_MonthlyHero`) + 31 Daily Animations (`Anim_Day01..31`)
  2. Universal Offline No-Macro (`.xlsx`, 12 independent tabs `T01..T12` + `_YearHistory`)
     - 100% offline Linked Pictures + Form Control Checkboxes, ZERO macros, ZERO volatile formulas
     - Each month tab `m` uses a clean 40-row stride on shared hidden `_Calc` (`rb = (m - 1) * 40`)
  3. Google Sheets Edition (`.xlsx`, 12 independent tabs `T01..T12` + `_YearHistory`)
     - Dynamic `=_xlfn.IMAGE(CFG_IMG_BASE&"stage_"&(<stage>-1)&".png")` for every daily & hero sprite
     - Clean centered softly-tinted boolean cells ready for 1-click Insert->Checkbox / Apps Script
"""
from __future__ import annotations

import random
from dataclasses import dataclass, field

from .core import (Canvas, Styles, Theme, MONTHS_EN, CHECK_ALT, acell, cell, colname,
                   qs, rng, donut, place_chart, axis_font, checked_pastel_bg, has_vietnamese)

# ---- fixed geometry (0-based) --------------------------------------------- #
C_NAME = 1
C_D0 = 2                       # Day 1 (Col C)
C_D31 = C_D0 + 30              # Day 31 (Col AG)
C_GAP = 33                     # Col AH
C_R0 = 34                      # Col AI (first right-side stat col)
N_HABITS = 20
N_FORM_ROWS = 12               # Pro single-tab Form Control Checkbox rows (12 x 31 = 372)
N_FORM_ROWS_12M = 10           # 12-Month Offline Form Control Checkbox rows (10 x 31 = 310/tab)

R_BAND0, R_BAND1 = 1, 6
R_IMG = 8                      # Excel row 9 (Linked Picture / IMAGE row)
R_DONE, R_NOT, R_PCT = 9, 10, 11   # Excel rows 10, 11, 12
R_WEEK, R_WD, R_DAY = 13, 14, 15   # Excel rows 14, 15, 16
R_H0 = 16                      # Excel row 17 (first habit row)
R_H1 = R_H0 + N_HABITS - 1     # Excel row 36 (20th habit row)
R_TOT = R_H1 + 1               # Excel row 37 (totals row)
R_EXTRA = R_TOT + 2            # Excel row 39 (first extra dashboard block row)

# ---- _Calc hidden sheet coordinates (0-based, 100% NON-OVERLAPPING!) ------- #
CALC_SHEET = "_Calc"
CALC_STRIDE = 40               # Row stride per monthly tracker block on _Calc
CALC_KPI_COL = 2               # Col C: rows rb+0..rb+12 = KPIs; rb+13 = HeroStageIdx!
CALC_HERO_ROW_OFF = 13         # Row rb+13, Col C -> Monthly Hero Stage Index (1..6)
CALC_DONUT_COL = 4             # Col E: rows rb+0..rb+1 -> Overall Donut
CALC_WK_COL0 = 6               # Cols G..K: rows rb+0..rb+4 -> Week 1..5 helpers
CALC_STAGE_ROW = 14            # Row rb+14, cols B..AF (1..31) -> Day 1..31 Stage Index (1..7)
CALC_RUN_ROW0 = 16             # Rows rb+16..rb+35, cols B..AF (1..31) -> Streak runs
CALC_DONEN_COL = 32            # Col AG (32) -> numeric done per habit
CALC_GOALN_COL = 33            # Col AH (33) -> effective goal per habit

# Global shared columns on _Calc (Cols AJ..AY = 35..50, NEVER touched by month blocks A..AH!)
CALC_MONTH_COL = 35            # AJ1:AJ12 -> January..December (locale-safe dropdown source!)
CALC_YEAR_COL = 36             # AK1:AK17 -> 2024..2040 (locale-safe dropdown source!)
CALC_CHK_COL = 37              # AL1      -> "✓" (locale-safe dropdown source!)
CALC_STATE_LBL_COL = 38        # AM1:AM12 -> Global state & hero stage labels
CALC_STATE_VAL_COL = 39        # AN1:AN12 -> Global state & hero stage values:
#   AN1 (row 0): ActiveTrackingYear (2026)
#   AN2 (row 1): LastLoadedKey ("2026-10") — Pro VBA
#   AN3 (row 2): LastGoalYear (2026)       — Pro VBA
#   AN4 (row 3): YearlyGoalsDone (live)
#   AN5 (row 4): YearlyGoalsTotal (live)
#   AN6 (row 5): YearlyGoalsPct (live)
#   AN7 (row 6): YearlyGoalsStageIdx (1..6 -> Anim_YearlyGoals)
#   AN8 (row 7): AnnualHeroStageIdx  (1..6 -> Anim_AnnualHero)
#   AN9 (row 8): AchBadgesStageIdx   (1..6 -> Anim_AchBadges)
#   AN10(row 9): AnnualDonutDone
#   AN11(row10): AnnualDonutRest

CALC_ANN_COL0 = 40             # AO..AW (40..48), rows 1..12 -> 12-Month Annual summary engine
#   AO(40): MonthNum (1..12)
#   AP(41): MonthKey ("YYYY-MM")
#   AQ(42): Completed
#   AR(43): TotalGoal
#   AS(44): OverallPct
#   AT(45): GrownDays (>=75%)
#   AU(46): PerfectDays (100%)
#   AV(47): BestStreak
#   AW(48): MonthlyStageIdx (1..6 -> Anim_AnnualM01..M12)
CALC_ANN_YG_LBL_COL = 49       # AX1:AX3 -> Annual selected-year YearlyGoals labels
CALC_ANN_YG_VAL_COL = 50       # AY1:AY3 -> Annual selected-year GoalsDone, GoalsTotal, GoalsPct
CALC_FX_LBL_COL = 51           # AZ1:AZ22 -> v3.5 FX Engine config & Vietnamese Toast table labels
CALC_FX_VAL_COL = 52           # BA1:BA22 -> v3.5 FX Engine config & Vietnamese Toast table values

MOOD6_OPTIONS = ("❤️", "😊", "🙂", "😕", "😢", "😠")
MOOD6_LABELS  = ("❤️ Yêu đời", "😊 Vui vẻ", "🙂 Ổn áp", "😕 Chưa ổn", "😢 Buồn", "😠 Bực bội")

WEEKDAYS_SHORT = '"Mon","Tue","Wed","Thu","Fri","Sat","Sun"'
WEEKDAYS_LETTER = '"M","T","W","T","F","S","S"'


def day_col(k: int) -> int:          # k = 1..31
    return C_D0 + k - 1


def week_days(w: int):               # w = 0..4
    a = 7 * w + 1
    return list(range(a, min(a + 6, 31) + 1))


def stage_formula(pct_ref: str, num_stages: int = 6) -> str:
    """Consistent 6-stage, 7-stage, or 8-stage formula:
    - 6 stages (returns 1..6 for stage_0..stage_5):
        0% -> 1, 1-24% -> 2, 25-49% -> 3, 50-74% -> 4, 75-99% -> 5, 100% -> 6
    - 7 stages (returns 1..7 for stage_0..stage_6, Digimon):
        0% -> 1, 1-19% -> 2, 20-39% -> 3, 40-59% -> 4, 60-79% -> 5, 80-99% -> 6, 100% -> 7
    - 8 stages (returns 1..8 for stage_0..stage_7, Digimon Ultra/Burst):
        0% -> 1, 1-14% -> 2, 15-29% -> 3, 30-49% -> 4, 50-69% -> 5, 70-84% -> 6, 85-99% -> 7, 100% -> 8."""
    if num_stages == 8:
        return (f"=1+({pct_ref}>0)+({pct_ref}>=CFG_THR_M1)+({pct_ref}>=CFG_THR_0)"
                f"+({pct_ref}>=CFG_THR_1)+({pct_ref}>=CFG_THR_2)+({pct_ref}>=CFG_THR_3)+({pct_ref}>=0.999)")
    if num_stages == 7:
        return (f"=1+({pct_ref}>0)+({pct_ref}>=CFG_THR_0)+({pct_ref}>=CFG_THR_1)"
                f"+({pct_ref}>=CFG_THR_2)+({pct_ref}>=CFG_THR_3)+({pct_ref}>=0.999)")
    return (f"=1+({pct_ref}>0)+({pct_ref}>=CFG_THR_1)+({pct_ref}>=CFG_THR_2)"
            f"+({pct_ref}>=CFG_THR_3)+({pct_ref}>=0.999)")


def stage6_formula(pct_ref: str, num_stages: int = 6) -> str:
    """Backwards-compatible alias delegating to `stage_formula`."""
    return stage_formula(pct_ref, num_stages=num_stages)


def init_calc_sheet(wb, active_year: int = 2026, last_loaded_key: str = "2026-10",
                    last_goal_year: int = 2026, theme: Theme | None = None):
    """Create the shared hidden `_Calc` sheet with non-overlapping lookups, state & v3.5 FX table."""
    ws_calc = wb.add_worksheet(CALC_SHEET)
    ws_calc.hide_gridlines(2)
    cq = qs(CALC_SHEET)
    for idx, m in enumerate(MONTHS_EN):
        ws_calc.write(idx, CALC_MONTH_COL, m)
    for idx, yr in enumerate(range(2024, 2041)):
        ws_calc.write(idx, CALC_YEAR_COL, yr)
    ws_calc.write(0, CALC_CHK_COL, CHECK_ALT)
    # Daily Mood lookup list (for Template 17 Wildflower Mood dropdown) -> _Calc!$AL$3:$AL$5
    for idx_m, emo in enumerate(("😊", "😐", "😢")):
        ws_calc.write(2 + idx_m, CALC_CHK_COL, emo)
    # Daily Tasks lookup lists (v3.0): Days 1..31 (AL6:AL36), Categories (AL38:AL41), Priorities (AL43:AL45)
    for d_num in range(1, 32):
        ws_calc.write_number(4 + d_num, CALC_CHK_COL, d_num)
    for idx_c, cat in enumerate(("Công việc", "Học tập", "Cá nhân", "Sức khỏe")):
        ws_calc.write(37 + idx_c, CALC_CHK_COL, cat)
    for idx_p, prio in enumerate(("🔴 Cao", "🟡 Trung bình", "🟢 Thấp")):
        ws_calc.write(42 + idx_p, CALC_CHK_COL, prio)
    # 6-Mood lookup list (v3.5, for Template 33 Peach Mochi Cat Mood Suite) -> _Calc!$AL$47:$AL$52
    for idx_m6, m6 in enumerate(MOOD6_OPTIONS):
        ws_calc.write(46 + idx_m6, CALC_CHK_COL, m6)

    state_init = [
        ("ActiveTrackingYear", active_year),
        ("LastLoadedKey", last_loaded_key),
        ("LastGoalYear", last_goal_year),
        ("YearlyGoalsDone", 0),
        ("YearlyGoalsTotal", 0),
        ("YearlyGoalsPct", 0),
        ("YearlyGoalsStageIdx", 1),
        ("AnnualHeroStageIdx", 1),
        ("AchBadgesStageIdx", 1),
        ("AnnualDonutDone", 0),
        ("AnnualDonutRest", 1),
        ("LastTaskDateKey", "2026-10-21"),
        ("DailyTasksDone", 0),
        ("DailyTasksActive", 0),
        ("DailyTasksPct", 0),
        ("DailyTaskStageIdx", 1),
        ("DailyDonutDone", 0),
        ("DailyDonutRest", 1),
    ]
    for r_idx, (lbl, val) in enumerate(state_init):
        ws_calc.write(r_idx, CALC_STATE_LBL_COL, lbl)
        ws_calc.write(r_idx, CALC_STATE_VAL_COL, val)

    # ---- v3.5 FX Engine Config & Pure-Vietnamese Toast Table (_Calc!AZ1:BA22) ----
    # VBA stays 100% Pure ASCII and reads all Vietnamese messages from BA8:BA22!
    acc = theme.primary if theme else "#B57A7A"
    acc_dk = theme.primary_dark if theme else "#8B5454"
    soft = theme.soft if theme else "#F7EAE6"
    bar = theme.bar if theme else "#C98B8B"
    fx_rows = [
        ("CFG_FX_ENABLED", True),                                                          # BA1
        ("CFG_THEME_ACCENT", acc),                                                         # BA2
        ("CFG_THEME_ACCENT_DARK", acc_dk),                                                 # BA3
        ("CFG_THEME_SOFT", soft),                                                          # BA4
        ("CFG_THEME_BAR", bar),                                                            # BA5
        ("LastCelebratedStreak", 0),                                                       # BA6
        ("---", "---"),                                                                    # BA7
        ("FX_MSG_PERFECT_DAY", "✨ Hoàn hảo 100%! Khu vườn hôm nay đã nở rộ rực rỡ!"),      # BA8
        ("FX_MSG_STREAK_7",    "🔥 Tuyệt vời! Bạn vừa đạt chuỗi 7 ngày liên tiếp!"),       # BA9
        ("FX_MSG_STREAK_14",   "🏆 Đỉnh cao! Chuỗi kỷ luật 14 ngày không nghỉ!"),          # BA10
        ("FX_MSG_STREAK_21",   "💎 Huyền thoại 21 ngày! Thói quen đã vào nhịp!"),          # BA11
        ("FX_MSG_STREAK_30",   "👑 Bất bại 30 ngày! Bậc thầy kỷ luật thực thụ!"),          # BA12
        ("FX_MSG_MONTH_SWITCH","📅 Đã lưu tháng cũ & mở dữ liệu tháng mới!"),              # BA13
        ("FX_MSG_DAILY_100",   "🎉 Xuất sắc 100%! Toàn bộ nhiệm vụ ngày đã xong!"),        # BA14
        ("FX_MSG_GOAL_DONE",   "🎯 Chúc mừng! Bạn vừa chinh phục thêm Mục Tiêu Năm!"),     # BA15
        ("FX_MSG_DEMO",        "🎉 Hiệu ứng Pro v4.3 Turbo đang BẬT — Siêu tốc & sống động!"), # BA16
        ("FX_LBL_ON",          "✨ FX: BẬT"),                                               # BA17
        ("FX_LBL_OFF",         "💤 FX: TẮT"),                                               # BA18
        ("FX_MSG_FX_ON",       "✨ Đã BẬT hiệu ứng Pro (Nảy, Pháo hoa & Toast)!"),         # BA19
        ("FX_MSG_FX_OFF",      "💤 Đã TẮT hiệu ứng — Giữ tốc độ siêu tốc tối đa!"),         # BA20
        ("FX_MSG_DATE_SWITCH", "📝 Đã lưu ngày cũ & nạp dữ liệu ngày mới!"),               # BA21
        ("FX_MSG_ANNUAL_HALL", "🏆 Đại Sảnh Thành Tựu Năm đã được cập nhật!"),             # BA22
        ("FX_MSG_SYNC_ASSETS", f"🎨 Đã đồng bộ {theme.num_stages if theme else 6} ảnh mới từ _Assets sang toàn bộ file!"),    # BA23
        ("FX_MSG_UNDO_OK",     "↩ Đã hoàn tác thay đổi gần nhất!"),                        # BA24
        ("FX_MSG_UNDO_EMPTY",  "ℹ️ Chưa có thao tác nào để hoàn tác!"),                     # BA25
        ("CFG_MAX_STAGE",      (theme.num_stages - 1) if theme else 5),                    # BA26
    ]
    # ---- Holiday Exclusive FX Config (_Calc!BA27:BA30 — ONLY active for #81–#95!) ----
    slug_t = theme.slug if theme else ""
    if slug_t.startswith("xmas_"):
        hol_mode = "XMAS"
        hol_sub = "SNOW"
        hol_perf = "🎄 Giáng Sinh An Lành! Bạn đã hoàn thành trọn vẹn 100% mục tiêu hôm nay! ✨"
        hol_demo = "❄️ Winter Magic Finale! Hiệu ứng Tuyết rơi & Ánh sao Giáng Sinh đã kích hoạt! 🎄"
    elif slug_t.startswith("ny_"):
        hol_mode = "NEWYEAR"
        hol_sub = "SAKURA" if slug_t in ("ny_sakura_blossom", "ny_tea_mochi", "ny_festival_lantern") else "APRICOT"
        hol_perf = "🧧 Khai Xuân Rực Rỡ! Chúc mừng bạn đạt 100% mục tiêu — Vạn Sự Như Ý! 🎆"
        hol_demo = "🎆 Grand New Year Finale! Pháo hoa đa sắc & Hoa Xuân rực rỡ chúc mừng năm mới! 🧧"
    elif slug_t == "shota_sassy_cat":
        hol_mode = "SHOTA"
        hol_sub = "FLASH"
        hol_perf = "🐱 Á đù 100% thật luôn?! Shota sốc nặng — Sĩ tới nóc rồi bạn ơi! ⚡"
        hol_demo = "🐱 Á đù 100% thật luôn?! Shota sốc nặng — Sĩ tới nóc rồi bạn ơi! ⚡"
    elif slug_t == "chii_cloud_dreamland":
        hol_mode, hol_sub = "CHII_102", "CLOUD"
        hol_perf = "☁️ Bong bóng mây hồng bay cao! Chiikawa chúc mừng bạn đạt 100% hôm nay! 🫧"
        hol_demo = "☁️ Bubble & Cloud Ascent! Hiệu ứng bong bóng & mây hồng Chiikawa đã kích hoạt! 🫧"
    elif slug_t == "hachi_starry_midnight":
        hol_mode, hol_sub = "CHII_103", "METEOR"
        hol_perf = "🌠 Mưa sao băng 45° & khúc đàn đêm! Hachiware tự hào về 100% hôm nay! 🎸"
        hol_demo = "🌠 Meteor Shower & Melody! Hiệu ứng sao băng đêm & nốt nhạc vàng đã kích hoạt! 🎸"
    elif slug_t == "usagi_yaha_popart":
        hol_mode, hol_sub = "CHII_104", "YAHA"
        hol_perf = "💥 YAHA!! 100% PHÁ ĐẢO POP-ART! Usagi nhún nảy tung nóc chúc mừng bạn! 🍮"
        hol_demo = "💥 Comic YAHA! Physics Bounce — Usagi bùng nổ sao & pudding nảy cực sung! 🍮"
    elif slug_t == "momo_velvet_y2k":
        hol_mode, hol_sub = "CHII_105", "VORTEX"
        hol_perf = "💜 Xoắn ốc oải hương pha lê! Momonga tỏa sáng Y2K chúc mừng 100%! ✨"
        hol_demo = "💜 Lavender Spiral Vortex! Cánh hoa oải hương & trái tim pha lê Y2K đã kích hoạt! ✨"
    elif slug_t == "kuri_golden_sunset":
        hol_mode, hol_sub = "CHII_106", "SUNSET"
        hol_perf = "🏮 Haaah~ Hoàng hôn ấm áp! Kurimanju nâng ly trà chúc mừng 100% hôm nay! 🍁"
        hol_demo = "🏮 Sunset Lanterns & Embers! Đèn lồng hoàng hôn & lá phong bay đã kích hoạt! 🍁"
    elif slug_t == "rakko_royal_chronicle":
        hol_mode, hol_sub = "CHII_107", "BLADE"
        hol_perf = "⚔️ Đường kiếm ánh vàng vinh quang! Hiệp sĩ Rakko phong huân chương 100%! 🏅"
        hol_demo = "⚔️ Royal Blade Slash! Vệt kiếm vàng quét chéo & mưa huân chương đã kích hoạt! 🏅"
    elif slug_t == "shisa_okinawa_beach":
        hol_mode, hol_sub = "CHII_108", "OCEAN"
        hol_perf = "🌺 Sóng xanh Okinawa vỗ nhịp! Shisa tặng vòng hoa chúc mừng 100% rạng rỡ! 🌊"
        hol_demo = "🌺 Ocean Wave Pulse! Sóng biển pastel & hoa dâm bụt nhiệt đới đã kích hoạt! 🌊"
    elif slug_t == "kani_vintage_manga":
        hol_mode, hol_sub = "CHII_109", "MANGA"
        hol_perf = "🎀 COMPLETE! Trang manga hôm nay đạt 100% tuyệt tác cùng Kani-chan! 📖"
        hol_demo = "🎀 Manga Speedlines & Pink Ribbons! Tia tốc độ & mưa nơ hồng đã kích hoạt! 📖"
    elif slug_t == "chii_allstars_finale":
        hol_mode, hol_sub = "CHII_110", "FINALE"
        hol_perf = "🎆 GRAND FINALE MỐC 110 TEMPLATE! Biệt đội Chiikawa nhảy múa chúc mừng 100%! 👑"
        hol_demo = "🎆 CHIIKAWA ALL-STARS GRAND FINALE! Spotlight + Pháo hoa 3 đợt + Vũ điệu 110! 👑"
    elif slug_t == "pkm_pikachu":
        hol_mode, hol_sub = "PKM_111", "ELECTRIC"
        hol_perf = "⚡ THUNDERBOLT 100%! Pikachu & Raichu phóng tia sét chúc mừng kỷ luật đỉnh cao! 🔋"
        hol_demo = "⚡ Thunderbolt Surge! Tia sét zigzag Pokédex & điện quang quanh Hero đã kích hoạt! 🔋"
    elif slug_t == "pkm_charmander":
        hol_mode, hol_sub = "PKM_112", "FIRE"
        hol_perf = "🔥 BLAZE INFERNO 100%! Charizard tung cánh rực lửa chúc mừng ngày hoàn hảo! 🐉"
        hol_demo = "🔥 Blaze Inferno Burst! Tàn lửa núi lửa & vòng xoáy lửa Charizard đã kích hoạt! 🐉"
    elif slug_t == "pkm_bulbasaur":
        hol_mode, hol_sub = "PKM_113", "GRASS"
        hol_perf = "🌿 SOLAR PETAL 100%! Venusaur nở hoa rực rỡ đón ánh nắng chiến thắng hôm nay! 🌸"
        hol_demo = "🌿 Solar Petal Storm! Tia nắng xiên & mưa lá xanh cánh hoa hồng đã kích hoạt! 🌸"
    elif slug_t == "pkm_squirtle":
        hol_mode, hol_sub = "PKM_114", "WATER"
        hol_perf = "🌊 HYDRO CANNON 100%! Blastoise khai hỏa sóng nước chúc mừng bản lĩnh thép! 🐢"
        hol_demo = "🌊 Hydro Cannon Splash! Hai luồng nước hội tụ & vòng sóng thủy quân đã kích hoạt! 🐢"
    elif slug_t == "pkm_gengar":
        hol_mode, hol_sub = "PKM_115", "GHOST"
        hol_perf = "👻 SHADOW BALL 100%! Gengar cười toe trong đêm sao chúc mừng bạn phá đảo! 🟣"
        hol_demo = "👻 Shadow Ball & Phantom Mist! Khói ma tím & cầu năng lượng đêm đã kích hoạt! 🟣"
    elif slug_t == "pkm_azumarill":
        hol_mode, hol_sub = "PKM_116", "FAIRY"
        hol_perf = "🫧 AQUA FAIRY 100%! Azumarill tung chuỗi bong bóng sao tiên chúc mừng bạn! ✨"
        hol_demo = "🫧 Aqua Fairy Bubbles! Bong bóng xanh-hồng bay lên nở thành sao đã kích hoạt! ✨"
    elif slug_t == "pkm_blissey":
        hol_mode, hol_sub = "PKM_117", "HEAL"
        hol_perf = "💗 SOFT-BOILED 100%! Blissey hồi đầy năng lượng HP & bình an trọn vẹn hôm nay! 🩺"
        hol_demo = "💗 Soft-Boiled Healing Aura! Vòng sáng hồi phục hồng-vàng & tim bay đã kích hoạt! 🩺"
    elif slug_t == "pkm_aggron":
        hol_mode, hol_sub = "PKM_118", "STEEL"
        hol_perf = "🛡️ IRON TAIL 100%! Aggron rèn kỷ luật vững như thép titan không gì phá nổi! ⚙️"
        hol_demo = "🛡️ Iron Tail Shockwave! Vệt ánh kim bạc quét chéo & tia lửa hàn đã kích hoạt! ⚙️"
    elif slug_t == "pkm_swampert":
        hol_mode, hol_sub = "PKM_119", "LAGOON"
        hol_perf = "🌊 MUDDY SURF 100%! Swampert lướt sóng đầm phá Hoenn bứt phá ngoạn mục! 🧭"
        hol_demo = "🌊 Muddy Surf Surge! Sóng xanh ngọc cuộn ngang & giọt nước cam-xanh đã kích hoạt! 🧭"
    elif slug_t == "pkm_serperior":
        hol_mode, hol_sub = "PKM_120", "ROYAL"
        hol_perf = "👑 LEAF STORM 100% — MỐC 120 TEMPLATE! Serperior đăng quang vương miện lá vàng! 🌿"
        hol_demo = "👑 Leaf Storm Coronation (Boss #120)! Lốc lá ngọc lục bảo & vương miện vàng đã kích hoạt! 🌿"
    else:
        hol_mode, hol_sub, hol_perf, hol_demo = "", "", "", ""
    fx_rows.extend([
        ("CFG_HOLIDAY_MODE",       hol_mode),  # BA27
        ("CFG_HOLIDAY_SUB",        hol_sub),   # BA28
        ("FX_MSG_HOLIDAY_PERFECT", hol_perf),  # BA29
        ("FX_MSG_HOLIDAY_DEMO",    hol_demo),  # BA30
    ])
    for r_idx, (lbl, val) in enumerate(fx_rows):
        ws_calc.write(r_idx, CALC_FX_LBL_COL, lbl)
        if isinstance(val, bool):
            ws_calc.write_boolean(r_idx, CALC_FX_VAL_COL, val)
        elif isinstance(val, (int, float)):
            ws_calc.write_number(r_idx, CALC_FX_VAL_COL, val)
        else:
            ws_calc.write(r_idx, CALC_FX_VAL_COL, val)

    wb.define_name("CFG_FX_ENABLED", f"={cq}!{acell(0, CALC_FX_VAL_COL)}")
    wb.define_name("CFG_THEME_ACCENT", f"={cq}!{acell(1, CALC_FX_VAL_COL)}")
    wb.define_name("CFG_THEME_ACCENT_DARK", f"={cq}!{acell(2, CALC_FX_VAL_COL)}")
    wb.define_name("CFG_THEME_SOFT", f"={cq}!{acell(3, CALC_FX_VAL_COL)}")
    wb.define_name("CFG_THEME_BAR", f"={cq}!{acell(4, CALC_FX_VAL_COL)}")
    wb.define_name("CFG_MAX_STAGE", f"={cq}!{acell(25, CALC_FX_VAL_COL)}")
    return ws_calc


def month_lookup_ref() -> str:
    return f"{qs(CALC_SHEET)}!{rng(0, CALC_MONTH_COL, 11, CALC_MONTH_COL)}"


def year_lookup_ref() -> str:
    return f"{qs(CALC_SHEET)}!{rng(0, CALC_YEAR_COL, 16, CALC_YEAR_COL)}"


def chk_lookup_ref() -> str:
    return f"{qs(CALC_SHEET)}!{acell(0, CALC_CHK_COL)}"


def mood_lookup_ref() -> str:
    return f"{qs(CALC_SHEET)}!{rng(2, CALC_CHK_COL, 4, CALC_CHK_COL)}"


def mood6_lookup_ref() -> str:
    return f"{qs(CALC_SHEET)}!{rng(46, CALC_CHK_COL, 51, CALC_CHK_COL)}"


@dataclass
class Habit:
    name: str
    goal: int | None = None
    p: float = 0.85
    extra: dict = field(default_factory=dict)


@dataclass
class TrackerSpec:
    sheet: str
    habits: list
    month: str = "October"
    year: int = 2026
    seed: int = 7
    label_tag: str = "HABIT TRACKER"
    garden_label: str = "YOUR GARDEN"
    grown_label: str = "THIS MONTH,\nYOU'VE GROWN:"
    habits_label: str = "DAILY HABITS"
    right_labels: tuple = ("GOAL", "DONE", "PROGRESS", "CURRENT\nSTREAK", "LONGEST\nSTREAK")
    right_widths: tuple = (6.4, 8.8, 10.8, 8.8, 8.8)
    extra_cols: list = field(default_factory=list)
    top_right: str = "donut"           # "donut" | "custom"
    day_width: float = 5.6
    name_width: float = 36.5
    img_row_height: float = 58
    habit_row_height: float = 24
    universal: bool = True             # True = Offline/Pro Linked Pictures + Form Checkboxes
    gsheets: bool = False              # True = Google Sheets =IMAGE() + clean styled boolean cells
    pro_mode: bool = False             # True = Pro .xlsm with VBA auto-save
    calc_slot: int = 0                 # 0 for unified 4-tab layout
    fixed_month: int | None = None     # None = editable Month/Year dropdown
    sample_mode: str = "oct"           # "oct" | "sep" | "empty"
    form_rows: int = N_FORM_ROWS       # Form Control checkbox rows when universal=True


@dataclass
class TrackerRefs:
    sheet: str
    q: str
    calc_q: str
    calc_row_base: int
    stage_row: int
    hero_stage_cell: str               # e.g. '_Calc'!$C$14
    month_cell: str
    year_cell: str
    s: dict                            # KPI name -> fully-qualified `_Calc!$C$N` ref
    c_right_end: int
    right_cols: dict
    hero_icon_box: tuple               # (r1, c1, r2, c2) for Monthly Hero Linked Picture
    ticks_2d: list = field(default_factory=list)

    def a(self, key):
        return self.s[key]


def _done_test(ref: str) -> str:
    return f'OR({ref}=TRUE,{ref}="{CHECK_ALT}")'


def build_tracker(wb, styles: Styles, cv: Canvas, spec: TrackerSpec, ws_calc=None) -> TrackerRefs:
    t = cv.t
    ws = cv.ws
    q = qs(spec.sheet)
    cq = qs(CALC_SHEET)
    rb = spec.calc_slot * CALC_STRIDE

    if ws_calc is None:
        ws_calc = init_calc_sheet(wb, active_year=spec.year,
                                  last_loaded_key=f"{spec.year}-{MONTHS_EN.index(spec.month) + 1:02d}",
                                  last_goal_year=spec.year, theme=t)

    # Pure-ASCII Named Anchor for Monthly Tracker (so VBA never hardcodes Vietnamese/emoji tab names!)
    wb.define_name("ANCHOR_TRACKER", f"={q}!$B$3")

    n_right = len(spec.right_labels) + len(spec.extra_cols)
    C_RE = C_R0 + n_right - 1
    rc = {"goal": C_R0, "done": C_R0 + 1, "progress": C_R0 + 2, "cur": C_R0 + 3, "long": C_R0 + 4}
    for i, ec in enumerate(spec.extra_cols):
        rc[ec["key"]] = C_R0 + 5 + i

    # ------------------------------------------------------------------ geometry
    name_w = max(spec.name_width, 38.5) if spec.gsheets else spec.name_width
    day_w = max(spec.day_width, 6.0) if spec.gsheets else spec.day_width
    r_widths = ((7.4, 9.6, 11.4, 10.0, 10.0)
                if (spec.gsheets and spec.right_widths == (6.4, 8.8, 10.8, 8.8, 8.8))
                else spec.right_widths)
    cv.col(0, 2.4)
    cv.col(C_NAME, name_w)
    cv.cols(C_D0, C_D31, day_w)
    cv.col(C_GAP, 1.6)
    for i, w in enumerate(r_widths):
        cv.col(C_R0 + i, w)
    for i, ec in enumerate(spec.extra_cols):
        cv.col(C_R0 + 5 + i, ec.get("width", 9))
    cv.col(C_RE + 1, 2.4)

    cv.row(0, 10)
    cv.row(R_BAND0, 19)
    cv.row(R_BAND0 + 1, 30)        # Dedicated UNMERGED Month cell (B3)
    cv.row(R_BAND0 + 2, 15)        # Helper cue label (B4)
    cv.row(R_BAND0 + 3, 24)        # Dedicated UNMERGED Year cell (B5)
    cv.row(R_BAND0 + 4, 21 if spec.pro_mode else 18)  # Dynamic Live Motivation Pill (B6)
    cv.row(R_BAND0 + 5, 25 if spec.pro_mode else 16)  # Quick-Action Pastel Pill Button Bar (B7) on Pro!
    cv.row(7, 9)
    cv.row(R_IMG, spec.img_row_height)
    for r in (R_DONE, R_NOT, R_PCT):
        cv.row(r, 19)
    cv.row(12, 12)
    cv.row(R_WEEK, 22)
    cv.row(R_WD, 17)
    cv.row(R_DAY, 18)
    for r in range(R_H0, R_H1 + 1):
        cv.row(r, spec.habit_row_height)
    cv.row(R_TOT, 23)
    cv.row(R_TOT + 1, 14)

    # ------------------------------------------------------------------ _Calc block for this sheet
    month_lookup_rng = month_lookup_ref()
    year_lookup_rng = year_lookup_ref()
    chk_lookup_rng = chk_lookup_ref()

    kpi_keys = ["m", "y", "dim", "ref", "hc", "overall", "grown", "perfect",
                "tdone", "tgoal", "best", "avg", "bestcur"]
    kpi_labels = ["MonthNum", "Year", "DaysInMonth", "LastActiveDay", "HabitCount",
                  "Overall%", "GrownDays", "PerfectDays", "TotalDone", "TotalGoal",
                  "BestStreak", "AvgDaily%", "BestCurrent"]
    S = {}
    for idx, (k, lab) in enumerate(zip(kpi_keys, kpi_labels)):
        ws_calc.write(rb + idx, CALC_KPI_COL - 1, f"{spec.sheet}:{lab}")
        S[k] = f"{cq}!{acell(rb + idx, CALC_KPI_COL)}"

    month_cell = acell(R_BAND0 + 1, C_NAME)       # $B$3
    year_cell = acell(R_BAND0 + 3, C_NAME)        # $B$5
    q_names = f"{q}!{rng(R_H0, C_NAME, R_H1, C_NAME)}"
    q_pct_row = f"{q}!{rng(R_PCT, C_D0, R_PCT, C_D31)}"
    q_done_row = f"{q}!{rng(R_DONE, C_D0, R_DONE, C_D31)}"
    q_day_row = f"{q}!{rng(R_DAY, C_D0, R_DAY, C_D31)}"

    def set_kpi(key, formula):
        idx = kpi_keys.index(key)
        ws_calc.write_formula(rb + idx, CALC_KPI_COL, formula)

    if spec.fixed_month is not None:
        ws_calc.write_number(rb + 0, CALC_KPI_COL, spec.fixed_month)
    else:
        set_kpi("m", f"=IFERROR(MATCH({q}!{month_cell},{month_lookup_rng},0),1)")
    set_kpi("y", f"=IFERROR(--{q}!{year_cell},2026)")
    set_kpi("dim", f"=DAY(EOMONTH(DATE({S['y']},{S['m']},1),0))")
    set_kpi("ref", f"=IFERROR(LOOKUP(2,1/({q_done_row}>0),{q_day_row}),0)")
    set_kpi("hc", f'=COUNTIF({q_names},"?*")')
    set_kpi("tdone", f"=SUM({rng(rb + R_H0, CALC_DONEN_COL, rb + R_H1, CALC_DONEN_COL)})")
    set_kpi("tgoal", f"=SUM({rng(rb + R_H0, CALC_GOALN_COL, rb + R_H1, CALC_GOALN_COL)})")
    set_kpi("overall", f"=IFERROR(MIN(1,{S['tdone']}/{S['tgoal']}),0)")
    set_kpi("grown", f'=COUNTIF({q_pct_row},">="&CFG_THR_3)')
    set_kpi("perfect", f'=COUNTIF({q_pct_row},">=1")')
    set_kpi("best", f"=MAX(0,{q}!{rng(R_H0, rc['long'], R_H1, rc['long'])})")
    set_kpi("avg", f'=IFERROR(SUMIFS({q_pct_row},{q_day_row},"<="&{S["ref"]})/{S["ref"]},0)')
    set_kpi("bestcur", f"=MAX(0,{q}!{rng(R_H0, rc['cur'], R_H1, rc['cur'])})")

    # DYNAMIC Monthly Hero Stage Index (FIX 2: driven by real Overall Monthly %!)
    hero_stage_row = rb + CALC_HERO_ROW_OFF
    ws_calc.write(hero_stage_row, CALC_KPI_COL - 1, f"{spec.sheet}:HeroStageIdx")
    ws_calc.write_formula(hero_stage_row, CALC_KPI_COL, stage_formula(S["overall"], t.num_stages))
    hero_stage_cell = f"{cq}!{acell(hero_stage_row, CALC_KPI_COL)}"

    # Daily Stage index row on _Calc (rb + 14, cols B..AF = Day 1..31) -> values 1..7 (or 1..8 for 7-stage)
    stage_row = rb + CALC_STAGE_ROW
    ws_calc.write(stage_row, 0, f"{spec.sheet}:StageIdx(1-{t.hide_stage_val})")
    for k in range(1, 32):
        c_tr = day_col(k)
        c_ca = k  # Col B (1) .. Col AF (31)
        dc = f"{q}!{acell(R_DAY, c_tr)}"
        pc = f"{q}!{acell(R_PCT, c_tr)}"
        st_expr = stage_formula(pc, t.num_stages)[1:]  # strip leading '='
        ws_calc.write_formula(
            stage_row, c_ca,
            f'=IF({dc}="",{t.hide_stage_val},{st_expr})'
        )

    # Overall Donut data on _Calc!E{rb+1}:E{rb+2}
    ws_calc.write_formula(rb + 0, CALC_DONUT_COL, f"={S['overall']}")
    ws_calc.write_formula(rb + 1, CALC_DONUT_COL, f"=1-{S['overall']}")

    # Weekly helpers on _Calc!G..K (rows rb+0..rb+4)
    for w in range(5):
        days = week_days(w)
        c1, c2 = day_col(days[0]), day_col(days[-1])
        hc = CALC_WK_COL0 + w
        ws_calc.write_formula(rb + 0, hc, f"=SUM({q}!{rng(R_DONE, c1, R_DONE, c2)})")
        ws_calc.write_formula(rb + 1, hc, f'={S["hc"]}*COUNT({q}!{rng(R_DAY, c1, R_DAY, c2)})')
        ws_calc.write_formula(rb + 2, hc, f"=IFERROR({cell(rb + 0, hc)}/{cell(rb + 1, hc)},0)")
        ws_calc.write_formula(rb + 3, hc, f"=1-{cell(rb + 2, hc)}")
        ws_calc.write_formula(rb + 4, hc, f"={cell(rb + 1, hc)}-{cell(rb + 0, hc)}")

    # ------------------------------------------------------------------ title card
    ty = t.typo
    en_opt = ty.en_optics
    disp_f = ty.display_en if spec.universal else t.font_title
    caps_f = ty.display_caps if spec.universal else t.font_title
    num_f = ty.num_font if spec.universal else t.font_title
    vn_f = ty.title_vn if spec.universal else t.font_title
    cv.box(R_BAND0, C_NAME, R_BAND1, C_NAME, t.line, fill=t.card)
    tag_f = vn_f if (spec.universal and has_vietnamese(spec.label_tag)) else caps_f
    cv.put(R_BAND0, C_NAME, f"{t.emoji}  {spec.label_tag}", bold=True,
           italic=(ty.caps_italic if spec.universal and tag_f == caps_f else False),
           font_name=(tag_f if spec.universal else None),
           font_size=(9.5 if spec.universal else 8.5),
           align="center", font_color=t.primary_dark, bg_color=t.card)

    month_name_disp = MONTHS_EN[spec.fixed_month - 1] if spec.fixed_month else spec.month
    m_size = min(en_opt.max_month_pt, 17.5 + en_opt.size_delta) if spec.universal else 16
    if spec.universal:
        cv.row(R_BAND0 + 1, 30 + en_opt.rh_boost)
    cv.put(R_BAND0 + 1, C_NAME, month_name_disp, font_name=disp_f, font_size=m_size,
           bold=(en_opt.bold if spec.universal else True),
           italic=(en_opt.italic if spec.universal else False),
           align="center", bg_color=t.soft, font_color=t.ink,
           top=1, top_color=t.primary, bottom=1, bottom_color=t.primary,
           left=1, left_color=t.primary, right=1, right_color=t.primary)

    if spec.fixed_month is not None:
        cv.put(R_BAND0 + 2, C_NAME, f"Tab Tháng {spec.fixed_month:02d} độc lập  •  Năm theo dõi:",
               italic=True, font_size=7.6, align="center", bg_color=t.card, font_color=t.muted)
        cv.put(R_BAND0 + 3, C_NAME, f"={cq}!{acell(0, CALC_STATE_VAL_COL)}", font_name=num_f,
               font_size=14 if spec.universal else 13.5, bold=True, align="center", bg_color=t.soft, font_color=t.ink,
               num_format="0", top=1, top_color=t.primary, bottom=1, bottom_color=t.primary,
               left=1, left_color=t.primary, right=1, right_color=t.primary)
        cv.put(R_BAND0 + 4, C_NAME, f'="Tháng "&{S["m"]}&"/"&{S["y"]}&"  •  "&{S["dim"]}&" ngày"',
               font_size=8.8, bold=True, align="center", bg_color=t.card, font_color=t.primary_dark)
        cue_txt = ("💡 GSheets: Chọn C17:AG36 → Chèn → Hộp kiểm"
                   if spec.gsheets else "✓ Dữ liệu lưu riêng từng tab T01–T12 (0ms)")
        cv.put(R_BAND0 + 5, C_NAME, cue_txt, italic=True, font_size=7.5,
               align="center", bg_color=t.card, font_color=t.muted)
    else:
        cv.put(R_BAND0 + 2, C_NAME, "▲ Tháng (Month)   •   ▼ Năm (Year)", italic=True, font_size=7.8,
               align="center", bg_color=t.card, font_color=t.muted)
        cv.put(R_BAND0 + 3, C_NAME, spec.year, font_name=num_f, font_size=14 if spec.universal else 13.5, bold=True,
               align="center", bg_color=t.soft, font_color=t.ink, num_format="0",
               top=1, top_color=t.primary, bottom=1, bottom_color=t.primary,
               left=1, left_color=t.primary, right=1, right_color=t.primary)
        # Effect 5: Dynamic Live Motivation Pill (B6) with formula-driven text & pastel CF!
        ov = S["overall"]
        if t.slug == "shota_sassy_cat":
            cv.col(C_NAME, 43.5)
            b6_formula = (
                f'=IF({ov}>=0.999,"⚡ Á ĐÙ 100%! SĨ TỚI NÓC!",'
                f'IF({ov}>=0.75,"😜 Ai làm lại bạn nữa! ("&TEXT({ov},"0%")&")",'
                f'IF({ov}>=0.5,"😛 Thấy mùi chăm chỉ rồi đó! ("&TEXT({ov},"0%")&")",'
                f'IF({ov}>=0.25,"😏 Cũng ra gì, chưa tới nửa đâu!",'
                f'IF({ov}>0,"🤨 Mới tick có tí mà đã sĩ!","😐 Tính nằm lướt tới mấy giờ?")))))'
            )
        elif t.slug in ("chii_cloud_dreamland", "hachi_starry_midnight", "usagi_yaha_popart",
                        "momo_velvet_y2k", "kuri_golden_sunset", "rakko_royal_chronicle",
                        "shisa_okinawa_beach", "kani_vintage_manga", "chii_allstars_finale"):
            cv.col(C_NAME, 42.5)
            b6_formula = (
                f'=IF({ov}>=0.999,"{t.emoji} 100% Rực rỡ Grand Finale!",'
                f'IF({ov}>=0.75,"✨ Phong độ cực đỉnh ("&TEXT({ov},"0%")&")",'
                f'IF({ov}>=0.5,"💫 Đã vượt nửa chặng ("&TEXT({ov},"0%")&")",'
                f'IF({ov}>0,"🌱 Đang vào nhịp đẹp ("&TEXT({ov},"0%")&")","{t.emoji} Bắt đầu tick hôm nay nhé!"))))'
            )
        elif t.slug.startswith("pkm_"):
            cv.col(C_NAME, 42.5)
            pkm_b6 = {
                "pkm_pikachu":    ("⚡ 100% Raichu Sạc Đầy!", "⚡ Sét mạnh mẽ", "🔋 Đang tích điện", "⚡ Pichu thức giấc", "⚡ Who's That Pokémon?"),
                "pkm_charmander": ("🔥 100% Charizard Tung Cánh!", "🔥 Lửa cháy bừng", "🌋 Giữ ngọn lửa", "🔥 Nhóm lửa nhỏ", "🔥 Who's That Pokémon?"),
                "pkm_bulbasaur":  ("🌸 100% Venusaur Nở Hoa!", "🌿 Nụ hoa hé sắc", "🌱 Lá xanh vươn cao", "🌱 Gieo hạt mầm", "🌿 Who's That Pokémon?"),
                "pkm_squirtle":   ("🌊 100% Blastoise Thủy Pháo!", "🌊 Sóng lớn dâng cao", "💧 Dòng chảy đều", "💧 Giọt nước đầu", "🌊 Who's That Pokémon?"),
                "pkm_gengar":     ("👻 100% Gengar Làm Chủ Đêm!", "🟣 Bóng ma bứt phá", "🌙 Haunter tỉnh giấc", "👻 Khói tím lan tỏa", "👻 Who's That Pokémon?"),
                "pkm_azumarill":  ("🫧 100% Azumarill Tỏa Sáng!", "✨ Bong bóng lấp lánh", "🫧 Marill vui vẻ", "💧 Bọt nước nhẹ", "🫧 Who's That Pokémon?"),
                "pkm_blissey":    ("💗 100% Blissey Hồi Đầy HP!", "🩺 Năng lượng tràn đầy", "🌸 Chansey chăm sóc", "🥚 Hạt mầm bình an", "💗 Who's That Pokémon?"),
                "pkm_aggron":     ("🛡️ 100% Aggron Giáp Titan!", "⚙️ Rèn thép cực đỉnh", "🔩 Lairon vững chãi", "⚙️ Aron khởi động", "🛡️ Who's That Pokémon?"),
                "pkm_swampert":   ("🧭 100% Swampert Vượt Sóng!", "🌊 Đầm phá bùng nổ", "💧 Marshtomp sẵn sàng", "🌊 Mudkip xuất phát", "🧭 Who's That Pokémon?"),
                "pkm_serperior":  ("👑 100% Serperior Đăng Quang!", "✨ Vương miện lá vàng", "🌿 Servine thanh lịch", "🌱 Snivy vươn mình", "👑 Who's That Pokémon?"),
            }[t.slug]
            b6_formula = (
                f'=IF({ov}>=0.999,"{pkm_b6[0]}",'
                f'IF({ov}>=0.75,"{pkm_b6[1]} ("&TEXT({ov},"0%")&")",'
                f'IF({ov}>=0.5,"{pkm_b6[2]} ("&TEXT({ov},"0%")&")",'
                f'IF({ov}>0,"{pkm_b6[3]} ("&TEXT({ov},"0%")&")","{pkm_b6[4]}"))))'
            )
        else:
            b6_formula = (
                f'=IF({ov}>=0.999,"🌟 100% Đỉnh cao kỷ luật!",'
                f'IF({ov}>=0.75,"🔥 Phong độ rực rỡ ("&TEXT({ov},"0%")&")",'
                f'IF({ov}>=0.5,"🌿 Đã vượt nửa chặng ("&TEXT({ov},"0%")&")",'
                f'IF({ov}>0,"🌱 Khởi động tốt ("&TEXT({ov},"0%")&")","✨ Bắt đầu tick hôm nay nhé!"))))'
            )
        cv.put(R_BAND0 + 4, C_NAME, b6_formula,
               font_size=8.4, bold=True, align="center", bg_color=t.soft, font_color=t.primary_dark)
        ws.conditional_format("B6", {
            "type": "formula", "criteria": f"={ov}>=0.999",
            "format": wb.add_format({"bg_color": "#DCFCE7", "font_color": "#166534", "bold": True}),
            "stop_if_true": True,
        })
        ws.conditional_format("B6", {
            "type": "formula", "criteria": f"={ov}>=0.75",
            "format": wb.add_format({"bg_color": "#FEF3C7", "font_color": "#92400E", "bold": True}),
            "stop_if_true": True,
        })
        ws.conditional_format("B6", {
            "type": "formula", "criteria": f"={ov}>=0.5",
            "format": wb.add_format({"bg_color": t.soft, "font_color": t.primary_dark, "bold": True}),
            "stop_if_true": True,
        })
        ws.conditional_format("B6", {
            "type": "formula", "criteria": f"={ov}=0",
            "format": wb.add_format({"bg_color": t.card, "font_color": t.muted, "bold": False}),
        })
        if spec.pro_mode:
            # Clean button tray for 3 sleek Pro Quick-Action Pastel Pill Buttons (◀ Tháng | Tháng ▶ | ✨ FX: BẬT)!
            cv.put(R_BAND0 + 5, C_NAME, "", align="center", bg_color=t.card)
        else:
            cue_txt = (
                "💡 GSheets: Chạy Script 1-Click bật Checkbox & lưu 12 tháng" if spec.gsheets
                else "✓ Đổi Tháng/Năm động • Bản Offline không Macro"
            )
            cv.put(R_BAND0 + 5, C_NAME, cue_txt, italic=True, font_size=7.4,
                   align="center", bg_color=t.card, font_color=t.muted)
        ws.data_validation(month_cell, {"validate": "list", "source": f"={month_lookup_rng}",
                                        "input_title": "Chọn Tháng (Month)",
                                        "input_message": "Chọn tháng (January–December) → tự lưu tháng cũ & tải tháng mới!"})
        ws.data_validation(year_cell, {"validate": "list", "source": f"={year_lookup_rng}",
                                       "input_title": "Chọn Năm (Year)",
                                       "input_message": "Chọn năm (2024–2040) → tự lưu & tách biệt hoàn toàn từng năm!"})

    # ------------------------------------------------------------------ daily progress chart
    day_row = rng(R_DAY, C_D0, R_DAY, C_D31)
    pct_row = rng(R_PCT, C_D0, R_PCT, C_D31)
    if t.chart_kind == "column":
        ch = wb.add_chart({"type": "column"})
        ch.add_series({
            "name": "% Completed",
            "categories": f"={q}!{day_row}",
            "values": f"={q}!{pct_row}",
            "fill": {"color": t.chart_line},
            "border": {"none": True},
            "gap": 45,
        })
    elif t.chart_kind == "line":
        ch = wb.add_chart({"type": "line"})
        ch.add_series({
            "name": "% Completed",
            "categories": f"={q}!{day_row}",
            "values": f"={q}!{pct_row}",
            "line": {"color": t.chart_line, "width": 2.0},
            "smooth": True,
            "marker": {"type": "circle", "size": 5, "fill": {"color": t.chart_line},
                       "border": {"color": "#FFFFFF", "width": 0.9}},
        })
    else:
        ch = wb.add_chart({"type": "area"})
        ch.add_series({
            "name": "% Completed",
            "categories": f"={q}!{day_row}",
            "values": f"={q}!{pct_row}",
            "fill": {"color": t.chart_fill, "transparency": 45},
            "border": {"none": True},
        })
        ln = wb.add_chart({"type": "line"})
        line_series = {"name": "Trend", "categories": f"={q}!{day_row}", "values": f"={q}!{pct_row}",
                       "line": {"color": t.chart_line, "width": 1.75}}
        if t.chart_markers:
            line_series["marker"] = {"type": "circle", "size": 5, "fill": {"color": t.chart_line},
                                     "border": {"color": "#FFFFFF", "width": 0.75}}
        else:
            line_series["marker"] = {"type": "none"}
        ln.add_series(line_series)
        ch.combine(ln)
    ch.set_title({"name": t.chart_title, "name_font": {"name": t.font, "size": 9, "bold": True,
                                                       "color": t.ink}, "overlay": False})
    ch.set_y_axis({"min": 0, "max": 1, "major_unit": 0.25, "num_format": "0%",
                   "num_font": axis_font(t), "line": {"none": True},
                   "major_gridlines": {"visible": True, "line": {"color": t.line, "width": 0.5,
                                                                  "dash_type": "dash"}}})
    x_ax = {"num_font": axis_font(t, 7.5), "line": {"color": t.line},
            "major_tick_mark": "none", "minor_tick_mark": "none"}
    if t.chart_kind != "column":
        x_ax["position_axis"] = "on_tick"
    ch.set_x_axis(x_ax)
    ch.set_legend({"none": True})
    ch.set_chartarea({"border": {"color": t.line, "width": 0.75}, "fill": {"color": t.card}})
    ch.set_plotarea({"layout": {"x": 0.045, "y": 0.2, "width": 0.94, "height": 0.62}})
    place_chart(cv, ch, R_BAND0, C_D0, R_BAND1, C_D31, pad_x=2, pad_y=3)

    # ------------------------------------------------------------------ top-right card
    if spec.top_right == "donut":
        cv.box(R_BAND0, C_R0, R_BAND1, C_RE, t.line, fill=t.card)
        cv.merge(R_BAND0, C_R0, R_BAND0, C_RE, "MONTHLY PROGRESS", bold=True,
                 font_size=(11 if spec.gsheets else 8.5),
                 align="center", bg_color=t.soft, font_color=t.ink)
        cd1 = C_R0 + 2
        cv.merge(R_BAND0 + 1, C_R0, R_BAND1, cd1, f"={S['overall']}", bold=True, font_size=15,
                 align="center", num_format="0%", bg_color=t.card, font_name=num_f,
                 font_color=t.primary_dark)
        d = donut(wb, f"={cq}!{rng(rb + 0, CALC_DONUT_COL, rb + 1, CALC_DONUT_COL)}",
                  [t.primary, t.donut_rest], hole=70)
        place_chart(cv, d, R_BAND0 + 1, C_R0, R_BAND1, cd1, pad_y=2)
        kc = C_R0 + 3
        stats = [("CHECKS", f'={S["tdone"]}&" / "&{S["tgoal"]}'),
                 ("PERFECT DAYS", f"={S['perfect']}"),
                 ("BEST STREAK", f'="🔥 "&{S["best"]}&" ngày liên tiếp"')]
        for i, (lab, f) in enumerate(stats):
            if i < 2:
                rr = R_BAND0 + 1 + i * 2
                cv.merge(rr, kc, rr, C_RE, lab, font_size=7.5, bold=True, align="center",
                         font_color=t.muted, bg_color=t.card)
                cv.merge(rr + 1, kc, rr + 1, C_RE, f, font_size=12.5 if spec.universal else 12, bold=True, align="center",
                         font_color=t.ink, bg_color=t.card, font_name=num_f)
            else:
                cv.merge(R_BAND0 + 5, kc, R_BAND0 + 5, C_RE, f, font_size=8,
                         align="center", font_color=t.primary_dark, bg_color=t.card, bold=True)

    # ------------------------------------------------------------------ growth row
    cv.box(R_IMG, C_NAME, R_PCT, C_NAME, t.line, fill=t.card)
    g_f = vn_f if (spec.universal and has_vietnamese(spec.garden_label)) else caps_f
    g_sz = 11.5 if spec.universal else 11
    cv.put(R_IMG, C_NAME, f"{t.emoji}  {spec.garden_label}",
           bold=True,
           italic=(ty.caps_italic if (spec.universal and g_f == caps_f) else (ty.title_vn_italic if spec.universal else False)),
           font_size=g_sz, align="center", bg_color=t.card, font_color=t.primary_dark, font_name=g_f)
    for r, lab, is_b in ((R_DONE, "COMPLETED  ✓", True), (R_NOT, "NOT COMPLETED", False), (R_PCT, "% COMPLETED", True)):
        cv.put(r, C_NAME, lab, align="right", font_size=8.5, bold=is_b,
               font_color=t.ink if is_b else t.muted,
               bg_color=t.card, indent=1, top=1 if r == R_DONE else None, top_color=t.line)
    cv.hline(R_IMG, C_D0, C_D31, t.line, where="bottom")

    names_local = rng(R_H0, C_NAME, R_H1, C_NAME)
    for k in range(1, 32):
        c = day_col(k)
        w = (k - 1) // 7
        dc = cell(R_DAY, c, row_abs=True)
        if spec.universal:
            cv.put(R_IMG, c, "", bg_color=t.card, align="center")
        else:
            st_ref = f"{cq}!{acell(stage_row, k)}"
            cv.put(R_IMG, c, f'=IF({dc}="","",INDEX(_Assets!{t.assets_range},{st_ref}))',
                   bg_color=t.card, align="center")
        col_rng = f"{colname(c)}${R_H0 + 1}:{colname(c)}${R_H1 + 1}"
        if spec.pro_mode or spec.gsheets:
            done_f = f'=IF({dc}="","",COUNTIFS({names_local},"?*",{col_rng},TRUE))'
        else:
            done_f = (f'=IF({dc}="","",COUNTIFS({names_local},"?*",{col_rng},TRUE)+'
                      f'COUNTIFS({names_local},"?*",{col_rng},"{CHECK_ALT}"))')
        cv.put(R_DONE, c, done_f,
               align="center", font_size=9, bold=True, bg_color=t.week_tint[w], font_color=t.ink)
        cv.put(R_NOT, c, f'=IF({dc}="","",{S["hc"]}-{cell(R_DONE, c)})', align="center", font_size=9,
               bg_color=t.card, font_color=t.muted)
        cv.put(R_PCT, c, f'=IF({dc}="","",IFERROR({cell(R_DONE, c)}/{S["hc"]},0))', align="center",
               font_size=7.5, num_format="0%", bg_color=t.card, font_color=t.ink)
    cv.grid(R_DONE, C_D0, R_PCT, C_D31, t.line)
    cv.box(R_IMG, C_D0, R_PCT, C_D31, t.line)

    # ------------------------------------------------------------------ DYNAMIC grown hero card (FIX 2!)
    cv.box(R_IMG, C_R0, R_PCT, C_RE, t.line, fill=t.card)
    split = C_R0 + 2
    cv.merge(R_IMG, C_R0, R_IMG, split, spec.grown_label, bold=True, font_size=8.5, align="center",
             text_wrap=True, bg_color=t.hero_header_bg or t.card,
             font_color=t.hero_header_fg or t.ink)
    hero_box = (R_IMG, split + 1, R_IMG, C_RE)
    if spec.universal:
        # COM pastes DYNAMIC Linked Picture bound to Anim_MonthlyHero / Anim_Mnn_Hero here!
        cv.merge(*hero_box, "", align="center", bg_color=t.card)
    else:
        cv.merge(*hero_box,
                 f"=INDEX(_Assets!{t.assets_range},{hero_stage_cell})",
                 align="center", bg_color=t.card)
    cv.merge(R_DONE, C_R0, R_PCT, split, f"={S['grown']}", bold=True, font_size=26, align="center",
             bg_color=t.card, font_color=t.primary_dark, font_name=num_f)
    cv.merge(R_DONE, split + 1, R_PCT, C_RE,
             '="ngày ≥"&TEXT(CFG_THR_3,"0%")&CHAR(10)&"Tháng: "&TEXT(' + S["overall"] + ',"0%")',
             font_size=8.2, bold=True, align="center", text_wrap=True, bg_color=t.card, font_color=t.muted)

    # ------------------------------------------------------------------ week band / headers
    cv.merge(R_WEEK, C_NAME, R_WD, C_NAME, f"{spec.habits_label}", bold=True, font_size=11,
             align="left", indent=1, bg_color=t.primary, font_color=t.on_primary,
             font_name=(ty.body_ui if spec.universal else t.font_title))
    cv.put(R_DAY, C_NAME, f'="Thói quen: "&{S["hc"]}&"   •   Ngày: "&{S["dim"]}', font_size=8.5,
           align="left", indent=1, bg_color=t.soft, font_color=t.ink)
    wd_list = WEEKDAYS_LETTER if t.weekday_style == "letter" else WEEKDAYS_SHORT
    for w in range(5):
        days = week_days(w)
        c1, c2 = day_col(days[0]), day_col(days[-1])
        cv.merge(R_WEEK, c1, R_WEEK, c2, f"WEEK {w + 1}", bold=True,
                 font_size=(11 if spec.gsheets else 9), align="center",
                 bg_color=t.week_head[w], font_color=t.week_on[w])
        for k in days:
            c = day_col(k)
            cv.put(R_WD, c, f'=IF({k}<={S["dim"]},CHOOSE(WEEKDAY(DATE({S["y"]},{S["m"]},{k}),2),{wd_list}),"")',
                   align="center", font_size=8, bg_color=t.week_tint[w], font_color=t.muted)
            cv.put(R_DAY, c, f'=IF({k}<={S["dim"]},{k},"")', align="center", font_size=8.5, bold=False,
                   bg_color=t.week_tint[w], font_color=t.ink)
        cv.vline(c2, R_WEEK, R_TOT, t.line, where="right")

    all_right = list(spec.right_labels) + [ec["label"] for ec in spec.extra_cols]
    for i, lab in enumerate(all_right):
        c = C_R0 + i
        cv.merge(R_WEEK, c, R_DAY, c, lab, bold=True, font_size=7.5, align="center", text_wrap=True,
                 bg_color=t.primary, font_color=t.on_primary)
    for c in range(C_R0, C_RE + 1):
        cv.vline(c, R_WEEK, R_DAY, t.card, where="right")

    # ------------------------------------------------------------------ habit rows
    rnd = random.Random(spec.seed + (100 if spec.sample_mode == "sep" else 0))
    if spec.sample_mode == "oct":
        tick_grid = _sample_matrix_v2(rnd, spec.habits, mode="oct")
    elif spec.sample_mode == "sep":
        tick_grid = _sample_matrix_v2(rnd, spec.habits, mode="sep")
    else:
        tick_grid = [[False] * 31 for _ in range(len(spec.habits))]

    full_ticks_20 = [tick_grid[i] if i < len(tick_grid) else [False] * 31 for i in range(N_HABITS)]

    for i in range(N_HABITS):
        r = R_H0 + i
        h = spec.habits[i] if i < len(spec.habits) else None
        X = r + 1
        r_calc = rb + r
        X_calc = r_calc + 1
        cv.put(r, C_NAME, h.name if h else "", bold=True, align="left", indent=1, bg_color=t.card,
               font_color=t.ink, font_size=10)
        ticks = full_ticks_20[i]
        for k in range(1, 32):
            c = day_col(k)
            w = (k - 1) // 7
            # ALL 20 habit rows get colorful Excel Native Cell Checkboxes matching each Week's signature palette!
            cv.checkbox(r, c, ticks[k - 1], align="center", font_size=11.5,
                        font_color=t.week_check[w], bg_color=t.card)

        # Running streak matrix on _Calc (cols B..AF = 1..31, row = r_calc)
        for k in range(1, 32):
            tr_ref = f"{q}!{cell(r, day_col(k))}"
            prev = "0" if k == 1 else cell(r_calc, k - 1)
            if spec.pro_mode or spec.gsheets:
                if k <= 28:
                    ws_calc.write_formula(r_calc, k, f'=IF({tr_ref}=TRUE,{prev}+1,0)')
                else:
                    ws_calc.write_formula(r_calc, k, f'=IF(AND({k}<={S["dim"]},{tr_ref}=TRUE),{prev}+1,0)')
            else:
                ws_calc.write_formula(r_calc, k, f'=IF(AND({k}<={S["dim"]},{_done_test(tr_ref)}),{prev}+1,0)')

        run_calc = f"{cq}!$B{X_calc}:$AF{X_calc}"
        nm_q = f"{q}!${colname(C_NAME)}{X}"
        goal_q = f"{q}!${colname(rc['goal'])}{X}"
        ws_calc.write_formula(r_calc, CALC_DONEN_COL, f'=IF({nm_q}="",0,COUNTIF($B{X_calc}:$AF{X_calc},">0"))')
        ws_calc.write_formula(r_calc, CALC_GOALN_COL, f'=IF({nm_q}="",0,IF({goal_q}="",{S["dim"]},MIN({goal_q},{S["dim"]})))')

        nm = f"${colname(C_NAME)}{X}"
        dn = f"{cq}!$AG{X_calc}"
        gn = f"{cq}!$AH{X_calc}"
        cv.put(r, rc["goal"], h.goal if (h and h.goal) else "", align="center", font_color=t.muted,
               bg_color=t.card, font_size=9, num_format="0")
        cv.put(r, rc["done"], f'=IF({nm}="","",{dn}&" / "&{gn})', align="center", font_size=9,
               bg_color=t.card, font_color=t.ink)
        cv.put(r, rc["progress"], f'=IF({nm}="","",IFERROR(MIN(1,{dn}/{gn}),0))', align="center",
               font_size=8.5, num_format="0%", bg_color=t.card, font_color=t.ink, bold=True)
        ref_day = S["ref"]
        idx_f = lambda off: f"INDEX({run_calc},{ref_day}{off})"
        cv.put(r, rc["cur"], f'=IF({nm}="","",IFERROR(IF({ref_day}=0,0,IF({idx_f("")}>0,{idx_f("")},'
                             f'IF({ref_day}>1,{idx_f("-1")},0))),0))',
               align="center", font_size=10, bold=True, bg_color=t.card, font_color=t.ink, num_format="0")
        cv.put(r, rc["long"], f'=IF({nm}="","",MAX({run_calc}))', align="center", font_size=10, bold=True,
               bg_color=t.card, font_color=t.ink, num_format="0")
        for ec in spec.extra_cols:
            c = rc[ec["key"]]
            if ec["kind"] == "input":
                cv.put(r, c, h.extra.get(ec["key"], "") if h else ec.get("blank", ""), align="center",
                       font_size=9, bg_color=t.card, font_color=t.muted, num_format=ec.get("fmt", "General"))
            else:
                f = ec["formula"].format(r=X, nm=nm, dn=dn, gn=gn,
                                         **{k2: f"${colname(v)}{X}" for k2, v in rc.items()})
                cv.put(r, c, f, align="center", font_size=9.5, bold=True, bg_color=t.card, font_color=t.ink,
                       num_format=ec.get("fmt", "General"))

    cv.grid(R_H0, C_NAME, R_H1, C_D31, t.line)
    cv.grid(R_H0, C_R0, R_H1, C_RE, t.line)
    for k in (7, 14, 21, 28):
        cv.vline(day_col(k), R_H0, R_H1, t.week_head[(k - 1) // 7], where="right")

    # totals row
    cv.put(R_TOT, C_NAME, "TOTAL  •  TỔNG KẾT", bold=True, font_size=9, align="left", indent=1,
           bg_color=t.soft, font_color=t.ink)
    for k in range(1, 32):
        c = day_col(k)
        cv.put(R_TOT, c, f'=IF({cell(R_DAY, c, row_abs=True)}="","",{cell(R_DONE, c)})', align="center",
               font_size=8, bg_color=t.soft, font_color=t.muted)
    cv.put(R_TOT, rc["goal"], f"={S['tgoal']}", align="center", bold=True, font_size=9, bg_color=t.soft)
    cv.put(R_TOT, rc["done"], f'={S["tdone"]}&" / "&{S["tgoal"]}', align="center", bold=True, font_size=9,
           bg_color=t.soft)
    cv.put(R_TOT, rc["progress"], f"={S['overall']}", align="center", bold=True, font_size=9,
           bg_color=t.soft, num_format="0%")
    cv.put(R_TOT, rc["cur"], f"={S['bestcur']}", align="center", bold=True, font_size=9, bg_color=t.soft)
    cv.put(R_TOT, rc["long"], f"={S['best']}", align="center", bold=True, font_size=9, bg_color=t.soft)
    for ec in spec.extra_cols:
        if ec.get("total"):
            cv.put(R_TOT, rc[ec["key"]], ec["total"].format(r1=R_H0 + 1, r2=R_H1 + 1,
                                                            col=colname(rc[ec["key"]])),
                   align="center", bold=True, font_size=9, bg_color=t.soft, num_format=ec.get("fmt", "General"))
        else:
            cv.put(R_TOT, rc[ec["key"]], "", bg_color=t.soft)
    cv.hline(R_TOT, C_NAME, C_D31, t.primary, where="top")
    cv.hline(R_TOT, C_R0, C_RE, t.primary, where="top")
    cv.box(R_WEEK, C_NAME, R_TOT, C_D31, t.line)
    cv.box(R_WEEK, C_R0, R_TOT, C_RE, t.line)

    # ------------------------------------------------------------------ conditional formats
    # v3.6 Turbo CF Optimization: Days 1..28 NEVER disappear in any month!
    # Scope out-of-month hiding CF strictly to Days 29..31 (AE:AG = 3 cols instead of 31 -> 10x faster!).
    c_d29 = day_col(29)
    body_tail = rng(R_H0, c_d29, R_H1, C_D31, absolute=False)
    day_hdr_tail = f"{colname(c_d29)}${R_DAY + 1}"
    ws.conditional_format(body_tail, {"type": "formula", "criteria": f'={day_hdr_tail}=""',
                                      "format": wb.add_format({"bg_color": t.page, "font_color": t.page}),
                                      "stop_if_true": True})
    for w in range(5):
        days = week_days(w)
        a = rng(R_H0, day_col(days[0]), R_H1, day_col(days[-1]), absolute=False)
        tl = cell(R_H0, day_col(days[0]))
        chk_bg = t.check_fill_override or checked_pastel_bg(t.week_head[w], t.week_tint[w])
        cf_props = {"bg_color": chk_bg, "font_color": t.week_check[w]}
        if spec.gsheets:
            cf_props["bold"] = True
        if spec.pro_mode or spec.gsheets:
            # Fast native cell-value equality (== TRUE) — 1 rule per week color, ZERO formula CF lag!
            ws.conditional_format(a, {"type": "cell", "criteria": "==", "value": True,
                                      "format": wb.add_format(cf_props)})
        else:
            ws.conditional_format(a, {"type": "formula", "criteria": f'=OR({tl}=TRUE,{tl}="{CHECK_ALT}")',
                                      "format": wb.add_format(cf_props)})
    for r in (R_WD, R_DAY, R_DONE, R_NOT, R_PCT, R_TOT):
        ws.conditional_format(rng(r, c_d29, r, C_D31, absolute=False),
                              {"type": "formula", "criteria": f'={day_hdr_tail}=""',
                               "format": wb.add_format({"bg_color": t.page}), "stop_if_true": True})
    if t.pct_traffic_light:
        # Traffic-Light % Completed Heatmap (Ref 15 Mocha Sunflower): >=75% Emerald, 50-74% Amber, <50% Coral
        pct_tl = cell(R_PCT, C_D0)
        ws.conditional_format(pct_row, {"type": "formula", "criteria": f'=AND({pct_tl}<>"",{pct_tl}>=0.75)',
                                        "format": wb.add_format({"bg_color": "#A7F3D0", "font_color": "#065F46", "bold": True})})
        ws.conditional_format(pct_row, {"type": "formula", "criteria": f'=AND({pct_tl}<>"",{pct_tl}>=0.5,{pct_tl}<0.75)',
                                        "format": wb.add_format({"bg_color": "#FDE68A", "font_color": "#92400E", "bold": True})})
        ws.conditional_format(pct_row, {"type": "formula", "criteria": f'=AND({pct_tl}<>"",{pct_tl}>0,{pct_tl}<0.5)',
                                        "format": wb.add_format({"bg_color": "#FECACA", "font_color": "#991B1B", "bold": True})})
    else:
        ws.conditional_format(pct_row, {"type": "3_color_scale", "min_type": "num", "min_value": 0,
                                        "mid_type": "num", "mid_value": 0.5, "max_type": "num", "max_value": 1,
                                        "min_color": t.card, "mid_color": t.week_tint[0], "max_color": t.bar})
    prog = rng(R_H0, rc["progress"], R_H1, rc["progress"])
    ws.conditional_format(prog, {"type": "data_bar", "bar_color": t.bar, "bar_solid": True,
                                 "min_type": "num", "min_value": 0, "max_type": "num", "max_value": 1,
                                 "bar_border_color": t.bar})
    streak = rng(R_H0, rc["cur"], R_H1, rc["long"])
    ws.conditional_format(streak, {"type": "3_color_scale", "min_type": "num", "min_value": 0,
                                   "mid_type": "num", "mid_value": 10, "max_type": "num", "max_value": 25,
                                   "min_color": t.streak_lo, "mid_color": t.streak_mid,
                                   "max_color": t.streak_hi})
    ws.conditional_format(streak, {"type": "cell", "criteria": ">=", "value": 16,
                                   "format": wb.add_format({"font_color": "#FFFFFF", "bold": True})})
    ws.data_validation(rng(R_H0, rc["goal"], R_H1, rc["goal"]),
                       {"validate": "integer", "criteria": "between", "minimum": 0, "maximum": 31,
                        "input_title": "Mục tiêu (ngày)", "input_message": "Số ngày muốn hoàn thành trong tháng. Bỏ trống = cả tháng.",
                        "error_title": "Mục tiêu không hợp lệ", "error_message": "Nhập số từ 0 đến 31."})
    ws.data_validation(rng(R_H0, C_NAME, R_H1, C_NAME),
                       {"validate": "any", "input_title": "Tên thói quen",
                        "input_message": "Gõ tên thói quen mới — công thức, checkbox & streak đã được nối sẵn!"})

    # Register user-editable input ranges for Pro UserInterfaceOnly sheet protection
    # (ALL headers, KPIs, COMPLETED/NOT/%, TOTAL row 37, Progress, Streaks stay LOCKED!)
    cv.unlock(R_BAND0 + 1, C_NAME)              # B3 (Month dropdown)
    cv.unlock(R_BAND0 + 3, C_NAME)              # B5 (Year dropdown)
    cv.unlock(R_H0, C_NAME, R_H1, C_NAME)       # B17:B36 (Habit names)
    cv.unlock(R_H0, C_D0, R_H1, C_D31)          # C17:AG36 (Checkbox grid ONLY — row 37 LOCKED!)
    cv.unlock(R_H0, rc["goal"], R_H1, rc["goal"])  # AI17:AI36 (Goal column)
    for ec in spec.extra_cols:
        if ec["kind"] == "input":
            cv.unlock(R_H0, rc[ec["key"]], R_H1, rc[ec["key"]])

    ws.hide_gridlines(2)
    ws.set_zoom(85)
    ws.freeze_panes(0, 2)
    ws.set_tab_color(t.primary)
    ws.set_landscape()
    ws.set_paper(9)
    ws.fit_to_pages(1, 0)
    ws.set_margins(0.3, 0.3, 0.4, 0.4)

    return TrackerRefs(sheet=spec.sheet, q=q, calc_q=cq, calc_row_base=rb, stage_row=stage_row,
                       hero_stage_cell=hero_stage_cell, month_cell=month_cell, year_cell=year_cell,
                       s=S, c_right_end=C_RE, right_cols=rc, hero_icon_box=hero_box,
                       ticks_2d=full_ticks_20)


def _sample_matrix_v2(rnd: random.Random, habits: list, mode: str = "oct"):
    """Pre-populate varied, inspiring habit data showcasing all 6 growth stages."""
    n = len(habits)
    if n == 0:
        return []
    if mode == "sep":
        # 26 active days in September (30 days total), ~74% monthly completion -> distinct from Oct!
        wave = [
            0.88, 1.00, 0.75, 0.88, 1.00, 0.62, 0.50,
            1.00, 1.00, 0.88, 0.75, 0.88, 1.00, 1.00,
            0.75, 0.88, 1.00, 0.62, 0.88, 1.00, 1.00,
            0.88, 0.75, 0.88, 1.00, 0.88, 0.0, 0.0, 0.0, 0.0, 0.0,
        ]
    else:
        # 22 active days in October (~65% monthly completion -> Monthly Hero shows living Stage 3/4, NOT frozen Stage 5!)
        wave22 = [
            1.00, 1.00, 0.88, 0.75, 0.62, 0.38, 0.75,
            0.88, 1.00, 1.00, 0.88, 1.00, 0.75, 0.88,
            1.00, 0.50, 0.18, 0.62, 0.88, 1.00, 1.00,
            1.00,
        ]
        shift = rnd.randint(0, 3)
        wave = wave22[:2] + wave22[2 + shift:20] + wave22[2:2 + shift] + wave22[20:]
        wave = wave + [0.0] * (31 - len(wave))

    order = sorted(range(n), key=lambda i: (-habits[i].p, rnd.random()))
    grid = [[False] * 31 for _ in range(n)]
    for d, ratio in enumerate(wave):
        if ratio <= 0:
            k = 0
        elif ratio >= 0.99:
            k = n
        else:
            k = max(1, min(n - 1, int(round(ratio * n))))
        scored = sorted(
            range(n),
            key=lambda i: (habits[i].p + rnd.uniform(-0.18, 0.18) + (0.18 if i == order[0] else 0)),
            reverse=True,
        )
        for idx in scored[:k]:
            grid[idx][d] = True
    return grid


def compute_month_summary_py(habits: list[Habit], ticks_20: list[list[bool]], year: int, month: int) -> dict:
    """Compute exact summary metrics matching Excel formulas (used to pre-seed _Database & _YearHistory)."""
    import calendar
    dim = calendar.monthrange(year, month)[1]
    n_active = len(habits)
    total_done = 0
    total_goal = 0
    best_streak = 0
    for i, h in enumerate(habits):
        row = ticks_20[i]
        eff_goal = min(h.goal, dim) if h.goal else dim
        total_goal += eff_goal
        run = 0
        for d in range(dim):
            if row[d]:
                total_done += 1
                run += 1
                if run > best_streak:
                    best_streak = run
            else:
                run = 0
    grown_days = 0
    perfect_days = 0
    if n_active > 0:
        for d in range(dim):
            done_d = sum(1 for i in range(n_active) if ticks_20[i][d])
            pct_d = done_d / n_active
            if pct_d >= 0.75:
                grown_days += 1
            if pct_d >= 0.999:
                perfect_days += 1
    overall = min(1.0, total_done / total_goal) if total_goal > 0 else 0.0
    return {
        "key": f"{year:04d}-{month:02d}",
        "year": year, "month": month,
        "completed": total_done, "total_goal": total_goal,
        "overall": overall, "grown_days": grown_days,
        "perfect_days": perfect_days, "best_streak": best_streak,
    }
