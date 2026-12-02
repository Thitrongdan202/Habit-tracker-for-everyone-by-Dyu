"""
excel_builder.py — Version 2.1 unified workbook builder for ALL 10 Habit Tracker templates
across ALL 3 editions:

  1. `pro_xlsm`:    Base staged in `_build_tmp/pro/` -> COM-compiled with `modHabitState.bas` +
                    Linked Pictures + Form Checkboxes into `templates/pro_macro/01..10_*_Pro.xlsm`
  2. `offline_12m`: Base staged in `_build_tmp/offline/` -> COM-compiled (12 tabs T01..T12,
                    ZERO macros, Linked Pictures + Form Checkboxes) into
                    `templates/excel_universal_offline/01..10_*.xlsx`
  3. `gsheets`:     Directly compiled (12 tabs T01..T12, dynamic `=IMAGE()` on `main`,
                    clean styled boolean grids + 1-click setup tip) into
                    `templates/google_sheets_edition/01..10_*.xlsx`
"""
from __future__ import annotations

import json
import random
import sys
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Callable

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

import xlsxwriter

from hx.core import Theme, Styles, Canvas, acell, colname, MONTHS_EN
from hx.typography import THEME_TYPOGRAPHY, get_typography


def _addon_holiday_weekly(wb, cv, tr, _seed):
    add_cactus_weekly_strip(wb, cv, tr)


def _addon_holiday_minimal(wb, cv, tr, _seed):
    add_sakura_minimalist_bar(wb, cv, tr)


def _addon_shota_sassy_cat(wb, cv, tr, _seed):
    add_shota_sassy_cat_block(wb, cv, tr)


def _addon_chiikawa_finale(wb, cv, tr, _seed):
    add_chiikawa_finale_block(wb, cv, tr)


def _addon_pokemon_final(wb, cv, tr, _seed):
    add_pokemon_final_block(wb, cv, tr)
from hx.guide import build_guide, GUIDE_SHEET
from hx.tracker import (Habit, TrackerSpec, TrackerRefs, build_tracker, init_calc_sheet,
                        _sample_matrix_v2, CALC_SHEET, R_IMG, R_TOT, day_col,
                        N_FORM_ROWS, N_FORM_ROWS_12M)
from hx.annual import (build_yearly_goals_v21, build_annual_achievements_sheet,
                       build_database_sheet, build_year_history_sheet,
                       YEARLY_GOALS_SHEET, ANNUAL_SHEET, ASSETS_SHEET)
from hx.addons import (add_cactus_weekly_strip, add_rainbow_bottom_blocks,
                       add_wellness_mood_block, add_focus_rank_top_card,
                       add_sakura_study_block, add_ocean_fitness_block,
                       add_matcha_routine_block, add_aurora_rpg_top_card,
                       add_dream_house_notes_block, add_wildflower_mood_row,
                       add_plum_oak_master_panels, add_alpaca_mini_panel,
                       add_royal_cat_cash_panel, add_top_habits_rank_panel,
                       add_dog_companion_panel, add_sakura_minimalist_bar,
                       add_mochi_cat_mood_suite, add_bunny_sticker_pop_panel,
                       add_milk_mocha_donuts_panel, add_digimon_crest_panel,
                       add_capybara_avocado_block, add_capybara_onsen_block,
                       add_capybara_pip_puddle_block, add_capybara_boba_pond_block,
                       add_capybara_bookworm_block, add_capybara_lofi_picnic_block,
                       add_capybara_foodie_block, add_capybara_dino_hoodie_block,
                       add_capybara_apple_orchard_block, add_capybara_pink_chill_block,
                       add_capybara_fairy_party_block, add_capybara_selfcare_block,
                       add_capybara_traveler_block,
                       add_loopy_red_bow_block, add_loopy_taiyaki_block,
                       add_loopy_piggy_cafe_block, add_loopy_sauna_sheep_block,
                       add_loopy_honey_bee_block, add_loopy_poolside_duck_block,
                       add_loopy_fluffy_commuter_block, add_loopy_panda_study_block,
                       add_loopy_ruffle_sleep_block, add_loopy_hair_roller_block,
                       add_lotso_strawberry_block, add_lotso_milk_cafe_block,
                       add_lotso_flower_crown_block, add_lotso_overalls_block,
                       add_lotso_lofi_block, add_lotso_mood_detox_block,
                       add_lotso_sweet_dreams_block, add_lotso_daisy_glow_block,
                       add_lotso_bunny_selfcare_block, add_lotso_gift_box_block,
                       add_shota_sassy_cat_block, add_chiikawa_finale_block,
                       add_pokemon_final_block)
from hx.daily_tasks import build_daily_tasks_sheet, DAILY_TASKS_SHEET
from hx.extras import (build_reflection_notes_sheet, build_rainbow_analytics_sheet,
                       build_monthly_budget_sheet, build_life_overview_sheet,
                       build_gratitude_sheet, build_milestones_sheet,
                       build_sakura_course_sheet, build_ocean_hall_of_fame_sheet,
                       build_matcha_weekly_review_sheet, build_aurora_character_sheet)

BUILD_TMP = ROOT / "_build_tmp"
GSHEETS_DIR = ROOT / "templates" / "google_sheets_edition"


def add_assets_placeholder(wb, styles: Styles):
    """Hidden `_Assets` sheet holding 6 (`B2:B7` + blank `B8`) or 7 (`B2:B8` + blank `B9`) sprite slots."""
    t = styles.t
    ws = wb.add_worksheet(ASSETS_SHEET)
    ws.hide_gridlines(2)
    ws.set_column(0, 0, 28)
    ws.set_column(1, 1, 12.2)
    ws.set_column(2, 2, 56)
    hdr = wb.add_format({"font_name": t.font, "font_size": 10, "bold": True,
                         "bg_color": t.primary, "font_color": t.on_primary,
                         "align": "center", "valign": "vcenter"})
    lab = wb.add_format({"font_name": t.font, "font_size": 9.5, "bold": True,
                         "bg_color": t.soft, "font_color": t.ink,
                         "align": "center", "valign": "vcenter"})
    slot = wb.add_format({"bg_color": t.card})
    tip = wb.add_format({"font_name": t.font, "font_size": 9, "font_color": t.muted,
                         "bg_color": t.page, "valign": "vcenter", "text_wrap": True})

    ws.set_row(0, 26)
    ws.write(0, 0, "STAGE", hdr)
    if t.num_stages == 8:
        ws.write(0, 1, "SPRITE (B2:B9)", hdr)
        ws.write(0, 2, "HƯỚNG DẪN TỰ ĐỔI 8 ẢNH TIẾN HÓA DIGIMON ULTRA (v4.2)", hdr)
        names = t.stage_names or [f"Stage {i}" for i in range(8)]
        pcts = ["0%", "1%–14%", "15%–29%", "30%–49%", "50%–69%", "70%–84%", "85%–99%", "100% ✨"]
        stage_notes = [
            (f"Stage {i} ({pcts[i]})", f"{names[i]} — Dán ảnh giai đoạn {i} vào B{2 + i}")
            for i in range(8)
        ] + [
            ("(Ô trống ngoài tháng)", "GIỮ NGUYÊN Ô TRẮNG B10 — dùng để ẩn ngày 29/30/31 ở tháng ngắn"),
        ]
    elif t.num_stages == 7:
        ws.write(0, 1, "SPRITE (B2:B8)", hdr)
        ws.write(0, 2, "HƯỚNG DẪN TỰ ĐỔI 7 ẢNH TIẾN HÓA DIGIMON (v4.2)", hdr)
        names = t.stage_names or [f"Stage {i}" for i in range(7)]
        pcts = ["0%", "1%–19%", "20%–39%", "40%–59%", "60%–79%", "80%–99%", "100% ✨"]
        stage_notes = [
            (f"Stage {i} ({pcts[i]})", f"{names[i]} — Dán ảnh giai đoạn {i} vào B{2 + i}")
            for i in range(7)
        ] + [
            ("(Ô trống ngoài tháng)", "GIỮ NGUYÊN Ô TRẮNG B9 — dùng để ẩn ngày 29/30/31 ở tháng ngắn"),
        ]
    else:
        ws.write(0, 1, "SPRITE (B2:B7)", hdr)
        ws.write(0, 2, "HƯỚNG DẪN TỰ ĐỔI ẢNH HOẠT ẢNH (v4.2)", hdr)
        stage_notes = [
            ("Stage 0 (0%)", "Chưa tick thói quen nào — Dán ảnh nền trống vào B2"),
            ("Stage 1 (1%–24%)", "Khởi động — Dán ảnh giai đoạn 1 vào B3"),
            ("Stage 2 (25%–49%)", "Đang phát triển — Dán ảnh giai đoạn 2 vào B4"),
            ("Stage 3 (50%–74%)", "Ổn định — Dán ảnh giai đoạn 3 vào B5"),
            ("Stage 4 (75%–99%)", "Sắp hoàn thành — Dán ảnh giai đoạn 4 vào B6"),
            ("Stage 5 (100% ✨)", "Hoàn hảo 100% — Dán ảnh đỉnh cao vào B7"),
            ("(Ô trống ngoài tháng)", "GIỮ NGUYÊN Ô TRẮNG B8 — dùng để ẩn ngày 29/30/31 ở tháng ngắn"),
        ]
    for i, (st, note) in enumerate(stage_notes):
        r = 1 + i
        ws.set_row(r, 68)
        ws.write(r, 0, st, lab)
        ws.write_blank(r, 1, None, slot)
        ws.write(r, 2, note, tip)
    return ws


def add_gsheets_assets_sheet(wb, styles: Styles):
    """Hidden `_Assets` sprite cache for Google Sheets Edition:
    holds ONLY the 6-8 unique `=IMAGE("https://.../stage_X.png", 1)` formulas in B2:B(1+N)
    plus an empty hide slot at B(2+N) so all 50+ sprite displays use instant `=INDEX(_Assets!...)`!"""
    t = styles.t
    ws = wb.add_worksheet(ASSETS_SHEET)
    ws.hide_gridlines(2)
    ws.set_column(0, 0, 26)
    ws.set_column(1, 1, 14)
    ws.set_column(2, 2, 62)
    hdr = wb.add_format({"font_name": t.font, "font_size": 10, "bold": True,
                         "bg_color": t.primary, "font_color": t.on_primary,
                         "align": "center", "valign": "vcenter"})
    lab = wb.add_format({"font_name": t.font, "font_size": 10, "bold": True,
                         "bg_color": t.soft, "font_color": t.ink,
                         "align": "center", "valign": "vcenter"})
    slot = wb.add_format({"font_name": t.font, "font_size": 10, "bg_color": t.card,
                          "align": "center", "valign": "vcenter"})
    tip = wb.add_format({"font_name": t.font, "font_size": 10, "font_color": t.muted,
                         "bg_color": t.page, "valign": "vcenter", "text_wrap": True})

    ws.set_row(0, 26)
    ws.write(0, 0, "STAGE", hdr)
    ws.write(0, 1, f"SPRITE CACHE (B2:B{1 + t.num_stages})", hdr)
    ws.write(0, 2, "GOOGLE SHEETS IMAGE CACHE (6-8 URLs -> INDEX LOOKUP)", hdr)

    names = t.stage_names or [f"Stage {i}" for i in range(t.num_stages)]
    for i in range(t.num_stages):
        r = 1 + i
        url = f"{t.img_base}stage_{i}.png"
        ws.set_row(r, 68)
        ws.write(r, 0, f"Stage {i} ({names[i]})", lab)
        ws.write_formula(r, 1, f'=IMAGE("{url}",1)', slot)
        ws.write(r, 2, url, tip)

    # Trailing blank cell at B(2+num_stages) for out-of-month hidden days (Feb 29/30/31)
    r_blank = 1 + t.num_stages
    ws.set_row(r_blank, 28)
    ws.write(r_blank, 0, "(Blank / Hide Day)", lab)
    ws.write(r_blank, 1, "", slot)
    ws.write(r_blank, 2, "GIỮ NGUYÊN Ô TRỐNG — dùng để ẩn ngày 29/30/31 ở tháng ngắn", tip)

    # Optional Animated S5 GIF reference row for Holiday themes (#81-#95, leaves B2:B7 PNG & B8 blank!)
    if t.slug.startswith("xmas_") or t.slug.startswith("ny_"):
        gif_base = t.img_base.rsplit("/assets/", 1)[0] + "/assets/previews/holiday/"
        ws.set_row(r_blank + 1, 28)
        ws.write(r_blank + 1, 0, "Optional S5 GIF", lab)
        ws.write(r_blank + 1, 1, "", slot)
        ws.write(r_blank + 1, 2, f"Tùy chọn thay B7 bằng ảnh GIF động: {gif_base}<num>_{t.slug}_fx.gif", tip)
    elif t.slug in (
        "chii_cloud_dreamland", "hachi_starry_midnight", "usagi_yaha_popart",
        "momo_velvet_y2k", "kuri_golden_sunset", "rakko_royal_chronicle",
        "shisa_okinawa_beach", "kani_vintage_manga", "chii_allstars_finale",
    ):
        ban_url = f"{t.img_base}banner_hd.png"
        ws.set_row(r_blank + 1, 56)
        ws.write(r_blank + 1, 0, "HD Banner Wallpaper", lab)
        ws.write_formula(r_blank + 1, 1, f'=IMAGE("{ban_url}",1)', slot)
        ws.write(r_blank + 1, 2, ban_url, tip)

    ws.hide()
    return ws


@dataclass
class TemplateDef:
    stem: str
    short_key: str
    theme: Theme
    tracker_name: str
    habits: list[Habit]
    seed: int
    label_tag: str
    garden_label: str
    grown_label: str
    right_labels: tuple = ("GOAL", "DONE", "PROGRESS", "CURRENT\nSTREAK", "LONGEST\nSTREAK")
    top_right: str = "donut"
    extra_cols: list = field(default_factory=list)
    bonus_tab_docs: list = field(default_factory=list)
    tracker_capture_range: str = "A1:AN38"
    addon_fn: Callable | None = None
    extra_fn: Callable | None = None
    extra_captures: list = field(default_factory=list)


# ---- Template-specific addon & extra sheet callbacks ----------------------- #
def _addon_cactus(wb, cv, tr, seed):
    add_cactus_weekly_strip(wb, cv, tr)
    return None

def _addon_dream_house(wb, cv, tr, seed):
    add_dream_house_notes_block(wb, cv, tr)
    return None

def _addon_wildflower(wb, cv, tr, seed):
    add_wildflower_mood_row(wb, cv, tr, seed)
    return None

def _addon_plum_oak(wb, cv, tr, seed):
    add_plum_oak_master_panels(wb, cv, tr)
    return None

def _addon_alpaca_budget(wb, cv, tr, seed):
    add_alpaca_mini_panel(wb, cv, tr, kind="budget")
    return None

def _addon_alpaca_selfcare(wb, cv, tr, seed):
    add_alpaca_mini_panel(wb, cv, tr, kind="selfcare")
    return None

def _addon_alpaca_savings(wb, cv, tr, seed):
    add_alpaca_mini_panel(wb, cv, tr, kind="savings")
    return None

def _addon_royal_cat_cash(wb, cv, tr, seed):
    add_royal_cat_cash_panel(wb, cv, tr)
    return None

def _addon_ginger_rank(wb, cv, tr, seed):
    add_top_habits_rank_panel(wb, cv, tr, kind="ginger")
    return None

def _addon_candy_rank(wb, cv, tr, seed):
    add_top_habits_rank_panel(wb, cv, tr, kind="candy")
    return None

def _addon_shiba(wb, cv, tr, seed):
    add_dog_companion_panel(wb, cv, tr, kind="shiba")
    return None

def _addon_akita(wb, cv, tr, seed):
    add_dog_companion_panel(wb, cv, tr, kind="akita")
    return None

def _extra_cactus(wb, styles, tr, addon_ref, universal, gsheets):
    build_reflection_notes_sheet(wb, styles, tr)
    return {}

def _addon_rainbow(wb, cv, tr, seed):
    add_rainbow_bottom_blocks(wb, cv, tr)
    return None

def _extra_rainbow(wb, styles, tr, addon_ref, universal, gsheets):
    build_rainbow_analytics_sheet(wb, styles, tr)
    return {}

def _extra_botanical(wb, styles, tr, addon_ref, universal, gsheets):
    b_refs = build_monthly_budget_sheet(wb, styles, universal=universal, gsheets=gsheets)
    build_life_overview_sheet(wb, styles, tr, b_refs)
    return b_refs.get("checkboxes", {})

def _addon_lavender(wb, cv, tr, seed):
    return add_wellness_mood_block(wb, cv, tr, seed=seed)

def _extra_lavender(wb, styles, tr, addon_ref, universal, gsheets):
    gr = build_gratitude_sheet(wb, styles, tr, addon_ref, universal=universal, gsheets=gsheets)
    return gr.get("checkboxes", {})

def _addon_focus(wb, cv, tr, seed):
    xp_col = tr.right_cols["xp_tot"]
    total_xp_local = acell(R_TOT, xp_col)
    add_focus_rank_top_card(wb, cv, tr, total_xp_local)
    return {"total_xp_ref": f"{tr.q}!{total_xp_local}", "xp_col": xp_col}

def _extra_focus(wb, styles, tr, addon_ref, universal, gsheets):
    build_milestones_sheet(wb, styles, tr, addon_ref["total_xp_ref"], addon_ref["xp_col"])
    return {}

def _addon_sakura(wb, cv, tr, seed):
    return add_sakura_study_block(wb, cv, tr, seed=seed)

def _extra_sakura(wb, styles, tr, addon_ref, universal, gsheets):
    build_sakura_course_sheet(wb, styles, tr, addon_ref)
    return {}

def _addon_ocean(wb, cv, tr, seed):
    return add_ocean_fitness_block(wb, cv, tr, seed=seed)

def _extra_ocean(wb, styles, tr, addon_ref, universal, gsheets):
    build_ocean_hall_of_fame_sheet(wb, styles, tr, addon_ref)
    return {}

def _addon_matcha(wb, cv, tr, seed):
    return add_matcha_routine_block(wb, cv, tr, morning_count=5, evening_count=5, seed=seed)

def _extra_matcha(wb, styles, tr, addon_ref, universal, gsheets):
    build_matcha_weekly_review_sheet(wb, styles, tr, addon_ref)
    return {}

def _addon_aurora(wb, cv, tr, seed):
    xp_col = tr.right_cols["xp_tot"]
    skill_col = tr.right_cols["skill"]
    total_xp_local = acell(R_TOT, xp_col)
    add_aurora_rpg_top_card(wb, cv, tr, total_xp_local)
    return {"total_xp_ref": f"{tr.q}!{total_xp_local}", "skill_col": skill_col, "xp_col": xp_col}

def _extra_aurora(wb, styles, tr, addon_ref, universal, gsheets):
    build_aurora_character_sheet(wb, styles, tr, addon_ref["total_xp_ref"],
                                 addon_ref["skill_col"], addon_ref["xp_col"])
    return {}

def _addon_sakura_min(wb, cv, tr, seed):
    add_sakura_minimalist_bar(wb, cv, tr)

def _addon_mochi_cat(wb, cv, tr, seed):
    add_mochi_cat_mood_suite(wb, cv, tr, seed=seed)

def _addon_bunny_pop(wb, cv, tr, seed):
    add_bunny_sticker_pop_panel(wb, cv, tr)

def _addon_milk_mocha(wb, cv, tr, seed):
    add_milk_mocha_donuts_panel(wb, cv, tr)

def _addon_digimon_veemon(wb, cv, tr, seed):
    add_digimon_crest_panel(wb, cv, tr, kind="veemon")

def _addon_digimon_agumon(wb, cv, tr, seed):
    add_digimon_crest_panel(wb, cv, tr, kind="agumon")

def _addon_digimon_gatomon(wb, cv, tr, seed):
    add_digimon_crest_panel(wb, cv, tr, kind="gatomon")

def _addon_digimon_gabumon(wb, cv, tr, seed):
    add_digimon_crest_panel(wb, cv, tr, kind="gabumon")

def _addon_digimon_piyomon(wb, cv, tr, seed):
    add_digimon_crest_panel(wb, cv, tr, kind="piyomon")

def _addon_digimon_patamon(wb, cv, tr, seed):
    add_digimon_crest_panel(wb, cv, tr, kind="patamon")

def _addon_digimon_palmon(wb, cv, tr, seed):
    add_digimon_crest_panel(wb, cv, tr, kind="palmon")

def _addon_digimon_gomamon(wb, cv, tr, seed):
    add_digimon_crest_panel(wb, cv, tr, kind="gomamon")

def _addon_digimon_guilmon(wb, cv, tr, seed):
    add_digimon_crest_panel(wb, cv, tr, kind="guilmon")

def _addon_digimon_terriermon(wb, cv, tr, seed):
    add_digimon_crest_panel(wb, cv, tr, kind="terriermon")

def _addon_digimon_renamon(wb, cv, tr, seed):
    add_digimon_crest_panel(wb, cv, tr, kind="renamon")

def _addon_digimon_tentomon(wb, cv, tr, seed):
    add_digimon_crest_panel(wb, cv, tr, kind="tentomon")

def _addon_capy_avocado(wb, cv, tr, seed):
    add_capybara_avocado_block(wb, cv, tr, seed=seed)

def _addon_capy_onsen(wb, cv, tr, seed):
    add_capybara_onsen_block(wb, cv, tr, seed=seed)

def _addon_capy_pip_puddle(wb, cv, tr, seed):
    add_capybara_pip_puddle_block(wb, cv, tr, seed=seed)

def _addon_capy_boba_pond(wb, cv, tr, seed):
    add_capybara_boba_pond_block(wb, cv, tr, seed=seed)

def _addon_capy_bookworm(wb, cv, tr, seed):
    add_capybara_bookworm_block(wb, cv, tr, seed=seed)

def _addon_capy_lofi_picnic(wb, cv, tr, seed):
    add_capybara_lofi_picnic_block(wb, cv, tr, seed=seed)

def _addon_capy_foodie(wb, cv, tr, seed):
    add_capybara_foodie_block(wb, cv, tr, seed=seed)

def _addon_capy_dino_hoodie(wb, cv, tr, seed):
    add_capybara_dino_hoodie_block(wb, cv, tr, seed=seed)

def _addon_capy_apple_orchard(wb, cv, tr, seed):
    add_capybara_apple_orchard_block(wb, cv, tr, seed=seed)

def _addon_capy_pink_chill(wb, cv, tr, seed):
    add_capybara_pink_chill_block(wb, cv, tr, seed=seed)

def _addon_capy_fairy_party(wb, cv, tr, seed):
    add_capybara_fairy_party_block(wb, cv, tr, seed=seed)

def _addon_capy_selfcare(wb, cv, tr, seed):
    add_capybara_selfcare_block(wb, cv, tr, seed=seed)

def _addon_capy_traveler(wb, cv, tr, seed):
    add_capybara_traveler_block(wb, cv, tr, seed=seed)

def _addon_loopy_red_bow(wb, cv, tr, seed):
    add_loopy_red_bow_block(wb, cv, tr, seed=seed)

def _addon_loopy_taiyaki(wb, cv, tr, seed):
    add_loopy_taiyaki_block(wb, cv, tr, seed=seed)

def _addon_loopy_piggy_cafe(wb, cv, tr, seed):
    add_loopy_piggy_cafe_block(wb, cv, tr, seed=seed)

def _addon_loopy_sauna_sheep(wb, cv, tr, seed):
    add_loopy_sauna_sheep_block(wb, cv, tr, seed=seed)

def _addon_loopy_honey_bee(wb, cv, tr, seed):
    add_loopy_honey_bee_block(wb, cv, tr, seed=seed)

def _addon_loopy_poolside_duck(wb, cv, tr, seed):
    add_loopy_poolside_duck_block(wb, cv, tr, seed=seed)

def _addon_loopy_fluffy_commuter(wb, cv, tr, seed):
    add_loopy_fluffy_commuter_block(wb, cv, tr, seed=seed)

def _addon_loopy_panda_study(wb, cv, tr, seed):
    add_loopy_panda_study_block(wb, cv, tr, seed=seed)

def _addon_loopy_ruffle_sleep(wb, cv, tr, seed):
    add_loopy_ruffle_sleep_block(wb, cv, tr, seed=seed)

def _addon_loopy_hair_roller(wb, cv, tr, seed):
    add_loopy_hair_roller_block(wb, cv, tr, seed=seed)

def _addon_lotso_strawberry(wb, cv, tr, seed):
    add_lotso_strawberry_block(wb, cv, tr, seed=seed)

def _addon_lotso_milk_cafe(wb, cv, tr, seed):
    add_lotso_milk_cafe_block(wb, cv, tr, seed=seed)

def _addon_lotso_flower_crown(wb, cv, tr, seed):
    add_lotso_flower_crown_block(wb, cv, tr, seed=seed)

def _addon_lotso_overalls(wb, cv, tr, seed):
    add_lotso_overalls_block(wb, cv, tr, seed=seed)

def _addon_lotso_lofi(wb, cv, tr, seed):
    add_lotso_lofi_block(wb, cv, tr, seed=seed)

def _addon_lotso_mood_detox(wb, cv, tr, seed):
    add_lotso_mood_detox_block(wb, cv, tr, seed=seed)

def _addon_lotso_sweet_dreams(wb, cv, tr, seed):
    add_lotso_sweet_dreams_block(wb, cv, tr, seed=seed)

def _addon_lotso_daisy_glow(wb, cv, tr, seed):
    add_lotso_daisy_glow_block(wb, cv, tr, seed=seed)

def _addon_lotso_bunny_selfcare(wb, cv, tr, seed):
    add_lotso_bunny_selfcare_block(wb, cv, tr, seed=seed)

def _addon_lotso_gift_box(wb, cv, tr, seed):
    add_lotso_gift_box_block(wb, cv, tr, seed=seed)


# =========================================================================== #
#  ALL 10 TEMPLATE DEFINITIONS
# =========================================================================== #
TEMPLATES: list[TemplateDef] = [
    TemplateDef(
        stem="01_Sunflower_Garden_Blush", short_key="01_sunflower",
        theme=Theme(
            slug="sunflower", name="SUNFLOWER GARDEN BLUSH", emoji="🌻",
            tagline_vi="Gieo từng thói quen nhỏ mỗi ngày — ngắm khu vườn hướng dương nở rộ suốt cả tháng.",
            page="#FFFDFB", card="#FFFFFF", ink="#4A3B3B", muted="#968181", line="#EAD8D8",
            primary="#D8A7A7", primary_dark="#B57A7A", on_primary="#FFFFFF", soft="#F5E6E6",
            chart_fill="#E7C2C2", chart_line="#C48888",
            week_head=["#D29E9E", "#DBA9A9", "#E3B8B8", "#EBC8C8", "#F2DADA"],
            week_tint=["#F6E8E8", "#F8ECEC", "#FAF0F0", "#FBF4F4", "#FCF7F7"],
            week_check=["#C88E8E", "#CE9696", "#D4A0A0", "#DAA8A8", "#DFB2B2"],
            week_on=["#FFFFFF", "#FFFFFF", "#5B3F3F", "#5B3F3F", "#5B3F3F"],
            streak_lo="#F1FAF4", streak_mid="#9AD6B0", streak_hi="#4E9F76",
            bar="#D8A7A7", donut_rest="#F4E7E7", chart_title="DAILY PROGRESS • TIẾN ĐỘ HẰNG NGÀY",
        ),
        tracker_name="🌻 Monthly Tracker",
        habits=[
            Habit("Tiết kiệm mỗi ngày", goal=31, p=0.96),
            Habit("Tập thể dục 30 phút", goal=24, p=0.84),
            Habit("Đọc sách 20 phút mỗi ngày", goal=26, p=0.82),
            Habit("Uống đủ 2L nước", goal=31, p=0.90),
            Habit("Hạn chế đồ ăn nhanh", goal=25, p=0.78),
            Habit("Ngủ đủ 8 tiếng", goal=26, p=0.85),
            Habit("Dọn dẹp nhà cửa 10 phút", goal=30, p=0.93),
            Habit("Viết nhật ký cuối ngày", goal=22, p=0.80),
            Habit("Học tiếng Anh 30 phút", goal=25, p=0.76),
            Habit("Thiền định / hít thở 10 phút", goal=24, p=0.81),
        ],
        seed=11, label_tag="SUNFLOWER GARDEN", garden_label="SUNFLOWER GARDEN",
        grown_label="THIS MONTH,\nYOU'VE GROWN:", tracker_capture_range="A1:AN38",
    ),
    TemplateDef(
        stem="02_Cactus_Bloom_Pastel_Weeks", short_key="02_cactus",
        theme=Theme(
            slug="cactus", name="CACTUS BLOOM PASTEL WEEKS", emoji="🌵",
            tagline_vi="5 tuần rực rỡ sắc pastel — kiên trì từng ngày để chậu xương rồng của bạn nở hoa hồng xinh xắn!",
            page="#FCFCFA", card="#FFFFFF", ink="#3E4346", muted="#8A9296", line="#E3E6E8",
            primary="#78B884", primary_dark="#4E945D", on_primary="#FFFFFF", soft="#EDF7EF",
            chart_fill="#C2E5C7", chart_line="#5CA372",
            week_head=["#F8D7E8", "#E2D7F8", "#D7EAF8", "#D7F8E5", "#FAF2CC"],
            week_tint=["#FDF0F7", "#F4F0FD", "#EFF7FD", "#EFFDF5", "#FDFBE9"],
            week_check=["#D87AA8", "#9378D8", "#65A6D8", "#5BB885", "#D6B442"],
            week_on=["#6D3B55", "#4B3B73", "#2F5675", "#2B6144", "#6B5A20"],
            streak_lo="#EFFAF2", streak_mid="#9ED9AE", streak_hi="#4E9F76",
            bar="#78B884", donut_rest="#E7F2E9", weekday_style="letter", chart_markers=True,
            chart_title="Daily Productivity • Năng suất hằng ngày",
        ),
        tracker_name="🌵 Monthly Tracker",
        habits=[
            Habit("Ngủ đủ 7.5 – 8 tiếng", goal=28, p=0.88),
            Habit("Lập kế hoạch 24h mỗi sáng", goal=30, p=0.92),
            Habit("Tập thể dục / đi bộ 30 phút", goal=24, p=0.83),
            Habit("Uống đủ 2L nước lọc", goal=31, p=0.94),
            Habit("Ăn sáng đầy đủ dinh dưỡng", goal=28, p=0.86),
            Habit("Tự nấu bữa trưa / bữa tối lành mạnh", goal=22, p=0.79),
            Habit("Không dùng điện thoại sau 22h30", goal=24, p=0.75),
            Habit("Đọc sách / nghe sách nói 20 phút", goal=26, p=0.84),
            Habit("Chăm sóc da sáng & tối", goal=31, p=0.95),
            Habit("Viết 3 dòng tổng kết cuối ngày", goal=25, p=0.81),
        ],
        seed=22, label_tag="MONTHLY HABIT TRACKER", garden_label="CACTUS GARDEN",
        grown_label="THIS MONTH,\nYOU HAVE GROWN:",
        right_labels=("GOAL", "DAYS\nCOMPLETE", "% DONE", "CURRENT\nSTREAK", "LONGEST\nSTREAK"),
        bonus_tab_docs=[("📝 Reflection & Notes", "Đánh giá thành tựu, thử thách, thói quen đã vào guồng & bảng check-in 5 tuần pastel.")],
        tracker_capture_range="A1:AN43", addon_fn=_addon_cactus, extra_fn=_extra_cactus,
        extra_captures=[{"sheet": "📝 Reflection & Notes", "range": "A1:I26", "out": "02_cactus_reflection.png"}],
    ),
    TemplateDef(
        stem="03_Rainbow_Executive_Donuts", short_key="03_rainbow",
        theme=Theme(
            slug="lotus_stars", name="RAINBOW EXECUTIVE DONUTS", emoji="🌈",
            tagline_vi="Dashboard đa sắc pastel với 5 biểu đồ Donut theo tuần, lọ sao phát sáng & danh sách thói quen tuần.",
            page="#F8F8FC", card="#FFFFFF", ink="#3D3C4E", muted="#8A88A0", line="#E4E2F0",
            primary="#9E9AD1", primary_dark="#6E69A8", on_primary="#FFFFFF", soft="#EFEEF9",
            chart_fill="#D7D5EE", chart_line="#8985C2",
            week_head=["#C7E5F5", "#C8EDD5", "#FAD3E4", "#FCE2B8", "#D9E8B8"],
            week_tint=["#EEF8FD", "#EFFBF3", "#FEF2F7", "#FEF7EB", "#F4F9E9"],
            week_check=["#5BA7CE", "#5CC084", "#E07AA8", "#E6A646", "#8BB34D"],
            week_on=["#2A5670", "#2A6343", "#7A3656", "#785319", "#476022"],
            streak_lo="#F0F8FC", streak_mid="#A9D7EE", streak_hi="#5B9EC4",
            bar="#B3AFE0", donut_rest="#ECEBF6", weekday_style="letter", chart_title="DAILY PROGRESS",
        ),
        tracker_name="🌈 Habit Dashboard",
        habits=[
            Habit("Uống đủ 2.5L nước mỗi ngày", goal=31, p=0.93),
            Habit("Tập luyện thể thao 30 phút", goal=22, p=0.84),
            Habit("Ngủ đủ 8 tiếng mỗi đêm", goal=30, p=0.91),
            Habit("Ăn đủ rau xanh & trái cây", goal=26, p=0.86),
            Habit("Thiền định 15 phút", goal=28, p=0.82),
            Habit("Đọc 20 trang sách", goal=24, p=0.85),
            Habit("Deep Work tập trung 2 giờ", goal=25, p=0.88),
            Habit("Đi bộ thư giãn 15 phút", goal=24, p=0.77),
            Habit("1 giờ không mạng xã hội (Tech detox)", goal=24, p=0.80),
        ],
        seed=33, label_tag="HABIT TRACKER", garden_label="STAR JAR GARDEN",
        grown_label="FULL STAR JARS\nTHIS MONTH:",
        bonus_tab_docs=[("📈 Analytics", "Bảng xếp hạng từng thói quen (Leaderboard) & phân tích hiệu suất theo Thứ trong tuần (Mon–Sun).")],
        tracker_capture_range="A1:AN54", addon_fn=_addon_rainbow, extra_fn=_extra_rainbow,
        extra_captures=[{"sheet": "📈 Analytics", "range": "A1:N32", "out": "03_rainbow_analytics.png"}],
    ),
    TemplateDef(
        stem="04_Sage_Botanical_Habit_And_Budget", short_key="04_botanical",
        theme=Theme(
            slug="botanical", name="SAGE BOTANICAL HABIT & BUDGET", emoji="🌿",
            tagline_vi="Sống xanh & quản lý tài chính tinh gọn — kết hợp thói quen lành mạnh với dòng tiền cá nhân.",
            page="#FAF9F6", card="#FFFFFF", ink="#3A4A42", muted="#82928A", line="#E3E6DF",
            primary="#9FB8AD", primary_dark="#638375", on_primary="#FFFFFF", soft="#EDF3F0",
            chart_fill="#C7D9D1", chart_line="#6E9484",
            week_head=["#9FB8AD", "#B5C9BF", "#E8D5B7", "#E0A899", "#A8BFA8"],
            week_tint=["#EFF5F2", "#F3F8F5", "#FAF5EC", "#FAF0ED", "#F1F6F1"],
            week_check=["#6C9282", "#7EA393", "#B99A6B", "#C87D6C", "#749674"],
            week_on=["#FFFFFF", "#3A4A42", "#4E4029", "#FFFFFF", "#FFFFFF"],
            streak_lo="#EFF6F2", streak_mid="#A5CBB9", streak_hi="#4E8A6E",
            bar="#9FB8AD", donut_rest="#EEF2EF", chart_title="DAILY HABIT FLOW",
        ),
        tracker_name="🌿 Daily Habits",
        habits=[
            Habit("Ghi chép thu chi cuối ngày", goal=31, p=0.95),
            Habit("Không mua sắm bốc đồng (No-spend)", goal=25, p=0.84),
            Habit("Tự nấu ăn / mang cơm đi làm", goal=24, p=0.82),
            Habit("Tiết kiệm tối thiểu 50k/ngày", goal=28, p=0.90),
            Habit("Tập thể dục / Yoga 30 phút", goal=24, p=0.83),
            Habit("Đọc sách tài chính / phát triển bản thân", goal=25, p=0.86),
            Habit("Uống đủ 2L nước & hạn chế trà sữa", goal=30, p=0.88),
            Habit("Ngủ sớm trước 23h00", goal=26, p=0.79),
            Habit("Chăm sóc cây xanh & dọn bàn gọn", goal=28, p=0.87),
        ],
        seed=44, label_tag="BOTANICAL LIVING", garden_label="MONSTERA GARDEN",
        grown_label="PLANTS FLOURISHED\nTHIS MONTH:",
        bonus_tab_docs=[
            ("💰 Monthly Budget", "Trình quản lý thu chi toàn diện (Cash Flow Donut, Budget vs Actual, Savings Goals, Bills & Transaction Log)."),
            ("🔗 Life Overview", "Dashboard tổng hợp kết nối Tỷ lệ Thói quen % + Tỷ lệ Tiết kiệm % thành điểm Cân bằng Cuộc sống!"),
        ],
        tracker_capture_range="A1:AN38", extra_fn=_extra_botanical,
        extra_captures=[
            {"sheet": "💰 Monthly Budget", "range": "A1:N46", "out": "04_botanical_budget.png"},
            {"sheet": "🔗 Life Overview", "range": "A1:J22", "out": "04_botanical_life_overview.png"},
        ],
    ),
    TemplateDef(
        stem="05_Lavender_Dream_Wellness_Mood", short_key="05_lavender",
        theme=Theme(
            slug="lavender_moon", name="LAVENDER DREAM WELLNESS & MOOD", emoji="🌙",
            tagline_vi="Chăm sóc thân – tâm – trí nhẹ nhàng với chu kỳ mặt trăng, nhật ký giấc ngủ, tâm trạng & lòng biết ơn.",
            page="#F9F7FD", card="#FFFFFF", ink="#2D2A32", muted="#8A8299", line="#E6DEF5",
            primary="#A594F9", primary_dark="#7663D9", on_primary="#FFFFFF", soft="#F3EFFB",
            chart_fill="#D7C8F5", chart_line="#8E7CE8",
            week_head=["#C8B6E2", "#B9A7EA", "#A594F9", "#C5B4EE", "#DACDF2"],
            week_tint=["#F6F2FB", "#F4F0FC", "#F1EEFE", "#F5F2FC", "#F8F5FD"],
            week_check=["#967CC4", "#8872D8", "#7663D9", "#947ED4", "#A993D8"],
            week_on=["#3B2E52", "#FFFFFF", "#FFFFFF", "#3B2E52", "#3B2E52"],
            streak_lo="#F4F0FC", streak_mid="#C2B1F2", streak_hi="#7B66DB",
            bar="#B5A4F5", donut_rest="#EFEAF9", chart_title="DAILY WELLNESS & HABIT FLOW",
        ),
        tracker_name="🌙 Habit & Wellness",
        habits=[
            Habit("Ngủ trước 23h & đủ 7.5–8 tiếng", goal=28, p=0.87),
            Habit("Thiền / hít thở chánh niệm 10 phút", goal=28, p=0.89),
            Habit("Uống đủ 2L nước & trà thảo mộc", goal=31, p=0.94),
            Habit("Vận động nhẹ / Yoga / giãn cơ", goal=24, p=0.83),
            Habit("Skincare & chăm sóc bản thân", goal=31, p=0.95),
            Habit("Đọc sách giấy 20 phút trước khi ngủ", goal=25, p=0.84),
            Habit("Viết 3 điều biết ơn mỗi tối", goal=28, p=0.90),
            Habit("Tắt điện thoại 30 phút trước khi ngủ", goal=24, p=0.76),
            Habit("Dành 15 phút ngoài trời / ánh nắng", goal=26, p=0.82),
        ],
        seed=55, label_tag="WELLNESS & MOOD", garden_label="MOON & LAVENDER",
        grown_label="FULL MOONS\nTHIS MONTH:",
        bonus_tab_docs=[("✨ Gratitude & Review", "Nhật ký 31 ngày biết ơn, khoảnh khắc đẹp, bộ đếm Self-care & tổng kết sức khỏe tinh thần.")],
        tracker_capture_range="A1:AN54", addon_fn=_addon_lavender, extra_fn=_extra_lavender,
        extra_captures=[{"sheet": "✨ Gratitude & Review", "range": "A1:I31", "out": "05_lavender_gratitude.png"}],
    ),
    TemplateDef(
        stem="06_Midnight_Navy_Blush_Focus", short_key="06_navy",
        theme=Theme(
            slug="focus_rocket", name="MIDNIGHT NAVY BLUSH FOCUS", emoji="🚀",
            tagline_vi="Phong cách tương phản Navy – Blush sắc nét dành cho Deep Work, Coding & Gym với hệ thống tích điểm XP & thăng hạng!",
            page="#F7F8FB", card="#FFFFFF", ink="#2B3452", muted="#727D9E", line="#DDE1EE",
            primary="#2B3452", primary_dark="#1D243B", on_primary="#FFFFFF", soft="#F2D7D9",
            chart_fill="#F2D7D9", chart_line="#2B3452",
            week_head=["#2B3452", "#3B476E", "#4D5B87", "#5C6B9C", "#7180B0"],
            week_tint=["#FAF1F2", "#F7F3F7", "#F2F4FA", "#F5F6FB", "#F8F3F5"],
            week_check=["#2B3452", "#3B476E", "#4D5B87", "#5C6B9C", "#C47D88"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FAF1F2", streak_mid="#E4B7BD", streak_hi="#2B3452",
            bar="#E5A9B0", donut_rest="#EEF0F7", chart_title="DAILY FOCUS VELOCITY • TỐC ĐỘ TẬP TRUNG",
        ),
        tracker_name="🚀 Focus Tracker",
        habits=[
            Habit("Deep Work tập trung cao độ 2 giờ", goal=26, p=0.90, extra={"xp_day": 30}),
            Habit("Luyện Code / Học chuyên môn 1 giờ", goal=26, p=0.88, extra={"xp_day": 25}),
            Habit("Tập Gym / Chạy bộ 45 phút", goal=22, p=0.84, extra={"xp_day": 25}),
            Habit("Không mạng xã hội 2 giờ đầu sáng", goal=28, p=0.85, extra={"xp_day": 20}),
            Habit("Đọc sách kỹ năng / tài liệu 25 phút", goal=25, p=0.82, extra={"xp_day": 15}),
            Habit("Review mục tiêu & lập Todo ngày mai", goal=30, p=0.93, extra={"xp_day": 15}),
            Habit("Ngủ đủ 7.5 – 8 tiếng đúng giờ", goal=28, p=0.86, extra={"xp_day": 15}),
            Habit("Uống đủ 2.5L nước & ăn đủ Protein", goal=31, p=0.94, extra={"xp_day": 10}),
        ],
        seed=66, label_tag="FOCUS TRACKER PRO", garden_label="LAUNCH PAD",
        grown_label="ORBIT DAYS\nTHIS MONTH:", top_right="custom",
        extra_cols=[
            {"key": "xp_day", "label": "XP /\nDAY", "width": 6.8, "kind": "input", "fmt": "0", "blank": 15},
            {"key": "xp_tot", "label": "TOTAL\nXP", "width": 8.2, "kind": "formula",
             "formula": '=IF({nm}="","",{dn}*{xp_day})', "fmt": "#,##0", "total": "=SUM({col}{r1}:{col}{r2})"},
        ],
        bonus_tab_docs=[("🏆 Milestones", "Hệ thống thăng hạng XP (Beginner → Master), 10 Huy hiệu thành tích tự mở khóa & biểu đồ XP!")],
        tracker_capture_range="A1:AP38", addon_fn=_addon_focus, extra_fn=_extra_focus,
        extra_captures=[{"sheet": "🏆 Milestones", "range": "A1:J24", "out": "06_navy_milestones.png"}],
    ),
    TemplateDef(
        stem="07_Sakura_Zen_Study_Planner", short_key="07_sakura",
        theme=Theme(
            slug="sakura_zen", name="SAKURA ZEN STUDY PLANNER", emoji="🌸",
            tagline_vi="Phong cách Washi Nhật Bản dịu mắt — theo dõi thói quen học tập, giờ Deep Work & tiến độ khóa học / sách.",
            page="#FFFBF7", card="#FFFFFF", ink="#3D3535", muted="#958486", line="#EFE0E3",
            primary="#D47D95", primary_dark="#B35C75", on_primary="#FFFFFF", soft="#FCEBF0",
            chart_fill="#F7C5D0", chart_line="#C96F88",
            week_head=["#E69EB2", "#F0B6C6", "#F7C5D0", "#A8C69F", "#C3D9BC"],
            week_tint=["#FDF2F5", "#FEF5F7", "#FFF7F9", "#F3F8F1", "#F6FAF4"],
            week_check=["#C96F88", "#D47D95", "#DF8EA4", "#6E9B63", "#7FA874"],
            week_on=["#FFFFFF", "#59343E", "#59343E", "#FFFFFF", "#3B5235"],
            streak_lo="#F4F9F2", streak_mid="#BBD6B3", streak_hi="#6E9B63",
            bar="#F2A4B8", donut_rest="#FAECEF", chart_title="DAILY STUDY CONSISTENCY • NHỊP ĐỘ HỌC TẬP",
        ),
        tracker_name="🌸 Study & Habits",
        habits=[
            Habit("Deep Work học tập trung 2 giờ", goal=26, p=0.92),
            Habit("Ôn tập Flashcards / Anki 20 phút", goal=30, p=0.94),
            Habit("Đọc sách chuyên ngành 25 trang", goal=25, p=0.85),
            Habit("Ghi chép tóm tắt bài học (Active Recall)", goal=24, p=0.83),
            Habit("Luyện nghe / nói ngoại ngữ 30 phút", goal=28, p=0.88),
            Habit("Làm bài tập thực hành / dự án nhỏ", goal=22, p=0.80),
            Habit("Không lướt mạng xã hội trong giờ học", goal=28, p=0.86),
            Habit("Dọn bàn học gọn gàng cuối ngày", goal=30, p=0.90),
            Habit("Ngủ đủ giấc để củng cố trí nhớ", goal=28, p=0.87),
        ],
        seed=77, label_tag="SAKURA ZEN STUDY", garden_label="SAKURA BLOSSOM",
        grown_label="SAKURA BLOOMS\nTHIS MONTH:",
        bonus_tab_docs=[("📚 Course & Reading", "Theo dõi tiến độ sách đang đọc & khóa học Online với thanh Data Bar Sakura & biểu đồ Donut.")],
        tracker_capture_range="A1:AN52", addon_fn=_addon_sakura, extra_fn=_extra_sakura,
        extra_captures=[{"sheet": "📚 Course & Reading", "range": "A1:J22", "out": "07_sakura_courses.png"}],
    ),
    TemplateDef(
        stem="08_Ocean_Coral_Fitness_Energy", short_key="08_ocean",
        theme=Theme(
            slug="ocean_coral", name="OCEAN CORAL FITNESS & ENERGY", emoji="🪸",
            tagline_vi="Sức sống đại dương — theo dõi tập luyện, dinh dưỡng, lượng nước, mức năng lượng & bảng vinh danh Streak!",
            page="#F5FBFB", card="#FFFFFF", ink="#1E3A40", muted="#6E8F94", line="#D5ECEA",
            primary="#2E7D87", primary_dark="#1E5B63", on_primary="#FFFFFF", soft="#D4F1EC",
            chart_fill="#9CDFD6", chart_line="#2E7D87",
            week_head=["#2E7D87", "#48A9A6", "#F4A582", "#5BC0BE", "#E89372"],
            week_tint=["#EAF7F6", "#EDF9F8", "#FEF3EE", "#EEFAF9", "#FDF1EC"],
            week_check=["#2E7D87", "#3A9491", "#D97C56", "#42A3A1", "#D4724E"],
            week_on=["#FFFFFF", "#FFFFFF", "#5C2C1B", "#FFFFFF", "#FFFFFF"],
            streak_lo="#EAF7F6", streak_mid="#8FD8CC", streak_hi="#2E7D87",
            bar="#F4A582", donut_rest="#E4F4F2", weekday_style="letter", chart_markers=True,
            chart_title="DAILY FITNESS & ENERGY FLOW • PHONG ĐỘ THỂ CHẤT",
        ),
        tracker_name="🪸 Fitness & Energy",
        habits=[
            Habit("Tập Gym / Cardio / Chạy bộ 45 phút", goal=24, p=0.88),
            Habit("Đạt mục tiêu 8,000 – 10,000 bước chân", goal=28, p=0.91),
            Habit("Uống đủ 2.5L nước lọc & điện giải", goal=31, p=0.95),
            Habit("Ăn đủ Protein & rau xanh mỗi bữa", goal=28, p=0.87),
            Habit("Giãn cơ / Mobility 15 phút sau tập", goal=24, p=0.82),
            Habit("Không đường tinh luyện & nước ngọt", goal=25, p=0.80),
            Habit("Ngủ phục hồi đủ 7.5 – 8 tiếng", goal=28, p=0.86),
            Habit("Tắm nắng / hít thở không khí buổi sáng", goal=26, p=0.84),
            Habit("Theo dõi cân nặng / năng lượng cơ thể", goal=30, p=0.92),
        ],
        seed=88, label_tag="OCEAN FITNESS PRO", garden_label="CORAL REEF",
        grown_label="PEARL REEF DAYS\nTHIS MONTH:",
        bonus_tab_docs=[("🏅 Streak Hall of Fame", "Bảng vinh danh kỷ lục Streak với Huy chương Vàng / Bạc / Đồng & biểu đồ so sánh.")],
        tracker_capture_range="A1:AN49", addon_fn=_addon_ocean, extra_fn=_extra_ocean,
        extra_captures=[{"sheet": "🏅 Streak Hall of Fame", "range": "A1:K29", "out": "08_ocean_hall_of_fame.png"}],
    ),
    TemplateDef(
        stem="09_Matcha_Cafe_Daily_Routine", short_key="09_matcha",
        theme=Theme(
            slug="matcha_cafe", name="MATCHA CAFE DAILY ROUTINE", emoji="🍵",
            tagline_vi="Nhâm nhi nhịp sống chậm rãi — tách biệt rõ Thói quen Sáng & Tối cùng góc ghi chú ấm áp phong cách Cafe.",
            page="#F6F1E7", card="#FFFFFF", ink="#4A352A", muted="#8F7A6E", line="#E6DAC9",
            primary="#8FA97B", primary_dark="#647E52", on_primary="#FFFFFF", soft="#EDF2E8",
            chart_fill="#C9D9BA", chart_line="#6D8A5A",
            week_head=["#8FA97B", "#A5BC93", "#D4A373", "#8FA97B", "#B88D63"],
            week_tint=["#F1F5EC", "#F4F8F0", "#FAF3EA", "#F1F5EC", "#F8F1E8"],
            week_check=["#6C8959", "#7E9A6B", "#B88652", "#6C8959", "#8E623C"],
            week_on=["#FFFFFF", "#3A4A30", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#F1F6EC", streak_mid="#B5CCA3", streak_hi="#5F7E4C",
            bar="#8FA97B", donut_rest="#EFECE4", chart_title="DAILY ROUTINE HARMONY • NHỊP SỐNG SÁNG & TỐI",
        ),
        tracker_name="🍵 Daily Routine",
        habits=[
            Habit("☀️ [Sáng] Dậy đúng giờ & gấp chăn gọn", goal=30, p=0.93),
            Habit("☀️ [Sáng] Uống 1 ly nước ấm / pha trà", goal=31, p=0.95),
            Habit("☀️ [Sáng] Giãn cơ / đi bộ đón nắng 15p", goal=25, p=0.84),
            Habit("☀️ [Sáng] Ăn sáng lành mạnh & đủ chất", goal=28, p=0.88),
            Habit("☀️ [Sáng] Viết 3 việc quan trọng nhất ngày", goal=30, p=0.90),
            Habit("🌙 [Tối] Dọn bàn làm việc & chuẩn bị đồ", goal=28, p=0.87),
            Habit("🌙 [Tối] Skincare & thư giãn cơ thể", goal=31, p=0.94),
            Habit("🌙 [Tối] Tắt điện thoại 30p trước giờ ngủ", goal=24, p=0.77),
            Habit("🌙 [Tối] Đọc sách giấy 20 phút đèn vàng", goal=26, p=0.85),
            Habit("🌙 [Tối] Viết nhật ký & ngủ trước 23h", goal=26, p=0.82),
        ],
        seed=99, label_tag="MATCHA CAFE ROUTINE", garden_label="MATCHA BREW",
        grown_label="MATCHA CUPS\nBREWED:",
        bonus_tab_docs=[("☕ Cozy Weekly Review", "So sánh tỷ lệ Thói quen Sáng vs Tối & sổ ghi chép Cozy Reflection 5 tuần.")],
        tracker_capture_range="A1:AN48", addon_fn=_addon_matcha, extra_fn=_extra_matcha,
        extra_captures=[{"sheet": "☕ Cozy Weekly Review", "range": "A1:F24", "out": "09_matcha_cozy_review.png"}],
    ),
    TemplateDef(
        stem="10_Aurora_Glow_RPG_Quest_Tracker", short_key="10_aurora",
        theme=Theme(
            slug="aurora_rpg", name="AURORA GLOW RPG QUEST TRACKER", emoji="🌌",
            tagline_vi="Biến cuộc sống thành tựa game nhập vai — mỗi thói quen cộng XP, chuỗi ngày nhân Combo x1.2 / x1.5 & nâng cấp chỉ số!",
            page="#F0F4F8", card="#FFFFFF", ink="#242B3D", muted="#6B7894", line="#D8E0EC",
            primary="#242B3D", primary_dark="#161B28", on_primary="#FFFFFF", soft="#E6FFFA",
            chart_fill="#9F7AEA", chart_line="#4FD1C5",
            week_head=["#242B3D", "#2E3B55", "#433878", "#2B5B66", "#5B3FA8"],
            week_tint=["#EEF6FA", "#EFF7F8", "#F4F0FD", "#EBFBF9", "#F5F0FE"],
            week_check=["#242B3D", "#2E7D87", "#7C5BD6", "#2B9E96", "#6D46C9"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#E6FFFA", streak_mid="#81E6D9", streak_hi="#2C7A7B",
            bar="#4FD1C5", donut_rest="#E8EDF5", chart_title="DAILY QUEST VELOCITY • TỐC ĐỘ CÀY XP",
        ),
        tracker_name="🌌 RPG Quest Tracker",
        habits=[
            Habit("Tập luyện thể lực / Gym 45 phút", goal=24, p=0.87, extra={"skill": "Health", "xp_day": 30}),
            Habit("Ngủ đủ 8 tiếng & Uống 2.5L nước", goal=30, p=0.93, extra={"skill": "Health", "xp_day": 20}),
            Habit("Đọc sách / Học kỹ năng mới 30 phút", goal=26, p=0.86, extra={"skill": "Mind", "xp_day": 25}),
            Habit("Thiền / Viết nhật ký chiến lược", goal=26, p=0.84, extra={"skill": "Mind", "xp_day": 20}),
            Habit("Deep Work dự án trọng tâm 2 giờ", goal=26, p=0.91, extra={"skill": "Career", "xp_day": 35}),
            Habit("Luyện chuyên môn / Networking 1 giờ", goal=22, p=0.82, extra={"skill": "Career", "xp_day": 25}),
            Habit("Ghi chép thu chi & Không tiêu hoang", goal=30, p=0.94, extra={"skill": "Finance", "xp_day": 20}),
            Habit("Tiết kiệm / Nghiên cứu đầu tư", goal=25, p=0.85, extra={"skill": "Finance", "xp_day": 25}),
        ],
        seed=101, label_tag="AURORA RPG QUEST", garden_label="AURORA CRYSTAL",
        grown_label="AURORA NIGHTS\nTHIS MONTH:", top_right="custom",
        extra_cols=[
            {"key": "skill", "label": "SKILL\nCLASS", "width": 8.4, "kind": "input", "fmt": "@", "blank": "Mind"},
            {"key": "xp_day", "label": "BASE\nXP", "width": 6.4, "kind": "input", "fmt": "0", "blank": 20},
            {"key": "combo", "label": "COMBO\nMULT", "width": 6.8, "kind": "formula",
             "formula": '=IF({nm}="","",IF({long}>=14,1.5,IF({long}>=7,1.2,1)))', "fmt": '0.0"x"'},
            {"key": "xp_tot", "label": "TOTAL\nXP", "width": 8.5, "kind": "formula",
             "formula": '=IF({nm}="","",ROUND({dn}*{xp_day}*{combo},0))', "fmt": "#,##0",
             "total": "=SUM({col}{r1}:{col}{r2})"},
        ],
        bonus_tab_docs=[("⚔️ Character Sheet", "Hồ sơ nhân vật RPG: Level, Rank Class, biểu đồ 4 nhánh kỹ năng (Health/Mind/Career/Finance) & 10 Quests!")],
        tracker_capture_range="A1:AR38", addon_fn=_addon_aurora, extra_fn=_extra_aurora,
        extra_captures=[{"sheet": "⚔️ Character Sheet", "range": "A1:J24", "out": "10_aurora_character_sheet.png"}],
    ),
    # ----------------------------------------------------------------------- #
    #  BATCH 2 — TEMPLATES 11..19 (v2.4 EXPANSION)
    # ----------------------------------------------------------------------- #
    TemplateDef(
        stem="11_Velvet_Rose_Garden", short_key="11_velvet_rose",
        theme=Theme(
            slug="velvet_rose", name="VELVET ROSE GARDEN", emoji="🌹",
            tagline_vi="Trồng một đóa hồng nhung mỗi ngày khi đạt mục tiêu — sắc tím lavender dịu mắt & dấu tick hồng berry đầy cảm hứng!",
            page="#F7F2FF", card="#FFFFFF", ink="#3B1D5E", muted="#7E6B98", line="#E3D7F5",
            primary="#5B21B6", primary_dark="#4C1D95", on_primary="#FFFFFF", soft="#EDE9FE",
            chart_fill="#DDD6FE", chart_line="#C84B93",
            week_head=["#5B21B6", "#6D28D9", "#7C3AED", "#8B5CF6", "#A78BFA"],
            week_tint=["#F5F0FF", "#F3EDFF", "#F6F0FF", "#F5F3FF", "#FAF5FF"],
            week_check=["#C84B93", "#C84B93", "#BE3E87", "#C84B93", "#A83279"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FDF2F8", streak_mid="#F9A8D4", streak_hi="#C84B93",
            bar="#C84B93", donut_rest="#EDE9FE", chart_title="DAILY PROGRESS • TIẾN ĐỘ TRỒNG HỒNG NHUNG",
        ),
        tracker_name="🌹 Velvet Rose Tracker",
        habits=[
            Habit("Thức dậy sớm trước 6h30 & dọn giường", goal=28, p=0.90),
            Habit("Uống đủ 2L nước lọc mỗi ngày", goal=30, p=0.93),
            Habit("Tập thể dục / Yoga 30 phút buổi sáng", goal=24, p=0.84),
            Habit("Đọc sách 20 trang phát triển bản thân", goal=26, p=0.86),
            Habit("Không dùng mạng xã hội 1 giờ đầu ngày", goal=26, p=0.81),
            Habit("Ăn rau xanh & thực phẩm lành mạnh", goal=28, p=0.88),
            Habit("Viết 3 điều biết ơn & suy ngẫm tối", goal=26, p=0.85),
            Habit("Chăm sóc da & ngủ đủ 8 tiếng trước 23h", goal=28, p=0.87),
        ],
        seed=111, label_tag="PLANT A VELVET ROSE", garden_label="VELVET ROSE GARDEN",
        grown_label="VELVET ROSES\nBLOOMED:", tracker_capture_range="A1:AN38",
    ),
    TemplateDef(
        stem="12_Blue_Tulip_Mint_Breeze", short_key="12_blue_tulip",
        theme=Theme(
            slug="blue_tulip", name="BLUE TULIP MINT BREEZE", emoji="🌷",
            tagline_vi="Dải màu chuyển mượt Mint → Chanh nhạt thanh mát cùng hoa Tulip xanh lam tối giản, nhẹ nhàng & thư thái!",
            page="#F4FBF8", card="#FFFFFF", ink="#1E3A3A", muted="#6A8985", line="#D9EFE7",
            primary="#2CA58D", primary_dark="#1E7B68", on_primary="#FFFFFF", soft="#E6F7F2",
            chart_fill="#9EE0D2", chart_line="#2CA58D", chart_kind="line", chart_markers=True,
            week_head=["#9EE0D2", "#A8E6B8", "#C8EE9F", "#EDF5A3", "#FAF6C8"],
            week_tint=["#EEFBF8", "#F0FBF3", "#F5FCEB", "#FCFEEF", "#FEFEF5"],
            week_check=["#1D8A76", "#239B56", "#5D9E24", "#A69B12", "#B58900"],
            week_on=["#134E4A", "#14532D", "#365314", "#422006", "#422006"],
            streak_lo="#FEF9C3", streak_mid="#FDE68A", streak_hi="#0891B2",
            bar="#2CA58D", donut_rest="#E6F7F2", weekday_style="letter",
            chart_title="DAILY PRODUCTIVITY • HIỆU SUẤT MỖI NGÀY",
        ),
        tracker_name="🌷 Blue Tulip Tracker",
        habits=[
            Habit("Thiền tĩnh tâm 10 phút buổi sáng", goal=28, p=0.88),
            Habit("Tập vận động nhẹ / Đi bộ 30 phút", goal=26, p=0.85),
            Habit("Đọc sách 20 phút không xao nhãng", goal=26, p=0.84),
            Habit("Uống 2.5L nước lọc & trà thảo mộc", goal=30, p=0.92),
            Habit("Ăn sáng lành mạnh đầy đủ dinh dưỡng", goal=28, p=0.87),
            Habit("Hoàn thành 3 việc quan trọng nhất ngày", goal=28, p=0.90),
            Habit("Chăm sóc bản thân & thư giãn mắt", goal=26, p=0.82),
            Habit("Ngủ trước 23h00 & không điện thoại", goal=26, p=0.83),
        ],
        seed=122, label_tag="BLUE TULIP BREEZE", garden_label="BLUE TULIP GARDEN",
        grown_label="BLUE TULIPS\nYOU'VE PLANTED:", tracker_capture_range="A1:AN38",
    ),
    TemplateDef(
        stem="13_Buttercream_Blossom_Bars", short_key="13_buttercream_blossom",
        theme=Theme(
            slug="blossom_star", name="BUTTERCREAM BLOSSOM BARS", emoji="🌸",
            tagline_vi="Phong cách kem bơ ấm áp với biểu đồ cột Caramel nổi bật, biểu đồ tròn Mint/Hồng & huy hiệu sao vàng YOU HAVE GOT ⭐!",
            page="#FFFBEB", card="#FFFFFF", ink="#4A3728", muted="#9A7E65", line="#EFE1C6",
            primary="#C8A27A", primary_dark="#9A7148", on_primary="#FFFFFF", soft="#FEF3C7",
            chart_fill="#E7CBA9", chart_line="#C8A27A", chart_kind="column",
            week_head=["#99E6C9", "#93E2EC", "#F7A899", "#F9C6D0", "#D8F3DC"],
            week_tint=["#F0FDF8", "#F0FBFE", "#FFF4F2", "#FFF5F8", "#F4FCF6"],
            week_check=["#C8A27A", "#B5895A", "#D97757", "#C86B85", "#8B6F4E"],
            week_on=["#1B4332", "#164E63", "#6B271D", "#6B213A", "#1B4332"],
            streak_lo="#FFFBEB", streak_mid="#FDE68A", streak_hi="#D97706",
            bar="#C8A27A", donut_rest="#F9C6D0",
            hero_header_bg="#F59E0B", hero_header_fg="#FFFFFF",
            chart_title="DAILY PRODUCTIVITY CHART • BIỂU ĐỒ CỘT NĂNG SUẤT",
        ),
        tracker_name="🌸 Blossom Bars Tracker",
        habits=[
            Habit("Dậy sớm đón nắng & uống 1 ly nước ấm", goal=28, p=0.90),
            Habit("Đi bộ ngoài trời / hít thở khí trời 20p", goal=25, p=0.84),
            Habit("Ăn nhiều rau xanh & trái cây tươi", goal=28, p=0.87),
            Habit("Thiền định / hít thở sâu 15 phút", goal=26, p=0.83),
            Habit("Đọc sách giấy ít nhất 20 phút", goal=26, p=0.85),
            Habit("Viết nhật ký & tổng kết mục tiêu ngày", goal=28, p=0.88),
            Habit("Hạn chế đồ ngọt & trà sữa", goal=24, p=0.79),
            Habit("Đi bộ đạt mục tiêu 8.000–10.000 bước", goal=25, p=0.82),
        ],
        seed=133, label_tag="ULTIMATE BUTTERCREAM", garden_label="BLOSSOM GARDEN",
        grown_label="⭐  YOU HAVE GOT\nBLOOMING DAYS:", tracker_capture_range="A1:AN38",
    ),
    TemplateDef(
        stem="14_Emerald_Forest_Gold_Stars", short_key="14_emerald_forest",
        theme=Theme(
            slug="forest_tree", name="EMERALD FOREST GOLD STARS", emoji="🌳",
            tagline_vi="Gieo mầm rừng xanh Ngọc Bích — mỗi thói quen hoàn thành tỏa sáng sắc vàng Sao Kim lấp lánh trên nền Mint tươi mát!",
            page="#F7FEFA", card="#FFFFFF", ink="#134E4A", muted="#648B82", line="#D5F2E5",
            primary="#10B981", primary_dark="#047857", on_primary="#FFFFFF", soft="#ECFDF5",
            chart_fill="#A7F3D0", chart_line="#10B981", chart_kind="line", chart_markers=True,
            week_head=["#86D9B8", "#9BE3A8", "#BCEB9D", "#DCF29E", "#F4F7B2"],
            week_tint=["#EEFCF6", "#F1FCF3", "#F6FDEF", "#FBFEF1", "#FEFEF4"],
            week_check=["#D97706", "#D97706", "#D97706", "#D97706", "#D97706"],
            week_on=["#064E3B", "#14532D", "#365314", "#3F6212", "#422006"],
            check_fill_override="#FEF3C7",
            streak_lo="#FEF9C3", streak_mid="#FDE68A", streak_hi="#0284C7",
            bar="#34D399", donut_rest="#D1FAE5",
            chart_title="DAILY PRODUCTIVITY • TRỒNG RỪNG SAO VÀNG",
        ),
        tracker_name="🌳 Forest Stars Tracker",
        habits=[
            Habit("Thiền định & tĩnh tâm 15 phút", goal=28, p=0.89),
            Habit("Tập thể dục buổi sáng 30 phút", goal=25, p=0.86),
            Habit("Đọc sách / Học kiến thức mới 25 phút", goal=26, p=0.85),
            Habit("Uống đủ 2.5L nước lọc mỗi ngày", goal=30, p=0.93),
            Habit("Deep Work tập trung 2 giờ", goal=26, p=0.88),
            Habit("Ăn lành mạnh, hạn chế đồ chế biến", goal=26, p=0.84),
            Habit("Ghi lại 1 bài học hoặc thành tựu nhỏ", goal=28, p=0.87),
            Habit("Đi ngủ đúng giờ trước 23h00", goal=28, p=0.85),
        ],
        seed=144, label_tag="PLANT FOREST TREES", garden_label="EMERALD FOREST",
        grown_label="🌳  TREES YOU'VE\nPLANTED:", tracker_capture_range="A1:AN38",
    ),
    TemplateDef(
        stem="15_Mocha_Rose_Terracotta_Sunflower", short_key="15_mocha_sunflower",
        theme=Theme(
            slug="mocha_sunflower", name="MOCHA ROSE TERRACOTTA SUNFLOWER", emoji="🌻",
            tagline_vi="Tông nâu Mocha Espresso phối Hồng đất Terracotta sang trọng, thanh % Đèn giao thông (Xanh/Vàng/Đỏ) & Hướng dương mọc từ đất!",
            page="#FAF6F3", card="#FFFFFF", ink="#2D1F1D", muted="#856A64", line="#E6D7D1",
            primary="#8C6258", primary_dark="#5C3D36", on_primary="#FFFFFF", soft="#F3E7E3",
            chart_fill="#DFB9B6", chart_line="#8C6258", pct_traffic_light=True,
            week_head=["#8C6258", "#A67668", "#B98B7C", "#C99A96", "#D6B2AD"],
            week_tint=["#F8F1EE", "#FAF3F0", "#FAF4F2", "#FBF5F4", "#FCF7F6"],
            week_check=["#2D1F1D", "#3F2A26", "#5C3D36", "#734B43", "#8C6258"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#2D1F1D"],
            streak_lo="#FAF6F3", streak_mid="#D8B4A8", streak_hi="#8C6258",
            bar="#C99A96", donut_rest="#EFE3DF",
            chart_title="DAILY COMPLETION CURVE • ĐƯỜNG CONG KỶ LUẬT",
        ),
        tracker_name="🌻 Mocha Sunflower",
        habits=[
            Habit("Thức dậy 6h30–7h00 & gấp gọn chăn gối", goal=30, p=0.92),
            Habit("Không chạm điện thoại 1 giờ đầu sáng", goal=26, p=0.82),
            Habit("Dưỡng ẩm & thoa kem chống nắng", goal=30, p=0.94),
            Habit("Tập Gym / Cardio 40 phút", goal=24, p=0.84),
            Habit("Đọc tối thiểu 10–15 trang sách", goal=28, p=0.88),
            Habit("Uống đủ 2L nước lọc tinh khiết", goal=30, p=0.91),
            Habit("Thiền định & hít thở chánh niệm 10 phút", goal=26, p=0.85),
            Habit("Viết nhật ký & danh sách biết ơn", goal=28, p=0.87),
            Habit("Dọn gọn nhà cửa 10 phút trước khi ngủ", goal=28, p=0.89),
            Habit("Tắt đèn đi ngủ trước 23h00", goal=28, p=0.86),
        ],
        seed=155, label_tag="MOCHA TERRACOTTA", garden_label="SUNFLOWER FIELD",
        grown_label="🌻  SUNFLOWERS\nHARVESTED:", tracker_capture_range="A1:AN38",
    ),
    TemplateDef(
        stem="16_Dream_Home_Architect_Builder", short_key="16_dream_house",
        theme=Theme(
            slug="dream_house", name="DREAM HOME ARCHITECT BUILDER", emoji="🏡",
            tagline_vi="Xây ngôi nhà mơ ước qua từng ngày kỷ luật: Lửa trại → Lều → Nhà gỗ → Cottage → Nhà 2 tầng → Biệt thự Hiện đại + Sổ Thành Công & Bài Học!",
            page="#F4F6F8", card="#FFFFFF", ink="#1E293B", muted="#64748B", line="#DCE3EC",
            primary="#3B4C59", primary_dark="#1E293B", on_primary="#FFFFFF", soft="#ECFDF5",
            chart_fill="#6EE7B7", chart_line="#0D9468", chart_kind="column",
            week_head=["#3B4C59", "#334155", "#2F4858", "#3B596A", "#475569"],
            week_tint=["#F1F5F9", "#F0FDF9", "#F1F5F9", "#F0FDF9", "#F8FAFC"],
            week_check=["#0D9468", "#0D9468", "#059669", "#0D9468", "#047857"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#ECFDF5", streak_mid="#6EE7B7", streak_hi="#0D9468",
            bar="#0D9468", donut_rest="#E2E8F0",
            hero_header_bg="#F5B800", hero_header_fg="#1E293B",
            chart_title="DAILY BUILD PROGRESS • TIẾN ĐỘ XÂY DỰNG MỖI NGÀY",
        ),
        tracker_name="🏡 Dream Home Builder",
        habits=[
            Habit("Thiền định & hoạch định mục tiêu sáng", goal=28, p=0.89),
            Habit("Tập thể dục rèn thể lực 35 phút", goal=25, p=0.86),
            Habit("Uống đủ 2.5L nước lọc mỗi ngày", goal=30, p=0.93),
            Habit("Hạn chế đồ ăn nhanh & nước có ga", goal=26, p=0.82),
            Habit("Gọi điện / ăn tối cùng gia đình", goal=26, p=0.87),
            Habit("Ghi chép hóa đơn & ngân sách ngày", goal=30, p=0.92),
            Habit("Deep Work sự nghiệp 2 giờ", goal=26, p=0.88),
            Habit("Đọc sách / Học kỹ năng mới 20 phút", goal=26, p=0.85),
        ],
        seed=166, label_tag="BUILD A DREAM HOME", garden_label="ARCHITECTURE STAGE",
        grown_label="🏡  HOMES BUILT\nTHIS MONTH:",
        tracker_capture_range="A1:AN45", addon_fn=_addon_dream_house,
    ),
    TemplateDef(
        stem="17_Wildflower_Bloom_Daily_Mood", short_key="17_wildflower_mood",
        theme=Theme(
            slug="wildflower_mood", name="WILDFLOWER BLOOM & DAILY MOOD", emoji="🌺",
            tagline_vi="Khu vườn hoa dại 5 cánh hồng rực rỡ kết hợp thanh ghi nhận Tâm Trạng hàng ngày (😊 / 😐 / 😢) & thống kê cảm xúc tự động!",
            page="#F6F8FE", card="#FFFFFF", ink="#2E3A59", muted="#718096", line="#DCE4F5",
            primary="#5C7CFA", primary_dark="#3B5BDB", on_primary="#FFFFFF", soft="#E8EEFF",
            chart_fill="#C9DAF8", chart_line="#C94C64",
            week_head=["#F4CCCC", "#D9EAD3", "#C9DAF8", "#FFF2CC", "#EAD1DC"],
            week_tint=["#FFF5F5", "#F4FAF1", "#F2F6FE", "#FFFDF2", "#FBF4F8"],
            week_check=["#C94C64", "#388E3C", "#3B5BDB", "#D97706", "#9D2C47"],
            week_on=["#7F1D1D", "#1B5E20", "#1E3A8A", "#78350F", "#701A3E"],
            streak_lo="#F4FAF1", streak_mid="#A5D6A7", streak_hi="#4CAF50",
            bar="#C94C64", donut_rest="#E8EEFF",
            chart_title="DAILY WILDFLOWER GROWTH • TIẾN ĐỘ NỞ HOA",
        ),
        tracker_name="🌺 Wildflower & Mood",
        habits=[
            Habit("Viết 3 ưu tiên quan trọng nhất hôm nay", goal=28, p=0.91),
            Habit("Không uống cà phê sau 14h00", goal=26, p=0.83),
            Habit("Không dùng điện thoại 30p sau dậy", goal=26, p=0.82),
            Habit("Uống đủ 8 cốc nước lọc mỗi ngày", goal=30, p=0.92),
            Habit("Giãn cơ / Yoga tối thiểu 10 phút", goal=28, p=0.87),
            Habit("Ngủ đủ 8 tiếng phục hồi năng lượng", goal=28, p=0.88),
            Habit("Tiết kiệm tối thiểu 100k / ghi chi tiêu", goal=28, p=0.89),
            Habit("Thiền 15–30 phút cân bằng cảm xúc", goal=25, p=0.84),
            Habit("Viết nhật ký cảm xúc cuối ngày", goal=26, p=0.86),
        ],
        seed=177, label_tag="WILDFLOWER & MOOD", garden_label="WILDFLOWER MEADOW",
        grown_label="🌺  WILDFLOWERS\nBLOOMED:",
        tracker_capture_range="A1:AN42", addon_fn=_addon_wildflower,
    ),
    TemplateDef(
        stem="18_Plum_Oak_Master_Suite", short_key="18_plum_oak",
        theme=Theme(
            slug="plum_oak", name="PLUM OAK MASTER SUITE", emoji="🌳",
            tagline_vi="Bộ quản trị thói quen toàn diện tông Tím Mận Hoàng Gia & 5 tuần Cầu Vồng Pastel + cây Sồi ra hoa đỏ & bảng Thói quen Tuần/Tháng/Ghi chú!",
            page="#FAF7FA", card="#FFFFFF", ink="#3A1D36", muted="#85657F", line="#E6D8E4",
            primary="#4A2545", primary_dark="#33172F", on_primary="#FFFFFF", soft="#F3E8F1",
            chart_fill="#DFC5F2", chart_line="#A66E8A",
            week_head=["#B8D4F5", "#C9E4C5", "#F4B6B6", "#F8D5A8", "#DFC5F2"],
            week_tint=["#F2F7FD", "#F4FAF3", "#FDF4F4", "#FEF8F0", "#F8F3FC"],
            week_check=["#2563EB", "#2E7D32", "#C62828", "#D97706", "#7E22CE"],
            week_on=["#1E3A5F", "#1B4332", "#7F1D1D", "#78350F", "#4A2545"],
            streak_lo="#FAF5FA", streak_mid="#D4A6C1", streak_hi="#4A2545",
            bar="#A66E8A", donut_rest="#EFE5ED",
            chart_title="DAILY OAK GROWTH • TIẾN ĐỘ CÂY SỒI MỖI NGÀY",
        ),
        tracker_name="🌳 Plum Oak Suite",
        habits=[
            Habit("Thức dậy 6h30 & mở cửa đón ánh sáng", goal=28, p=0.90),
            Habit("Đi bộ / Tập thể dục 30 phút", goal=25, p=0.86),
            Habit("Yoga giãn cơ 20 phút buổi sáng", goal=24, p=0.83),
            Habit("Uống đủ nước & bổ sung vitamin", goal=30, p=0.93),
            Habit("Chăm sóc da sáng & tối đều đặn", goal=28, p=0.89),
            Habit("Luyện kỹ năng / Ngoại ngữ 30 phút", goal=26, p=0.85),
            Habit("Viết nhật ký sáng (Morning Journal)", goal=26, p=0.84),
            Habit("Đọc sách 20 trang trước khi ngủ", goal=26, p=0.86),
            Habit("Chuẩn bị đồ & kế hoạch ngày mai", goal=28, p=0.88),
        ],
        seed=188, label_tag="PLUM OAK MASTER SUITE", garden_label="ROYAL OAK GROVE",
        grown_label="🌳  OAK TREES\nGROWN:",
        tracker_capture_range="A1:AN47", addon_fn=_addon_plum_oak,
    ),
    TemplateDef(
        stem="19_Meadow_Emerald_Sunflower", short_key="19_meadow_sunflower",
        theme=Theme(
            slug="meadow_sunflower", name="MEADOW EMERALD SUNFLOWER", emoji="🌻",
            tagline_vi="Thiết kế xanh lá mạ & ngọc lục bảo tươi mới, tối giản, dễ đọc tuyệt đối — gieo hoa Hướng dương đồng cỏ căng tràn năng lượng!",
            page="#F4FDF4", card="#FFFFFF", ink="#14532D", muted="#5B866B", line="#D2F0D8",
            primary="#16A34A", primary_dark="#15803D", on_primary="#FFFFFF", soft="#DCFCE7",
            chart_fill="#BBF7D0", chart_line="#16A34A",
            week_head=["#16A34A", "#22C55E", "#15803D", "#16A34A", "#4ADE80"],
            week_tint=["#F0FDF4", "#F2FEF6", "#ECFDF3", "#F0FDF4", "#F5FEF7"],
            week_check=["#16A34A", "#16A34A", "#15803D", "#16A34A", "#15803D"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#14532D"],
            streak_lo="#F0FDF4", streak_mid="#86EFAC", streak_hi="#15803D",
            bar="#16A34A", donut_rest="#DCFCE7",
            chart_title="DAILY SUNFLOWER PROGRESS • NĂNG LƯỢNG ĐỒNG CỎ",
        ),
        tracker_name="🌻 Meadow Sunflower",
        habits=[
            Habit("Dậy sớm & uống 500ml nước ấm chanh", goal=30, p=0.92),
            Habit("Vận động / Chạy bộ ngoài trời 30 phút", goal=25, p=0.86),
            Habit("Ăn rau xanh & bữa ăn tươi lành mạnh", goal=28, p=0.89),
            Habit("Đọc sách 20 phút mở rộng tư duy", goal=26, p=0.85),
            Habit("Deep Work không mạng xã hội", goal=26, p=0.88),
            Habit("Tiết kiệm & ghi chép chi tiêu hằng ngày", goal=30, p=0.91),
            Habit("Dọn gọn không gian sống 10 phút", goal=28, p=0.87),
            Habit("Viết nhật ký biết ơn & ngủ đủ 8 tiếng", goal=28, p=0.88),
        ],
        seed=199, label_tag="MEADOW SUNFLOWER", garden_label="MEADOW SUNFLOWER",
        grown_label="🌻  SUNFLOWERS\nBLOOMED:", tracker_capture_range="A1:AN38",
    ),
    # ----------------------------------------------------------------------- #
    #  BATCH 3 — TEMPLATES 20..31 (v3.0 MEGA EXPANSION!)
    # ----------------------------------------------------------------------- #
    TemplateDef(
        stem="20_Cream_Alpaca_Cozy_Budget", short_key="20_alpaca_cream",
        theme=Theme(
            slug="alpaca_cream", name="CREAM ALPACA COZY BUDGET", emoji="🦙",
            tagline_vi="Chú Alpaca kem bông mềm ấm áp kết hợp bảng Ngân Sách & Tiết Kiệm tháng gọn gàng — rèn thói quen & quản lý ví tiền!",
            page="#FAF6F0", card="#FFFFFF", ink="#3E2C23", muted="#8C7362", line="#E6D8C8",
            primary="#A67C52", primary_dark="#7A5635", on_primary="#FFFFFF", soft="#F3E9DC",
            chart_fill="#DFC7AE", chart_line="#A67C52",
            week_head=["#C8A98E", "#B89578", "#A67C52", "#C4A484", "#D8C1A8"],
            week_tint=["#FAF4EC", "#F8F0E6", "#F7EDE1", "#FAF3EA", "#FCF8F2"],
            week_check=["#8B5E34", "#7A5635", "#6B4423", "#8B5E34", "#9A6B42"],
            week_on=["#3E2C23", "#FFFFFF", "#FFFFFF", "#3E2C23", "#3E2C23"],
            streak_lo="#FAF6F0", streak_mid="#DFC7AE", streak_hi="#A67C52",
            bar="#C8A98E", donut_rest="#EFE4D7",
            chart_title="COZY ALPACA PROGRESS • TIẾN ĐỘ THÓI QUEN MỖI NGÀY",
        ),
        tracker_name="🦙 Cream Alpaca",
        habits=[
            Habit("Thức dậy sớm & uống ly nước ấm", goal=28, p=0.90),
            Habit("Ghi chép thu chi hằng ngày", goal=30, p=0.93),
            Habit("Không mua sắm bốc đồng online", goal=26, p=0.84),
            Habit("Tự nấu ăn / mang cơm trưa", goal=24, p=0.82),
            Habit("Tập vận động / đi bộ 30 phút", goal=26, p=0.86),
            Habit("Đọc sách tài chính / kỹ năng 20p", goal=26, p=0.85),
            Habit("Dọn gọn bàn làm việc cuối ngày", goal=28, p=0.88),
            Habit("Ngủ đủ 8 tiếng trước 23h00", goal=28, p=0.87),
        ],
        seed=201, label_tag="COZY ALPACA & BUDGET", garden_label="ALPACA MEADOW",
        grown_label="🦙  FLUFFY ALPACAS\nGROWN:", tracker_capture_range="A1:AN45",
        addon_fn=_addon_alpaca_budget,
    ),
    TemplateDef(
        stem="21_Blush_Alpaca_Flower_Crown", short_key="21_alpaca_blush",
        theme=Theme(
            slug="alpaca_blush", name="BLUSH ALPACA FLOWER CROWN", emoji="🦙",
            tagline_vi="Chú Alpaca kẹo bông hồng tím đội Vương Miện Hoa kết hợp góc Self-Care & Chi tiêu nhẹ nhàng đầy mộng mơ!",
            page="#FDF2F8", card="#FFFFFF", ink="#4C1D42", muted="#956B8B", line="#F2D4E6",
            primary="#DB6DA3", primary_dark="#A63F74", on_primary="#FFFFFF", soft="#FCE7F3",
            chart_fill="#F9A8D4", chart_line="#C084FC",
            week_head=["#F9A8D4", "#DDD6FE", "#FBCFE8", "#C4B5FD", "#F5D0FE"],
            week_tint=["#FFF4F9", "#F7F4FF", "#FFF6FA", "#F5F2FF", "#FDF4FF"],
            week_check=["#C03A7C", "#7C3AED", "#DB2777", "#6D28D9", "#A21CAF"],
            week_on=["#4C1D42", "#3B1D5E", "#4C1D42", "#3B1D5E", "#4C1D42"],
            streak_lo="#FDF2F8", streak_mid="#F9A8D4", streak_hi="#C084FC",
            bar="#F472B6", donut_rest="#F5E1EE",
            chart_title="BLUSH ALPACA PROGRESS • TIẾN ĐỘ MỖI NGÀY",
        ),
        tracker_name="🦙 Blush Alpaca",
        habits=[
            Habit("Chăm sóc da sáng & kem chống nắng", goal=30, p=0.94),
            Habit("Uống đủ 2L nước & trà hoa", goal=30, p=0.91),
            Habit("Pilates / Yoga giãn cơ 25 phút", goal=24, p=0.84),
            Habit("Viết nhật ký cảm xúc & biết ơn", goal=28, p=0.88),
            Habit("Đọc sách nhẹ nhàng 20 phút tối", goal=26, p=0.85),
            Habit("Ăn rau xanh & trái cây tươi", goal=28, p=0.87),
            Habit("Hạn chế màn hình trước khi ngủ", goal=26, p=0.81),
            Habit("Ngủ sớm làm đẹp trước 23h00", goal=28, p=0.86),
        ],
        seed=211, label_tag="FLOWER CROWN ALPACA", garden_label="FLOWER CROWN",
        grown_label="🌸  FLOWER ALPACAS\nGROWN:", tracker_capture_range="A1:AN45",
        addon_fn=_addon_alpaca_selfcare,
    ),
    TemplateDef(
        stem="22_Matcha_Alpaca_Meadow", short_key="22_alpaca_matcha",
        theme=Theme(
            slug="alpaca_matcha", name="MATCHA ALPACA MEADOW", emoji="🦙",
            tagline_vi="Chú Alpaca xanh Matcha đeo yên thêu rực rỡ cùng thẻ Mục Tiêu Quỹ Tiết Kiệm Tháng tươi mát & bình yên!",
            page="#F3FAF4", card="#FFFFFF", ink="#234E2A", muted="#638768", line="#D4ECD7",
            primary="#6BBF74", primary_dark="#3E8E49", on_primary="#FFFFFF", soft="#E4F5E6",
            chart_fill="#A7D7A9", chart_line="#4E9F58",
            week_head=["#A7D7A9", "#8FD498", "#B5E2B7", "#99D99F", "#C5EBC7"],
            week_tint=["#F1FAF2", "#EDF8EE", "#F3FBF4", "#EFF9F0", "#F6FCF6"],
            week_check=["#2E7D32", "#1B5E20", "#388E3C", "#2E7D32", "#43A047"],
            week_on=["#1B4332", "#1B4332", "#1B4332", "#1B4332", "#1B4332"],
            streak_lo="#F0FDF4", streak_mid="#A7D7A9", streak_hi="#2E7D32",
            bar="#6BBF74", donut_rest="#E2F2E4",
            chart_title="MATCHA MEADOW PROGRESS • TIẾN ĐỘ XANH MỖI NGÀY",
        ),
        tracker_name="🦙 Matcha Alpaca",
        habits=[
            Habit("Dậy sớm đón khí trời & pha trà", goal=28, p=0.90),
            Habit("Đi bộ / chạy bộ ngoài trời 30p", goal=25, p=0.86),
            Habit("Uống đủ 2.5L nước lọc mỗi ngày", goal=30, p=0.92),
            Habit("Tự chuẩn bị bữa ăn healthy", goal=26, p=0.84),
            Habit("Tập trung Deep Work 2 giờ", goal=26, p=0.88),
            Habit("Đọc sách / nghe podcast học tập", goal=26, p=0.85),
            Habit("Ghi chi tiêu & trích quỹ tiết kiệm", goal=28, p=0.89),
            Habit("Thiền 10 phút & ngủ đủ 8 tiếng", goal=28, p=0.87),
        ],
        seed=222, label_tag="MATCHA ALPACA MEADOW", garden_label="MATCHA MEADOW",
        grown_label="🍵  MATCHA ALPACAS\nGROWN:", tracker_capture_range="A1:AN45",
        addon_fn=_addon_alpaca_savings,
    ),
    TemplateDef(
        stem="23_Bamboo_Panda_Zen_Garden", short_key="23_bamboo_panda",
        theme=Theme(
            slug="bamboo_panda", name="BAMBOO PANDA ZEN GARDEN", emoji="🐼",
            tagline_vi="Gấu Trúc dễ thương ôm trúc xanh cùng thanh tiến độ tre trúc tối giản, sạch sẽ & đầy cảm hứng Zen!",
            page="#F9FBF7", card="#FFFFFF", ink="#222222", muted="#6E7A6B", line="#D9E8CD",
            primary="#6AB824", primary_dark="#468212", on_primary="#FFFFFF", soft="#EAF8DC",
            chart_fill="#B8E986", chart_line="#6AB824", chart_kind="column",
            week_head=["#B8E986", "#9EE067", "#C6EF9C", "#A8E475", "#D4F4B4"],
            week_tint=["#F4FCEB", "#F1FBE7", "#F6FDEF", "#F2FBE9", "#F8FEF3"],
            week_check=["#222222", "#222222", "#222222", "#222222", "#222222"],
            week_on=["#1F3A09", "#1F3A09", "#1F3A09", "#1F3A09", "#1F3A09"],
            streak_lo="#F4FCEB", streak_mid="#B8E986", streak_hi="#468212",
            bar="#7ED321", donut_rest="#E8F5DA",
            chart_title="BAMBOO ZEN PROGRESS • TIẾN ĐỘ RỪNG TRÚC",
        ),
        tracker_name="🐼 Bamboo Panda",
        habits=[
            Habit("Thức dậy trước 6h30 & dọn giường", goal=28, p=0.90),
            Habit("Uống đủ 2L nước lọc mỗi ngày", goal=30, p=0.93),
            Habit("Thiền tĩnh tâm 15 phút (Zen)", goal=26, p=0.86),
            Habit("Ăn uống cân bằng, nhiều rau xanh", goal=28, p=0.87),
            Habit("Đọc sách tối thiểu 15–20 phút", goal=26, p=0.85),
            Habit("Tập vận động nhẹ 30 phút", goal=25, p=0.84),
            Habit("Lập kế hoạch ngày mai trước ngủ", goal=28, p=0.88),
            Habit("Ngủ đủ giấc 7.5–8 tiếng", goal=28, p=0.89),
        ],
        seed=233, label_tag="BAMBOO PANDA ZEN", garden_label="PANDA BAMBOO",
        grown_label="🐼  HAPPY PANDAS\nGROWN:", tracker_capture_range="A1:AN38",
    ),
    TemplateDef(
        stem="24_Royal_Cat_Saving_Cash", short_key="24_royal_cat_cash",
        theme=Theme(
            slug="royal_cat_cash", name="ROYAL CAT SAVING CASH", emoji="👑",
            tagline_vi="Nuôi Mèo Hộp Giấy lên ngôi Mèo Hoàng Gia đội vương miện — kết hợp bảng Dòng Tiền Dự Kiến vs Thực Tế & Bộ đếm Vương Quốc Mèo!",
            page="#F6F3EC", card="#FFFFFF", ink="#4A3B32", muted="#8C7B70", line="#E3D9CD",
            primary="#8D7360", primary_dark="#5E4B3E", on_primary="#FFFFFF", soft="#EFE8DF",
            chart_fill="#D8C3B0", chart_line="#8D7360",
            week_head=["#D8C3B0", "#D9DFD3", "#CBB39E", "#CBD5C4", "#DFCEBF"],
            week_tint=["#FAF6F1", "#F5F7F3", "#F8F3ED", "#F3F6F1", "#FBF8F4"],
            week_check=["#5E4B3E", "#4A6150", "#5E4B3E", "#4A6150", "#70594A"],
            week_on=["#3D2F27", "#2F3E32", "#3D2F27", "#2F3E32", "#3D2F27"],
            streak_lo="#F6F3EC", streak_mid="#D8C3B0", streak_hi="#6E5747",
            bar="#BFA38A", donut_rest="#EAE2D8",
            chart_title="CAT KINGDOM & CASH DISCIPLINE • KỶ LUẬT MỖI NGÀY",
        ),
        tracker_name="👑 Royal Cat & Cash",
        habits=[
            Habit("Ghi lại 100% khoản chi trong ngày", goal=30, p=0.94),
            Habit("Ngày không chi tiêu lãng phí", goal=24, p=0.82),
            Habit("Tự pha cà phê / nấu ăn tại nhà", goal=26, p=0.85),
            Habit("Trích quỹ tiết kiệm / đầu tư nhỏ", goal=28, p=0.88),
            Habit("Tập thể dục rèn sức khỏe 30p", goal=25, p=0.84),
            Habit("Đọc sách tài chính cá nhân 20p", goal=26, p=0.86),
            Habit("Hoàn thành 3 việc tạo thu nhập", goal=26, p=0.89),
            Habit("Ngủ sớm & kiểm tra mục tiêu ngày", goal=28, p=0.87),
        ],
        seed=244, label_tag="RAISING CATS & CASH", garden_label="ROYAL CAT KINGDOM",
        grown_label="👑  ROYAL CATS\nRAISED:", tracker_capture_range="A1:AN45",
        addon_fn=_addon_royal_cat_cash,
    ),
    TemplateDef(
        stem="25_Ginger_Kitten_Basket_Routine", short_key="25_ginger_kitten",
        theme=Theme(
            slug="ginger_kitten", name="GINGER KITTEN BASKET ROUTINE", emoji="🐱",
            tagline_vi="Chú Mèo Cam siêu đáng yêu chia nhịp Sáng · Chiều · Tối trên nền Mint Sage & Đào Kem + Bảng Xếp Hạng Top Thói Quen!",
            page="#F6FBF8", card="#FFFFFF", ink="#4A3525", muted="#8C7564", line="#D8E9DF",
            primary="#E59866", primary_dark="#C06C3A", on_primary="#FFFFFF", soft="#FFF3E4",
            chart_fill="#C9E4D6", chart_line="#E59866",
            week_head=["#C9E4D6", "#F7C6B9", "#C9E4D6", "#F7C6B9", "#FFE6B3"],
            week_tint=["#F1FAF5", "#FFF5F2", "#F1FAF5", "#FFF5F2", "#FFFBF0"],
            week_check=["#3D8B68", "#D46B50", "#3D8B68", "#D46B50", "#C07A28"],
            week_on=["#1B4332", "#6B271D", "#1B4332", "#6B271D", "#5C3A09"],
            streak_lo="#FFF8DC", streak_mid="#F7C6B9", streak_hi="#E59866",
            bar="#E59866", donut_rest="#E8F3EC",
            chart_title="GINGER KITTEN ROUTINE • LỊCH TRÌNH SÁNG-CHIỀU-TỐI",
        ),
        tracker_name="🐱 Ginger Kitten",
        habits=[
            Habit("☀️ [Sáng] Dậy sớm & dọn gọn giường", goal=28, p=0.91),
            Habit("☀️ [Sáng] Uống nước ấm & vận động 20p", goal=26, p=0.87),
            Habit("☀️ [Sáng] Ăn sáng đầy đủ dinh dưỡng", goal=28, p=0.89),
            Habit("🌤️ [Chiều] Tập trung Deep Work 2 giờ", goal=26, p=0.88),
            Habit("🌤️ [Chiều] Uống đủ 2L nước & giãn cơ", goal=30, p=0.92),
            Habit("🌤️ [Chiều] Đi bộ nhẹ / nghỉ mắt 15p", goal=26, p=0.83),
            Habit("🌙 [Tối] Đọc sách giấy 20 phút", goal=26, p=0.85),
            Habit("🌙 [Tối] Skincare & viết nhật ký tối", goal=28, p=0.88),
            Habit("🌙 [Tối] Tắt điện thoại & ngủ 23h", goal=28, p=0.84),
        ],
        seed=255, label_tag="SOPHIA GINGER CAT", garden_label="GINGER CAT BASKET",
        grown_label="🐱  HAPPY KITTENS\nGROWN:", tracker_capture_range="A1:AN45",
        addon_fn=_addon_ginger_rank,
    ),
    TemplateDef(
        stem="26_Pastel_Purple_Royal_Cat", short_key="26_purple_cat",
        theme=Theme(
            slug="purple_cat", name="PASTEL PURPLE STARLIGHT CAT", emoji="🌙",
            tagline_vi="Phong cách Tím Lavender & Hồng Phấn mộng mơ cùng Mèo Anh Lông Ngắn ngồi Trăng Khuyết đội Mũ Nồi Ánh Sao!",
            page="#F4F0F9", card="#FFFFFF", ink="#3B324A", muted="#827894", line="#E3D9EE",
            primary="#9D84C7", primary_dark="#6E529E", on_primary="#FFFFFF", soft="#EDE6F7",
            chart_fill="#D2C1E8", chart_line="#9D84C7",
            week_head=["#D2C1E8", "#F2D2DC", "#D2C1E8", "#F2D2DC", "#DFD3F0"],
            week_tint=["#F7F3FC", "#FDF4F7", "#F7F3FC", "#FDF4F7", "#F8F5FD"],
            week_check=["#6E529E", "#B85C7E", "#6E529E", "#B85C7E", "#6B6E7B"],
            week_on=["#3B285C", "#5E253B", "#3B285C", "#5E253B", "#3B285C"],
            streak_lo="#F4F0F9", streak_mid="#D2C1E8", streak_hi="#6E529E",
            bar="#B298DC", donut_rest="#EAE2F3",
            chart_title="STARLIGHT PURPLE CAT • BIỂU ĐỒ KỶ LUẬT MỖI NGÀY",
        ),
        tracker_name="🌙 Purple Starlight Cat",
        habits=[
            Habit("Thức dậy nhẹ nhàng & uống nước", goal=30, p=0.92),
            Habit("Viết 3 mục tiêu quan trọng nhất", goal=28, p=0.90),
            Habit("Tập thể dục / đi bộ 30 phút", goal=25, p=0.85),
            Habit("Ăn rau xanh & ít đồ ngọt", goal=26, p=0.84),
            Habit("Đọc sách / học kỹ năng 25 phút", goal=26, p=0.86),
            Habit("Dọn gọn phòng 10 phút mỗi ngày", goal=28, p=0.88),
            Habit("Chăm sóc da & thư giãn buổi tối", goal=28, p=0.90),
            Habit("Ngủ đủ 8 tiếng trước 23h00", goal=28, p=0.85),
        ],
        seed=266, label_tag="STARLIGHT LAVENDER CAT", garden_label="STARLIGHT CAT MOON",
        grown_label="🌙  STARLIGHT CATS\nRAISED:", tracker_capture_range="A1:AN38",
    ),
    TemplateDef(
        stem="27_Hatching_Chick_Icon_Studio", short_key="27_hatching_chick",
        theme=Theme(
            slug="hatching_chick", name="HATCHING CHICK ICON STUDIO", emoji="🐣",
            tagline_vi="Ấp nở chú Gà Con Vàng siêu cưng qua 6 cấp độ từ trứng tròn đến gà bông tung cánh — phối Tím Periwinkle & Cam Đào rực rỡ!",
            page="#FCF8F2", card="#FFFFFF", ink="#3B2E4A", muted="#857894", line="#EAE0D5",
            primary="#7C5CD6", primary_dark="#5B3DB5", on_primary="#FFFFFF", soft="#EFEAFF",
            chart_fill="#FAD6B8", chart_line="#EA7B30", chart_kind="column",
            week_head=["#D4C5F9", "#FAD6B8", "#D4C5F9", "#FAD6B8", "#FEF08A"],
            week_tint=["#F6F2FF", "#FFF7F0", "#F6F2FF", "#FFF7F0", "#FFFDF0"],
            week_check=["#6D48D4", "#D96B27", "#6D48D4", "#D96B27", "#CA8A04"],
            week_on=["#3B1E78", "#7C2D12", "#3B1E78", "#7C2D12", "#713F12"],
            streak_lo="#FFFBEB", streak_mid="#FDE047", streak_hi="#7C5CD6",
            bar="#F59E0B", donut_rest="#EFE8FA",
            hero_header_bg="#FACC15", hero_header_fg="#3B2E4A",
            chart_title="HATCHING CHICK STUDIO • TIẾN ĐỘ ẤP TRỨNG MỖI NGÀY",
        ),
        tracker_name="🐣 Hatching Chick",
        habits=[
            Habit("Uống đủ 8 ly nước lọc mỗi ngày", goal=30, p=0.93),
            Habit("Giãn cơ / vận động buổi sáng 15p", goal=28, p=0.89),
            Habit("Đọc sách ít nhất 15–20 phút", goal=26, p=0.86),
            Habit("Không điện thoại sau 21h30", goal=26, p=0.81),
            Habit("Uống vitamin & ăn sáng đủ chất", goal=30, p=0.91),
            Habit("Viết nhật ký & 3 điều biết ơn", goal=28, p=0.87),
            Habit("Tập thể dục / đi bộ 30 phút", goal=24, p=0.84),
            Habit("Thiền / hít thở thư giãn 10 phút", goal=26, p=0.85),
            Habit("Dọn bếp & chọn đồ cho ngày mai", goal=28, p=0.88),
        ],
        seed=277, label_tag="CHOOSE YOUR STAGE: CHICK", garden_label="HATCHING STUDIO",
        grown_label="🐣  FLUFFY CHICKS\nHATCHED:", tracker_capture_range="A1:AN38",
    ),
    TemplateDef(
        stem="28_Cotton_Candy_Jar_Sweet", short_key="28_candy_jar",
        theme=Theme(
            slug="candy_jar", name="COTTON CANDY JAR SWEET", emoji="🍬",
            tagline_vi="Lấp đầy hũ thủy tinh bằng kẹo ngọt & kẹo mút xoắn sắc Hồng Kẹo Bông + Xanh Bầu Trời — kèm Bảng Xếp Hạng Thói Quen!",
            page="#FFFDFE", card="#FFFFFF", ink="#3B3054", muted="#877C9E", line="#F2D9E9",
            primary="#EC4899", primary_dark="#BE185D", on_primary="#FFFFFF", soft="#FCE7F3",
            chart_fill="#BAE6FD", chart_line="#3B82F6",
            week_head=["#FBCFE8", "#BAE6FD", "#FBCFE8", "#BAE6FD", "#DDD6FE"],
            week_tint=["#FFF5FA", "#F2FAFF", "#FFF5FA", "#F2FAFF", "#F7F4FF"],
            week_check=["#EC4899", "#2563EB", "#EC4899", "#2563EB", "#7C3AED"],
            week_on=["#831843", "#1E3A8A", "#831843", "#1E3A8A", "#4C1D95"],
            streak_lo="#F0F9FF", streak_mid="#BAE6FD", streak_hi="#EC4899",
            bar="#60A5FA", donut_rest="#FCE7F3",
            hero_header_bg="#FBCFE8", hero_header_fg="#831843",
            chart_title="SWEET CANDY JAR WAVE • SÓNG KẸO NGỌT MỖI NGÀY",
        ),
        tracker_name="🍬 Cotton Candy Jar",
        habits=[
            Habit("Uống đủ 8 ly nước lọc tươi mát", goal=30, p=0.92),
            Habit("Tập thể dục 30 phút tràn năng lượng", goal=25, p=0.86),
            Habit("Đọc sách 20 phút mở mang kiến thức", goal=26, p=0.87),
            Habit("Thức dậy sớm trước 6h30", goal=28, p=0.85),
            Habit("Luyện ngoại ngữ / kỹ năng mới 20p", goal=26, p=0.84),
            Habit("Hạn chế lướt mạng xã hội vô bổ", goal=26, p=0.82),
            Habit("Lên thực đơn lành mạnh trong ngày", goal=28, p=0.88),
            Habit("Viết nhật ký & gấp gọn chăn gối", goal=30, p=0.91),
        ],
        seed=288, label_tag="FILL YOUR CANDY JAR", garden_label="CANDY JAR SHELF",
        grown_label="🍬  YAY! CANDY JARS\nFILLED:", tracker_capture_range="A1:AN45",
        addon_fn=_addon_candy_rank,
    ),
    TemplateDef(
        stem="29_Watercolor_Rose_Bouquet", short_key="29_rose_bouquet",
        theme=Theme(
            slug="rose_bouquet", name="WATERCOLOR ROSE BOUQUET", emoji="💐",
            tagline_vi="Bó hoa hồng phấn màu nước lãng mạn trên nền trắng ngà tinh khôi — theo dõi kích thước Bó Hoa Tháng Này nở rộ từng ngày!",
            page="#FFFDFD", card="#FFFFFF", ink="#592B3B", muted="#9C7683", line="#F2DCE4",
            primary="#D47E9B", primary_dark="#A64D6B", on_primary="#FFFFFF", soft="#FBEBF0",
            chart_fill="#F8D7E3", chart_line="#D47E9B",
            week_head=["#E29BB3", "#E9AEC2", "#DF92AD", "#EBB6C8", "#F1C8D6"],
            week_tint=["#FDF5F8", "#FEF7F9", "#FDF4F7", "#FEF8FA", "#FFF9FB"],
            week_check=["#A64D6B", "#B55B7A", "#9E4362", "#B55B7A", "#6E8F64"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#592B3B", "#592B3B"],
            streak_lo="#FDF5F8", streak_mid="#F2C0D2", streak_hi="#A64D6B",
            bar="#E29BB3", donut_rest="#F6E5EB",
            chart_title="MONTHLY BOUQUET WAVE • LÀN SÓNG HOA HỒNG",
        ),
        tracker_name="💐 Rose Bouquet",
        habits=[
            Habit("Rửa mặt sạch & skincare sáng tối", goal=30, p=0.94),
            Habit("Ngủ đủ 8 tiếng dưỡng nhan", goal=28, p=0.88),
            Habit("Dọn gọn giường ngủ mỗi sáng", goal=30, p=0.92),
            Habit("Đọc sách văn học / kỹ năng 20p", goal=26, p=0.86),
            Habit("Dành 15 phút chăm sóc tinh thần", goal=28, p=0.87),
            Habit("Uống vitamin & 2L nước mỗi ngày", goal=30, p=0.91),
            Habit("Đi bộ thư giãn hít thở khí trời", goal=25, p=0.84),
            Habit("Viết 3 điều dịu dàng đáng nhớ", goal=28, p=0.88),
        ],
        seed=299, label_tag="MONTHLY BOUQUET SIZE", garden_label="ROSE BOUQUET",
        grown_label="💐  MONTHLY BOUQUET\nSIZE (FLOWERS):", tracker_capture_range="A1:AN38",
    ),
    TemplateDef(
        stem="30_Shiba_Inu_Happy_Bork", short_key="30_shiba_inu",
        theme=Theme(
            slug="shiba_inu", name="SHIBA INU HAPPY BORK", emoji="🐕",
            tagline_vi="Chú cún Shiba Inu đeo khăn đỏ Karakusa Nhật Bản siêu dễ thương — tích điểm Cún Ngoan (Good Boy Points) & mở khóa Shiba Xương Vàng!",
            page="#FFF9F0", card="#FFFFFF", ink="#3B281E", muted="#8E7260", line="#F0DFCA",
            primary="#E89B54", primary_dark="#C06E26", on_primary="#FFFFFF", soft="#FEF0DF",
            chart_fill="#F7C99B", chart_line="#D94F4F",
            week_head=["#E89B54", "#EEAD6E", "#D94F4F", "#E89B54", "#F4BE82"],
            week_tint=["#FFF6EB", "#FFF8EF", "#FFF3F3", "#FFF6EB", "#FFF9F0"],
            week_check=["#D94F4F", "#C06E26", "#D94F4F", "#C06E26", "#B45309"],
            week_on=["#FFFFFF", "#3B281E", "#FFFFFF", "#FFFFFF", "#3B281E"],
            streak_lo="#FFF9F0", streak_mid="#F9D5D3", streak_hi="#D94F4F",
            bar="#E89B54", donut_rest="#F5E5D5",
            hero_header_bg="#D94F4F", hero_header_fg="#FFFFFF",
            chart_title="GOOD BOY VELOCITY • NĂNG LƯỢNG CÚN SHIBA MỖI NGÀY",
        ),
        tracker_name="🐕 Shiba Inu Tracker",
        habits=[
            Habit("Dậy sớm tràn năng lượng trước 6h30", goal=28, p=0.90),
            Habit("Đi dạo / Chạy bộ ngoài trời 30p", goal=26, p=0.87),
            Habit("Uống đủ 2.5L nước lọc mỗi ngày", goal=30, p=0.93),
            Habit("Ăn đủ chất & hạn chế đồ chiên rán", goal=28, p=0.86),
            Habit("Tập trung Deep Work 2 giờ không lười", goal=26, p=0.89),
            Habit("Đọc sách / học kỹ năng mới 20p", goal=26, p=0.85),
            Habit("Ghi chi tiêu & giữ vững ngân sách", goal=28, p=0.88),
            Habit("Tắt điện thoại sớm & ngủ 23h00", goal=28, p=0.86),
        ],
        seed=301, label_tag="SHIBA INU GOOD BOY", garden_label="SHIBA INU PARK",
        grown_label="🦴  GOOD BOY DAYS\nTHIS MONTH:", tracker_capture_range="A1:AN43",
        addon_fn=_addon_shiba,
    ),
    TemplateDef(
        stem="31_Akita_Inu_Snow_Loyal", short_key="31_akita_inu",
        theme=Theme(
            slug="akita_inu", name="AKITA INU SNOW LOYAL", emoji="❄️",
            tagline_vi="Chú Akita Inu bông tuyết trung thành phong cách Nhật Bản mùa đông (Xanh Chàm Indigo & Kem Mơ) — tĩnh tâm, kiên định & bền bỉ!",
            page="#F7FAFC", card="#FFFFFF", ink="#1E293B", muted="#64748B", line="#D8E5F2",
            primary="#3B5998", primary_dark="#263C6B", on_primary="#FFFFFF", soft="#EBF3FB",
            chart_fill="#CFE3F5", chart_line="#3B5998",
            week_head=["#3B5998", "#4F72B3", "#4F8A6E", "#3B5998", "#C89564"],
            week_tint=["#F1F6FC", "#F3F8FD", "#F1FAF5", "#F1F6FC", "#FDF8F2"],
            week_check=["#3B5998", "#2B4C8C", "#3D7A5E", "#3B5998", "#B4743B"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#F0F7FF", streak_mid="#93C5FD", streak_hi="#3B5998",
            bar="#4F8A6E", donut_rest="#E2ECF6",
            chart_title="AKITA WINTER LOYALTY • NHỊP KỶ LUẬT TRUNG THÀNH",
        ),
        tracker_name="❄️ Akita Inu Zen",
        habits=[
            Habit("Thiền sáng / hít thở tĩnh tâm 10p", goal=28, p=0.89),
            Habit("Tập thể dục bền bỉ 35 phút", goal=25, p=0.86),
            Habit("Uống đủ 2.5L nước & trà ấm", goal=30, p=0.92),
            Habit("Deep Work tập trung hoàn toàn 2h", goal=26, p=0.90),
            Habit("Đọc sách / nghiên cứu chuyên sâu 25p", goal=26, p=0.87),
            Habit("Ăn lành mạnh & nấu ăn tại nhà", goal=26, p=0.84),
            Habit("Dọn tối giản không gian sống 10p", goal=28, p=0.88),
            Habit("Viết nhật ký biết ơn & ngủ đủ 8h", goal=28, p=0.88),
        ],
        seed=311, label_tag="AKITA SNOW LOYALTY", garden_label="AKITA SNOW VILLAGE",
        grown_label="❄️  LOYAL AKITA DAYS\nTHIS MONTH:", tracker_capture_range="A1:AN43",
        addon_fn=_addon_akita,
    ),
    # =========================================================================
    #  BATCH 4 (v3.5): 4 BRAND-NEW SIGNATURE TEMPLATES (#32 .. #35)
    # =========================================================================
    TemplateDef(
        stem="32_Sakura_Blossom_Minimalist", short_key="32_sakura_min",
        theme=Theme(
            slug="sakura_tree", name="SAKURA BLOSSOM MINIMALIST", emoji="🌸",
            tagline_vi="Phong cách tối giản tinh khôi trắng tuyết – hồng phấn anh đào: mỗi ngày kỷ luật trồng trọn một cây hoa anh đào!",
            page="#FFFDFD", card="#FFFFFF", ink="#3B2832", muted="#9A7D8B", line="#F5DCE6",
            primary="#F4A5C2", primary_dark="#BE5985", on_primary="#FFFFFF", soft="#FCE7F3",
            chart_fill="#FCE7F3", chart_line="#E27CA3",
            week_head=["#F4A5C2", "#F7B6CE", "#ECA0BE", "#F5B2CA", "#E794B5"],
            week_tint=["#FFF5F9", "#FFF8FB", "#FEF2F7", "#FFF6FA", "#FDEFF5"],
            week_check=["#BE5985", "#C96A93", "#B54D7A", "#CC6B95", "#A84570"],
            week_on=["#FFFFFF", "#3B2832", "#FFFFFF", "#3B2832", "#FFFFFF"],
            streak_lo="#FFF5F9", streak_mid="#F4A5C2", streak_hi="#BE5985",
            bar="#F4A5C2", donut_rest="#FCE7F3", chart_title="SAKURA BLOSSOM PACE • NHỊP NỞ HOA ANH ĐÀO",
        ),
        tracker_name="🌸 Sakura Tracker",
        habits=[
            Habit("Thức dậy sớm 6h00 tinh khôi", goal=28, p=0.88),
            Habit("Tạo 1 sản phẩm / mục tiêu cốt lõi", goal=26, p=0.84),
            Habit("Uống đủ 2L nước lọc trong lành", goal=30, p=0.92),
            Habit("Học ngoại ngữ / đọc sách 25 phút", goal=26, p=0.85),
            Habit("Đi bộ / giãn cơ 20 phút mỗi ngày", goal=25, p=0.82),
            Habit("Dọn tối giản bàn làm việc 10 phút", goal=28, p=0.87),
            Habit("Tắt mạng xã hội trước giờ ngủ", goal=24, p=0.78),
            Habit("Viết 3 dòng biết ơn cuối ngày", goal=28, p=0.86),
        ],
        seed=320, label_tag="SAKURA MINIMALIST", garden_label="GROW SAKURA TREES",
        grown_label="CHERRY BLOSSOMS\nGROWN:",
        tracker_capture_range="A1:AN41",
        addon_fn=_addon_sakura_min,
    ),
    TemplateDef(
        stem="33_Peach_Mochi_Cat_Mood_Suite", short_key="33_mochi_cat",
        theme=Theme(
            slug="mochi_cat", name="PEACH MOCHI CAT & MOOD SUITE", emoji="🐱",
            tagline_vi="Bé mèo Mochi trắng bước ra khỏi hộp cam — tích hợp Nhật ký 6 Cảm Xúc, Quick To-Do & Góc Tự Phản Tư mỗi tháng!",
            page="#FFFDF5", card="#FFFFFF", ink="#4A3728", muted="#9A8472", line="#F2DFC6",
            primary="#F4A261", primary_dark="#C9732B", on_primary="#FFFFFF", soft="#FDEBD6",
            chart_fill="#FCD5B5", chart_line="#E68A45",
            week_head=["#F4A261", "#CBE8C8", "#FCD5B5", "#BCE0B8", "#F6B47B"],
            week_tint=["#FFF8F0", "#F4FBF3", "#FFF6EC", "#F1FAF0", "#FFF7EE"],
            week_check=["#C9732B", "#4B8B48", "#D97E34", "#3F7D3C", "#C46B24"],
            week_on=["#FFFFFF", "#2D4A2B", "#4A3728", "#2D4A2B", "#FFFFFF"],
            streak_lo="#FFF8F0", streak_mid="#F4A261", streak_hi="#C9732B",
            bar="#F4A261", donut_rest="#FDEBD6", chart_title="MOCHI CAT DAILY RHYTHM • NHỊP SỐNG ẤM ÁP",
            chart_kind="column",
        ),
        tracker_name="🐱 Mochi Cat Tracker",
        habits=[
            Habit("Thức dậy trước 6h30 thật nhẹ nhàng", goal=28, p=0.88),
            Habit("Chạy bộ / vận động 30 phút", goal=24, p=0.83),
            Habit("Đọc 1 chương sách truyền cảm hứng", goal=26, p=0.86),
            Habit("Uống vitamin & đủ 2L nước mỗi ngày", goal=30, p=0.92),
            Habit("Viết nhanh 3 đầu việc ưu tiên sáng", goal=28, p=0.87),
            Habit("Ghi lại tâm trạng 6 mức mỗi tối", goal=28, p=0.89),
            Habit("Ăn đủ rau xanh & ít đồ ngọt", goal=25, p=0.81),
            Habit("Ngủ đủ 8 tiếng trước 23h00", goal=27, p=0.84),
        ],
        seed=330, label_tag="MOCHI CAT & MOOD", garden_label="MOCHI CAT BOX",
        grown_label="MOCHI CATS\nRAISED:",
        tracker_capture_range="A1:AN50",
        addon_fn=_addon_mochi_cat,
    ),
    TemplateDef(
        stem="34_Fluffy_Bunny_Sticker_Pop", short_key="34_fluffy_bunny",
        theme=Theme(
            slug="fluffy_bunny", name="FLUFFY BUNNY STICKER POP", emoji="🐰",
            tagline_vi="Phong cách Sticker Thỏ Bông Pastel 5 màu (Coral · Pink · Lavender · Sky · Mint) — gọn mắt, kawaii & bùng nổ cảm hứng!",
            page="#FFFDF7", card="#FFFFFF", ink="#2B2626", muted="#857B7B", line="#EFE5E5",
            primary="#F4A4A4", primary_dark="#C25D6A", on_primary="#FFFFFF", soft="#FDEEEF",
            chart_fill="#F9C6D0", chart_line="#E57B89",
            week_head=["#F4A4A4", "#F9C6D0", "#DDD6FE", "#BAE6FD", "#C7F5D9"],
            week_tint=["#FFF5F5", "#FFF6F8", "#F7F5FF", "#F0F9FF", "#F0FDF5"],
            week_check=["#C85A5A", "#D46A84", "#7C3AED", "#0284C7", "#059669"],
            week_on=["#FFFFFF", "#4A2530", "#3B2860", "#0C4A6E", "#065F46"],
            streak_lo="#FFF5F5", streak_mid="#F4A4A4", streak_hi="#C25D6A",
            bar="#F4A4A4", donut_rest="#FDEEEF", chart_title="BUNNY STICKER FLOW • SÓNG PASTEL MỖI NGÀY",
        ),
        tracker_name="🐰 Bunny Sticker Tracker",
        habits=[
            Habit("Uống 8 ly nước lọc & dưỡng ẩm", goal=30, p=0.92),
            Habit("Tập thể dục / Pilates 25 phút", goal=25, p=0.84),
            Habit("Đọc sách / ghi chú sáng tạo 20p", goal=26, p=0.86),
            Habit("Học kỹ năng mới / ngoại ngữ 30p", goal=26, p=0.85),
            Habit("Không điện thoại 30p sau khi dậy", goal=25, p=0.80),
            Habit("Nấu bữa ăn healthy nhiều sắc màu", goal=24, p=0.83),
            Habit("Viết nhật ký sticker & biết ơn", goal=28, p=0.88),
            Habit("Ngủ sớm dưỡng nhan trước 23h00", goal=27, p=0.82),
        ],
        seed=340, label_tag="BUNNY STICKER POP", garden_label="FLUFFY BUNNY DEN",
        grown_label="CHERRY BUNNIES\nCOLLECTED:",
        tracker_capture_range="A1:AN46",
        addon_fn=_addon_bunny_pop,
    ),
    TemplateDef(
        stem="35_Milk_Mocha_Bear_Sweet_Love", short_key="35_milk_mocha",
        theme=Theme(
            slug="milk_mocha_bear", name="MILK & MOCHA BEAR SWEET LOVE", emoji="🐻",
            tagline_vi="Gấu Milk & Mocha siêu ngọt ngào tông Berry Pink với đủ 5 Biểu đồ tròn Tuần (Donut) + 1 Biểu đồ Tổng Tháng!",
            page="#FFF5F7", card="#FFFFFF", ink="#4A1D2D", muted="#9C6B7C", line="#F6D4E0",
            primary="#E86A92", primary_dark="#6D1D3A", on_primary="#FFFFFF", soft="#FCE7EF",
            chart_fill="#F9A8C9", chart_line="#E86A92",
            week_head=["#F9A8C9", "#C8B6E2", "#F48C8C", "#A3D9A5", "#F2B5D4"],
            week_tint=["#FFF2F7", "#F6F2FB", "#FFF3F3", "#F2FAF2", "#FDF2F8"],
            week_check=["#D63D73", "#7E57C2", "#D94848", "#3B9446", "#C2185B"],
            week_on=["#6D1D3A", "#3B2860", "#FFFFFF", "#1B4D22", "#6D1D3A"],
            streak_lo="#FFF2F7", streak_mid="#E86A92", streak_hi="#6D1D3A",
            bar="#E86A92", donut_rest="#FCE7EF", chart_title="MILK & MOCHA LOVE WAVE • NHỊP NGỌT NGÀO",
        ),
        tracker_name="🐻 Milk & Mocha Tracker",
        habits=[
            Habit("Thức dậy sớm & nở nụ cười mỗi sáng", goal=28, p=0.88),
            Habit("Uống đủ 8 ly nước lọc tươi mát", goal=30, p=0.92),
            Habit("Đọc sách 20 phút nuôi dưỡng tâm hồn", goal=26, p=0.85),
            Habit("Nghỉ trưa nhẹ 15–20 phút nạp pin", goal=25, p=0.83),
            Habit("Hạn chế đồ ăn nhanh & trà sữa", goal=24, p=0.80),
            Habit("Tập vận động / đi bộ cùng nhau 30p", goal=25, p=0.84),
            Habit("Hoàn thành 3 việc quan trọng nhất", goal=28, p=0.87),
            Habit("Gửi lời yêu thương & ngủ sớm 23h", goal=28, p=0.86),
        ],
        seed=350, label_tag="MILK & MOCHA LOVE", garden_label="MILK & MOCHA GARDEN",
        grown_label="SWEET HEARTS\nGROWN:",
        tracker_capture_range="A1:AN51",
        addon_fn=_addon_milk_mocha,
    ),
    # =========================================================================
    #  BATCH 5 (v3.7): 5 DIGIMON 7-STAGE EVOLUTION TEMPLATES (#36 .. #40)
    # =========================================================================
    TemplateDef(
        stem="36_Digimon_Veemon_Miracle", short_key="36_digimon_veemon",
        theme=Theme(
            slug="digimon_veemon", name="DIGIMON VEEMON MIRACLE", emoji="⚡",
            tagline_vi="Huy hiệu Kỳ Tích (Crest of Miracles) 7 cấp tiến hóa: Digi-Egg → Chibomon → DemiVeemon → Veemon → Flamedramon → Paildramon → Magnamon!",
            page="#F4F9FF", card="#FFFFFF", ink="#0F294A", muted="#5A7394", line="#D0E3FA",
            primary="#1D6FE2", primary_dark="#0F4699", on_primary="#FFFFFF", soft="#E5F1FF",
            chart_fill="#BAE0FF", chart_line="#1D6FE2",
            week_head=["#1D6FE2", "#2563EB", "#E85D04", "#0D9488", "#D97706"],
            week_tint=["#EFF6FF", "#F0F7FF", "#FFF7ED", "#F0FDFA", "#FFFBEB"],
            week_check=["#1D4ED8", "#1E40AF", "#C2410C", "#0F766E", "#B45309"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#EFF6FF", streak_mid="#93C5FD", streak_hi="#1D4ED8",
            bar="#1D6FE2", donut_rest="#DBEAFE",
            chart_title="VEEMON DIGIVOLUTION ENERGY • NĂNG LƯỢNG TIẾN HÓA MỖI NGÀY",
            num_stages=7,
            stage_names=[
                "Digi-Egg of Miracles", "Chibomon", "DemiVeemon",
                "Veemon", "Flamedramon", "Paildramon", "Magnamon",
            ],
        ),
        tracker_name="⚡ Veemon Digivolution",
        habits=[
            Habit("Thức dậy đúng giờ & đón ngày mới", goal=28, p=0.90),
            Habit("Rèn thể lực / chạy bộ 30 phút", goal=25, p=0.86),
            Habit("Hoàn thành 3 việc ưu tiên (Deep Work)", goal=28, p=0.89),
            Habit("Uống đủ 2.5L nước nạp năng lượng", goal=30, p=0.92),
            Habit("Học kỹ năng / ngoại ngữ 30 phút", goal=26, p=0.85),
            Habit("Đọc sách phát triển tư duy 20p", goal=26, p=0.84),
            Habit("Kiểm soát chi tiêu & không trì hoãn", goal=28, p=0.87),
            Habit("Tổng kết Digivice & ngủ đủ 8h", goal=28, p=0.88),
        ],
        seed=360, label_tag="CREST OF MIRACLES", garden_label="VEEMON EVOLUTION",
        grown_label="⚡ ULTIMATE / MEGA\nDAYS EVOLVED:",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_digimon_veemon,
    ),
    TemplateDef(
        stem="37_Digimon_Agumon_Courage", short_key="37_digimon_agumon",
        theme=Theme(
            slug="digimon_agumon", name="DIGIMON AGUMON COURAGE", emoji="🔥",
            tagline_vi="Huy hiệu Dũng Khí (Crest of Courage) 7 cấp tiến hóa: Digi-Egg → Botamon → Koromon → Agumon → Greymon → MetalGreymon → WarGreymon!",
            page="#FFF9F4", card="#FFFFFF", ink="#431407", muted="#9A5B3E", line="#FED7AA",
            primary="#EA580C", primary_dark="#9A3412", on_primary="#FFFFFF", soft="#FFEDD5",
            chart_fill="#FDBA74", chart_line="#EA580C", chart_kind="column",
            week_head=["#F59E0B", "#EA580C", "#DC2626", "#D97706", "#B45309"],
            week_tint=["#FFFBEB", "#FFF7ED", "#FEF2F2", "#FFF8EB", "#FEF3C7"],
            week_check=["#B45309", "#C2410C", "#B91C1C", "#9A3412", "#854D0E"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFF7ED", streak_mid="#FDBA74", streak_hi="#C2410C",
            bar="#EA580C", donut_rest="#FFEDD5",
            chart_title="AGUMON COURAGE FLAME • NGỌN LỬA DŨNG KHÍ MỖI NGÀY",
            num_stages=7,
            stage_names=[
                "Digi-Egg of Courage", "Botamon", "Koromon",
                "Agumon", "Greymon", "MetalGreymon", "WarGreymon",
            ],
        ),
        tracker_name="🔥 Agumon Digivolution",
        habits=[
            Habit("Dậy sớm 6h00 & làm việc khó nhất", goal=28, p=0.90),
            Habit("Tập gym / calisthenics 35 phút", goal=25, p=0.87),
            Habit("Ăn giàu đạm, rau xanh & 2.5L nước", goal=30, p=0.91),
            Habit("Tập trung 2 phiên Deep Work sâu", goal=26, p=0.88),
            Habit("Đọc sách / rèn chuyên môn 25p", goal=26, p=0.85),
            Habit("1 hành động dũng cảm vượt giới hạn", goal=26, p=0.84),
            Habit("Dọn gọn bàn & chuẩn bị ngày mai", goal=28, p=0.87),
            Habit("Ngủ đủ giấc phục hồi trước 23h", goal=28, p=0.86),
        ],
        seed=370, label_tag="CREST OF COURAGE", garden_label="AGUMON EVOLUTION",
        grown_label="🔥 ULTIMATE / MEGA\nDAYS EVOLVED:",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_digimon_agumon,
    ),
    TemplateDef(
        stem="38_Digimon_Gatomon_Light", short_key="38_digimon_gatomon",
        theme=Theme(
            slug="digimon_gatomon", name="DIGIMON GATOMON LIGHT", emoji="✨",
            tagline_vi="Huy hiệu Ánh Sáng (Crest of Light) 7 cấp tiến hóa: Digi-Egg → YukimiBotamon → Nyaromon → Salamon → Gatomon → Angewomon → LovelyAngemon!",
            page="#FDF7FC", card="#FFFFFF", ink="#4A1D4E", muted="#8E6794", line="#F3D4F5",
            primary="#C056B8", primary_dark="#862B80", on_primary="#FFFFFF", soft="#FCE7F8",
            chart_fill="#F5C2EE", chart_line="#C056B8",
            week_head=["#D977C8", "#A78BFA", "#F472B6", "#C084FC", "#F59E0B"],
            week_tint=["#FDF2FA", "#F5F3FF", "#FFF1F7", "#FAF5FF", "#FFFBEB"],
            week_check=["#A21CAF", "#7C3AED", "#DB2777", "#9333EA", "#B45309"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FDF2FA", streak_mid="#E879F9", streak_hi="#86198F",
            bar="#C056B8", donut_rest="#FAE8FF",
            chart_title="GATOMON HOLY LIGHT • HÀO QUANG ÁNH SÁNG MỖI NGÀY",
            num_stages=7,
            stage_names=[
                "Digi-Egg of Light", "YukimiBotamon", "Nyaromon",
                "Salamon", "Gatomon", "Angewomon", "LovelyAngemon",
            ],
        ),
        tracker_name="✨ Gatomon Digivolution",
        habits=[
            Habit("Chăm da sáng tối & uống 2L nước", goal=30, p=0.93),
            Habit("Pilates / Yoga giãn cơ 25 phút", goal=25, p=0.85),
            Habit("Viết 3 điều biết ơn cuối ngày", goal=28, p=0.89),
            Habit("Hoàn thành việc trọng tâm buổi sáng", goal=28, p=0.88),
            Habit("Đọc sách / học ngoại ngữ 25p", goal=26, p=0.85),
            Habit("Ăn cân bằng nhiều trái cây & rau", goal=28, p=0.86),
            Habit("Digital Detox 45p trước khi ngủ", goal=25, p=0.82),
            Habit("Ngủ sớm làm đẹp đủ 8h trước 23h", goal=28, p=0.87),
        ],
        seed=380, label_tag="CREST OF LIGHT", garden_label="GATOMON EVOLUTION",
        grown_label="✨ ULTIMATE / MEGA\nDAYS EVOLVED:",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_digimon_gatomon,
    ),
    TemplateDef(
        stem="39_Digimon_Gabumon_Friendship", short_key="39_digimon_gabumon",
        theme=Theme(
            slug="digimon_gabumon", name="DIGIMON GABUMON FRIENDSHIP", emoji="❄️",
            tagline_vi="Huy hiệu Tình Bạn (Crest of Friendship) 7 cấp tiến hóa: Digi-Egg → Punimon → Tsunomon → Gabumon → Garurumon → WereGarurumon → MetalGarurumon!",
            page="#F3FAFF", card="#FFFFFF", ink="#0C3559", muted="#527A9E", line="#C7E4FA",
            primary="#0284C7", primary_dark="#075985", on_primary="#FFFFFF", soft="#E0F2FE",
            chart_fill="#93C5FD", chart_line="#0284C7",
            week_head=["#0284C7", "#2563EB", "#4F46E5", "#0EA5E9", "#7C3AED"],
            week_tint=["#F0F9FF", "#EFF6FF", "#EEF2FF", "#ECFEFF", "#F5F3FF"],
            week_check=["#0369A1", "#1D4ED8", "#4338CA", "#0E7490", "#6D28D9"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#F0F9FF", streak_mid="#7DD3FC", streak_hi="#0369A1",
            bar="#0284C7", donut_rest="#E0F2FE",
            chart_title="GABUMON FRIENDSHIP SPEED • BỨT TỐC KỶ LUẬT MỖI NGÀY",
            num_stages=7,
            stage_names=[
                "Digi-Egg of Friendship", "Punimon", "Tsunomon",
                "Gabumon", "Garurumon", "WereGarurumon", "MetalGarurumon",
            ],
        ),
        tracker_name="❄️ Gabumon Digivolution",
        habits=[
            Habit("Giữ đúng lời hứa giờ giấc sáng", goal=28, p=0.90),
            Habit("Chạy bộ / Cardio sức bền 30 phút", goal=25, p=0.86),
            Habit("Hoàn thành 2h Deep Work tập trung", goal=28, p=0.89),
            Habit("Uống đủ 2.5L nước & ngồi đúng tư thế", goal=30, p=0.92),
            Habit("Kết nối / hỏi thăm gia đình & bạn bè", goal=26, p=0.85),
            Habit("Học lập trình / kỹ năng số 30p", goal=26, p=0.86),
            Habit("Ghi chi tiêu & tích lũy kỷ luật", goal=28, p=0.88),
            Habit("Review mục tiêu & ngủ trước 23h", goal=28, p=0.87),
        ],
        seed=390, label_tag="CREST OF FRIENDSHIP", garden_label="GABUMON EVOLUTION",
        grown_label="❄️ ULTIMATE / MEGA\nDAYS EVOLVED:",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_digimon_gabumon,
    ),
    TemplateDef(
        stem="40_Digimon_Piyomon_Love", short_key="40_digimon_piyomon",
        theme=Theme(
            slug="digimon_piyomon", name="DIGIMON PIYOMON LOVE", emoji="❤️",
            tagline_vi="Huy hiệu Tình Yêu (Crest of Love) 7 cấp tiến hóa: Digi-Egg → Nyokimon → Yokomon → Biyomon → Birdramon → Garudamon → Phoenixmon!",
            page="#FFF6F7", card="#FFFFFF", ink="#5C162A", muted="#9E5E6F", line="#FAD4DC",
            primary="#E11D48", primary_dark="#9F1239", on_primary="#FFFFFF", soft="#FFE4E9",
            chart_fill="#FDA4AF", chart_line="#E11D48",
            week_head=["#F43F5E", "#FB7185", "#EA580C", "#E11D48", "#D97706"],
            week_tint=["#FFF1F2", "#FFF5F6", "#FFF7ED", "#FFE4E6", "#FFFBEB"],
            week_check=["#BE123C", "#E11D48", "#C2410C", "#9F1239", "#B45309"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFF1F2", streak_mid="#FDA4AF", streak_hi="#BE123C",
            bar="#E11D48", donut_rest="#FFE4E6",
            chart_title="PIYOMON PHOENIX WINGS • ĐÔI CÁNH YÊU THƯƠNG MỖI NGÀY",
            num_stages=7,
            stage_names=[
                "Digi-Egg of Love", "Nyokimon", "Yokomon",
                "Biyomon", "Birdramon", "Garudamon", "Phoenixmon",
            ],
        ),
        tracker_name="❤️ Piyomon Digivolution",
        habits=[
            Habit("Thức dậy tràn năng lượng & mỉm cười", goal=28, p=0.90),
            Habit("Vận động ngoài trời / nhảy dây 25p", goal=25, p=0.85),
            Habit("Nấu bữa ăn ấm áp & uống 2L nước", goal=28, p=0.90),
            Habit("Hoàn thành 3 việc quan trọng nhất", goal=28, p=0.88),
            Habit("Đọc sách / nghe podcast 20 phút", goal=26, p=0.86),
            Habit("Gửi lời cảm ơn / 1 hành động tử tế", goal=26, p=0.87),
            Habit("Sắp xếp góc sống gọn gàng 10 phút", goal=28, p=0.86),
            Habit("Viết nhật ký phản tư & ngủ đủ 8h", goal=28, p=0.88),
        ],
        seed=400, label_tag="CREST OF LOVE", garden_label="PIYOMON EVOLUTION",
        grown_label="❤️ ULTIMATE / MEGA\nDAYS EVOLVED:",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_digimon_piyomon,
    ),
    # =========================================================================
    #  BATCH 6 (v3.8): 7 NEW DIGIMON EVOLUTION TEMPLATES (#41 .. #47, 7 & 8 STAGES!)
    # =========================================================================
    TemplateDef(
        stem="41_Digimon_Patamon_Mythical", short_key="41_digimon_patamon",
        theme=Theme(
            slug="digimon_patamon", name="DIGIMON PATAMON MYTHICAL", emoji="🪽",
            tagline_vi="Huy hiệu Hy Vọng (Crest of Hope) 7 cấp thần thoại: Digi-Egg → Poyomon → Tokomon → Patamon → Unimon → Hippogriffomon → Griffomon!",
            page="#FFFDF7", card="#FFFFFF", ink="#1E293B", muted="#64748B", line="#FDE68A",
            primary="#F59E0B", primary_dark="#B45309", on_primary="#FFFFFF", soft="#FEF3C7",
            chart_fill="#BAE6FD", chart_line="#F59E0B",
            week_head=["#F59E0B", "#60A5FA", "#6D28D9", "#F59E0B", "#3B82F6"],
            week_tint=["#FFFBEB", "#EFF6FF", "#F5F3FF", "#FFFBEB", "#F0F9FF"],
            week_check=["#B45309", "#2563EB", "#6D28D9", "#D97706", "#1D4ED8"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFFBEB", streak_mid="#FCD34D", streak_hi="#B45309",
            bar="#F59E0B", donut_rest="#E0F2FE",
            chart_title="MYTHICAL WING POWER • NĂNG LƯỢNG ĐÔI CÁNH HY VỌNG",
            num_stages=7,
            stage_names=[
                "Digi-Egg of Hope", "Poyomon", "Tokomon",
                "Patamon", "Unimon", "Hippogriffomon", "Griffomon",
            ],
        ),
        tracker_name="🪽 Patamon Digivolution",
        habits=[
            Habit("Thức dậy sớm & hít thở khí trời", goal=28, p=0.90),
            Habit("Vận động / chạy bộ ngoài trời 30p", goal=25, p=0.86),
            Habit("Hoàn thành 3 việc quan trọng nhất", goal=28, p=0.89),
            Habit("Uống đủ 2.5L nước tươi mát", goal=30, p=0.92),
            Habit("Học kỹ năng mới / ngoại ngữ 30p", goal=26, p=0.85),
            Habit("Đọc sách truyền cảm hứng 20 phút", goal=26, p=0.85),
            Habit("Viết 3 điều lạc quan & hy vọng", goal=28, p=0.88),
            Habit("Ngủ sớm phục hồi năng lượng 23h", goal=28, p=0.87),
        ],
        seed=410, label_tag="CREST OF HOPE", garden_label="PATAMON EVOLUTION",
        grown_label="🪽 MYTHICAL WING\nPOWER (≥80%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_digimon_patamon,
    ),
    TemplateDef(
        stem="42_Digimon_Palmon_Rose", short_key="42_digimon_palmon",
        theme=Theme(
            slug="digimon_palmon", name="DIGIMON PALMON ROSE", emoji="🌹",
            tagline_vi="Huy hiệu Chân Thành (Crest of Sincerity) 7 cấp tiên hoa: Digi-Egg → Yuramon → Tanemon → Palmon → Togemon → Lilimon → Rosemon!",
            page="#F6FBF4", card="#FFFFFF", ink="#14331A", muted="#5B7D60", line="#D4EED8",
            primary="#4CAF50", primary_dark="#1B5E20", on_primary="#FFFFFF", soft="#E8F5E9",
            chart_fill="#FBCFE8", chart_line="#EC4899",
            week_head=["#4CAF50", "#EC4899", "#2E7D32", "#BE123C", "#66BB6A"],
            week_tint=["#F0FDF4", "#FDF2F8", "#ECFDF5", "#FFF1F2", "#F4FBF4"],
            week_check=["#2E7D32", "#DB2777", "#15803D", "#BE123C", "#388E3C"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#F0FDF4", streak_mid="#86EFAC", streak_hi="#BE123C",
            bar="#EC4899", donut_rest="#FCE7F3",
            chart_title="BLOOMING ROSE GARDEN • VƯỜN HOA TIÊN NỞ RỘ",
            num_stages=7,
            stage_names=[
                "Digi-Egg of Sincerity", "Yuramon", "Tanemon",
                "Palmon", "Togemon", "Lilimon", "Rosemon",
            ],
        ),
        tracker_name="🌹 Palmon Digivolution",
        habits=[
            Habit("Chăm sóc da & uống 2L nước lọc", goal=30, p=0.92),
            Habit("Ăn nhiều rau xanh & trái cây tươi", goal=28, p=0.88),
            Habit("Yoga / Pilates giãn cơ 25 phút", goal=25, p=0.85),
            Habit("Hoàn thành việc trọng tâm hôm nay", goal=28, p=0.88),
            Habit("Đọc sách / trau dồi kiến thức 20p", goal=26, p=0.85),
            Habit("Chăm cây xanh & dọn góc sống 10p", goal=28, p=0.86),
            Habit("Viết nhật ký chân thành cuối ngày", goal=26, p=0.86),
            Habit("Ngủ sớm dưỡng nhan trước 23h00", goal=28, p=0.87),
        ],
        seed=420, label_tag="CREST OF SINCERITY", garden_label="PALMON EVOLUTION",
        grown_label="🌹 BLOOMING ROSE\nGARDEN (≥80%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_digimon_palmon,
    ),
    TemplateDef(
        stem="43_Digimon_Gomamon_Arctic", short_key="43_digimon_gomamon",
        theme=Theme(
            slug="digimon_gomamon", name="DIGIMON GOMAMON ARCTIC", emoji="🧊",
            tagline_vi="Huy hiệu Tin Cậy (Crest of Reliability) 8 cấp siêu tiến hóa: Digi-Egg → Pichimon → Bukamon → Gomamon → Ikkakumon → Zudomon → Vikemon → AncientMegatheriummon!",
            page="#F4FAFD", card="#FFFFFF", ink="#0F293A", muted="#57788E", line="#CBEAF6",
            primary="#06B6D4", primary_dark="#0E7490", on_primary="#FFFFFF", soft="#E0F7FA",
            chart_fill="#A5F3FC", chart_line="#06B6D4", chart_kind="column",
            week_head=["#06B6D4", "#8B5CF6", "#0284C7", "#D97706", "#0891B2"],
            week_tint=["#ECFEFF", "#F5F3FF", "#F0F9FF", "#FFFBEB", "#ECFEFF"],
            week_check=["#0E7490", "#6D28D9", "#0369A1", "#B45309", "#155E75"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#ECFEFF", streak_mid="#67E8F9", streak_hi="#0E7490",
            bar="#06B6D4", donut_rest="#CFFAFE",
            chart_title="VIKING RELIABILITY STREAK • BẢN LĨNH TIN CẬY MỖI NGÀY",
            num_stages=8,
            stage_names=[
                "Digi-Egg of Reliability", "Pichimon", "Bukamon", "Gomamon",
                "Ikkakumon", "Zudomon", "Vikemon", "AncientMegatherium",
            ],
        ),
        tracker_name="🧊 Gomamon Digivolution",
        habits=[
            Habit("Dậy đúng giờ & giữ cam kết sáng", goal=28, p=0.90),
            Habit("Rèn thể lực / bơi / cardio 30 phút", goal=25, p=0.86),
            Habit("Hoàn thành 100% deadline trong ngày", goal=28, p=0.89),
            Habit("Uống đủ 2.5L nước mát mỗi ngày", goal=30, p=0.92),
            Habit("Học chuyên môn / kỹ năng 30 phút", goal=26, p=0.86),
            Habit("Ghi chi tiêu & giữ kỷ luật tài chính", goal=28, p=0.88),
            Habit("Dọn gọn bàn & chuẩn bị ngày mai", goal=28, p=0.87),
            Habit("Ngủ đủ 8 tiếng nạp pin trước 23h", goal=28, p=0.87),
        ],
        seed=430, label_tag="CREST OF RELIABILITY", garden_label="GOMAMON 8-STAGE",
        grown_label="🛡️ VIKING RELIABILITY\nSTREAK (≥85%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_digimon_gomamon,
    ),
    TemplateDef(
        stem="44_Digimon_Guilmon_Crimson", short_key="44_digimon_guilmon",
        theme=Theme(
            slug="digimon_guilmon", name="DIGIMON GUILMON CRIMSON", emoji="⚔️",
            tagline_vi="Hiệp Sĩ Hoàng Gia & Digital Hazard 8 cấp tiến hóa: Digi-Egg → Jyarimon → Gigimon → Guilmon → Growlmon → WarGrowlmon → Gallantmon → Gallantmon Crimson Mode!",
            page="#FFF8F8", card="#FFFFFF", ink="#2B0E0E", muted="#8C5B5B", line="#FECACA",
            primary="#DC2626", primary_dark="#991B1B", on_primary="#FFFFFF", soft="#FEE2E2",
            chart_fill="#FCA5A5", chart_line="#DC2626", chart_kind="column",
            week_head=["#DC2626", "#B91C1C", "#475569", "#CA8A04", "#991B1B"],
            week_tint=["#FEF2F2", "#FFF1F2", "#F8FAFC", "#FEFCE8", "#FEF2F2"],
            week_check=["#B91C1C", "#991B1B", "#334155", "#A16207", "#7F1D1D"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FEF2F2", streak_mid="#F87171", streak_hi="#991B1B",
            bar="#DC2626", donut_rest="#FEE2E2",
            chart_title="ROYAL KNIGHT HONOR • PHONG ĐỘ HIỆP SĨ HOÀNG GIA",
            num_stages=8,
            stage_names=[
                "Digital Hazard Egg", "Jyarimon", "Gigimon", "Guilmon",
                "Growlmon", "WarGrowlmon", "Gallantmon", "Gallantmon Crimson",
            ],
        ),
        tracker_name="⚔️ Guilmon Digivolution",
        habits=[
            Habit("Thức dậy 6h00 & chinh phục việc khó", goal=28, p=0.90),
            Habit("Tập gym / rèn sức mạnh 35 phút", goal=25, p=0.87),
            Habit("2 phiên Deep Work không điện thoại", goal=28, p=0.89),
            Habit("Ăn đủ đạm & uống đủ 2.5L nước", goal=30, p=0.92),
            Habit("Học kỹ năng mũi nhọn 30 phút", goal=26, p=0.86),
            Habit("Đọc sách chiến lược / tư duy 20p", goal=26, p=0.85),
            Habit("Kiểm soát chi tiêu & không trì hoãn", goal=28, p=0.88),
            Habit("Tổng kết mục tiêu & ngủ trước 23h", goal=28, p=0.87),
        ],
        seed=440, label_tag="ROYAL KNIGHT HONOR", garden_label="GUILMON 8-STAGE",
        grown_label="👑 ROYAL KNIGHT\nHONOR (≥85%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_digimon_guilmon,
    ),
    TemplateDef(
        stem="45_Digimon_Terriermon_Mint", short_key="45_digimon_terriermon",
        theme=Theme(
            slug="digimon_terriermon", name="DIGIMON TERRIERMON MINT", emoji="🌿",
            tagline_vi="Tinh thần Momentai 7 cấp tiến hóa từ dễ thương tới cơ khí: Digi-Egg → Zerimon → Gummymon → Terriermon → Gargomon → Rapidmon → MegaGargomon!",
            page="#F5FDF8", card="#FFFFFF", ink="#0F2E22", muted="#52826E", line="#C6F3DC",
            primary="#059669", primary_dark="#065F46", on_primary="#FFFFFF", soft="#D1FAE5",
            chart_fill="#A7F3D0", chart_line="#059669",
            week_head=["#10B981", "#059669", "#475569", "#F43F5E", "#047857"],
            week_tint=["#ECFDF5", "#F0FDF4", "#F8FAFC", "#FFF1F2", "#ECFDF5"],
            week_check=["#059669", "#047857", "#334155", "#E11D48", "#065F46"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#ECFDF5", streak_mid="#6EE7B7", streak_hi="#047857",
            bar="#059669", donut_rest="#D1FAE5",
            chart_title="MOMENTAI ZEN SCORE • NHỊP SỐNG BÌNH TĨNH & ĐỀU ĐẶN",
            num_stages=7,
            stage_names=[
                "Momentai Digi-Egg", "Zerimon", "Gummymon",
                "Terriermon", "Gargomon", "Rapidmon", "MegaGargomon",
            ],
        ),
        tracker_name="🌿 Terriermon Digivolution",
        habits=[
            Habit("Dậy nhẹ nhàng & hít thở Momentai", goal=28, p=0.90),
            Habit("Đi bộ / chạy bộ thư giãn 25 phút", goal=25, p=0.86),
            Habit("Hoàn thành 3 đầu việc ưu tiên", goal=28, p=0.89),
            Habit("Uống đủ 2L nước & nghỉ mắt 20-20-20", goal=30, p=0.92),
            Habit("Học kỹ năng công nghệ / ngoại ngữ", goal=26, p=0.85),
            Habit("Đọc sách / nghe podcast 20 phút", goal=26, p=0.85),
            Habit("Dọn gọn góc làm việc 10 phút", goal=28, p=0.87),
            Habit("Thư giãn không màn hình trước ngủ", goal=28, p=0.86),
        ],
        seed=450, label_tag="MOMENTAI ZEN", garden_label="TERRIERMON EVOLUTION",
        grown_label="💚 MOMENTAI ZEN\nSCORE (≥80%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_digimon_terriermon,
    ),
    TemplateDef(
        stem="46_Digimon_Renamon_Kuzuhamon", short_key="46_digimon_renamon",
        theme=Theme(
            slug="digimon_renamon", name="DIGIMON RENAMON KUZUHAMON", emoji="⛩️",
            tagline_vi="Đền Thờ Hồ Ly 8 cấp tiến hóa Tâm Tĩnh: Digi-Egg → Relemon → Viximon → Renamon → Youkomon → Doumon → Kuzuhamon → Kuzuhamon Miko Mode!",
            page="#FBF9FF", card="#FFFFFF", ink="#1F1630", muted="#73638F", line="#E4D7FB",
            primary="#5B21B6", primary_dark="#3B0764", on_primary="#FFFFFF", soft="#EDE9FE",
            chart_fill="#DDD6FE", chart_line="#7C3AED",
            week_head=["#5B21B6", "#CA8A04", "#E11D48", "#7C3AED", "#4C1D95"],
            week_tint=["#F5F3FF", "#FEFCE8", "#FFF1F2", "#FAF5FF", "#F5F3FF"],
            week_check=["#5B21B6", "#A16207", "#BE123C", "#6D28D9", "#4C1D95"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#F5F3FF", streak_mid="#C4B5FD", streak_hi="#4C1D95",
            bar="#7C3AED", donut_rest="#EDE9FE",
            chart_title="SPIRIT FOCUS • TÂM TĨNH & CHÁNH NIỆM MỖI NGÀY",
            num_stages=8,
            stage_names=[
                "Mystic Kitsune Egg", "Relemon", "Viximon", "Renamon",
                "Youkomon", "Doumon", "Kuzuhamon", "Kuzuhamon Miko",
            ],
        ),
        tracker_name="⛩️ Renamon Digivolution",
        habits=[
            Habit("Thiền tĩnh tâm / hít thở sâu 15p", goal=28, p=0.90),
            Habit("Yoga / giãn cơ linh hoạt 25 phút", goal=25, p=0.86),
            Habit("Deep Work tập trung cao độ 2 giờ", goal=28, p=0.89),
            Habit("Uống đủ 2L nước & trà thanh lọc", goal=30, p=0.92),
            Habit("Đọc sách triết lý / chuyên sâu 25p", goal=26, p=0.86),
            Habit("Học ngoại ngữ / sáng tạo 25 phút", goal=26, p=0.85),
            Habit("Viết nhật ký phản tư & biết ơn", goal=28, p=0.88),
            Habit("Tắt thiết bị sớm & ngủ đủ 8 tiếng", goal=28, p=0.87),
        ],
        seed=460, label_tag="SPIRIT FOCUS", garden_label="RENAMON 8-STAGE",
        grown_label="🔮 SPIRIT FOCUS\nTÂM TĨNH (≥85%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_digimon_renamon,
    ),
    TemplateDef(
        stem="47_Digimon_Tentomon_Electro", short_key="47_digimon_tentomon",
        theme=Theme(
            slug="digimon_tentomon", name="DIGIMON TENTOMON ELECTRO", emoji="⚡",
            tagline_vi="Huy hiệu Tri Thức (Crest of Knowledge) 7 cấp sấm sét: Digi-Egg → Bubbmon → Mochimon → Tentomon → Kabuterimon → MegaKabuterimon → HerakleKabuterimon!",
            page="#F5F6FF", card="#FFFFFF", ink="#1E1B4B", muted="#636694", line="#D4D8FA",
            primary="#4F46E5", primary_dark="#312E81", on_primary="#FFFFFF", soft="#E0E7FF",
            chart_fill="#C7D2FE", chart_line="#4F46E5",
            week_head=["#4F46E5", "#EF4444", "#F59E0B", "#4338CA", "#6366F1"],
            week_tint=["#EEF2FF", "#FEF2F2", "#FFFBEB", "#EEF2FF", "#F5F3FF"],
            week_check=["#4338CA", "#DC2626", "#B45309", "#3730A3", "#4F46E5"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#EEF2FF", streak_mid="#A5B4FC", streak_hi="#312E81",
            bar="#4F46E5", donut_rest="#E0E7FF",
            chart_title="KNOWLEDGE VOLTAGE • ĐIỆN ÁP TRI THỨC MỖI NGÀY",
            num_stages=7,
            stage_names=[
                "Digi-Egg of Knowledge", "Bubbmon", "Mochimon",
                "Tentomon", "Kabuterimon", "MegaKabuterimon", "HerakleKabuteri",
            ],
        ),
        tracker_name="⚡ Tentomon Digivolution",
        habits=[
            Habit("Dậy sớm & lên kế hoạch học tập", goal=28, p=0.90),
            Habit("Học lập trình / chuyên ngành 45p", goal=26, p=0.88),
            Habit("Hoàn thành 2 phiên Deep Work sâu", goal=28, p=0.89),
            Habit("Uống đủ 2.5L nước giữ não tỉnh táo", goal=30, p=0.92),
            Habit("Đọc tài liệu / sách kiến thức 25p", goal=26, p=0.86),
            Habit("Tập thể dục / chạy bộ 25 phút", goal=25, p=0.84),
            Habit("Ghi chú bài học mới (Second Brain)", goal=28, p=0.87),
            Habit("Ngủ đủ giấc bảo vệ trí nhớ 23h", goal=28, p=0.86),
        ],
        seed=470, label_tag="CREST OF KNOWLEDGE", garden_label="TENTOMON EVOLUTION",
        grown_label="💡 KNOWLEDGE\nVOLTAGE (≥80%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_digimon_tentomon,
    ),
    # ----------------------------------------------------------------------- #
    #  BATCH 7 — 13 BESPOKE CAPYBARA CHILL COLLECTION TEMPLATES (#48..#60, v3.9)
    # ----------------------------------------------------------------------- #
    TemplateDef(
        stem="48_Capybara_Avocado_Zen", short_key="48_capybara_avocado",
        theme=Theme(
            slug="capybara_avocado", name="CAPYBARA AVOCADO ZEN", emoji="🥑",
            tagline_vi="Phiên bản đặc biệt Capybara Bơ Xanh vẽ tay độc quyền: Bé bơ ló mặt → Thuyền bơ ngủ trưa → Đội bơ → Ôm bơ → Áo choàng bơ → Vua Bơ Zen!",
            page="#F6FAEE", card="#FFFFFF", ink="#2F3B1F", muted="#6E7F54", line="#DCE8C5",
            primary="#65A30D", primary_dark="#3F6212", on_primary="#FFFFFF", soft="#ECFCCB",
            chart_fill="#BEF264", chart_line="#4D7C0F", chart_kind="area",
            week_head=["#65A30D", "#84CC16", "#4D7C0F", "#854D0E", "#A3E635"],
            week_tint=["#F4FCE6", "#F7FEE7", "#EFF8DE", "#FDF8EE", "#F7FEE7"],
            week_check=["#3F6212", "#4D7C0F", "#365314", "#854D0E", "#4D7C0F"],
            week_on=["#FFFFFF", "#2F3B1F", "#FFFFFF", "#FFFFFF", "#2F3B1F"],
            streak_lo="#F7FEE7", streak_mid="#BEF264", streak_hi="#3F6212",
            bar="#65A30D", donut_rest="#E4F2CE",
            chart_title="AVOCADO ZEN WELLNESS • NHỊP SỐNG LÀNH MẠNH MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Bé Bơ Ló Mặt", "Thuyền Bơ Ngủ", "Đội Bơ Mini",
                "Ôm Bơ Cười", "Áo Choàng Bơ", "Vua Bơ Zen!",
            ],
        ),
        tracker_name="🥑 Avocado Capybara",
        habits=[
            Habit("Uống 500ml nước ấm sáng sớm", goal=30, p=0.92),
            Habit("Ăn sáng healthy / giàu chất xơ", goal=28, p=0.88),
            Habit("Uống đủ 2.2L nước lọc mỗi ngày", goal=30, p=0.91),
            Habit("Đi bộ / giãn cơ 25 phút thư thái", goal=26, p=0.86),
            Habit("Ăn rau xanh & hạn chế đồ chiên", goal=26, p=0.85),
            Habit("Hít thở chánh niệm 10 phút chiều", goal=28, p=0.87),
            Habit("Đọc sách / nghe podcast 20 phút", goal=26, p=0.84),
            Habit("Tắt màn hình sớm & ngủ trước 23h", goal=28, p=0.86),
        ],
        seed=480, label_tag="AVOCADO ZEN SPECIAL", garden_label="AVOCADO CAPYBARA",
        grown_label="🥑 AVOCADO ZEN\nDAYS (≥75%):",
        tracker_capture_range="A1:AN48",
        addon_fn=_addon_capy_avocado,
    ),
    TemplateDef(
        stem="49_Capybara_Yuzu_Onsen_Spa", short_key="49_capybara_onsen",
        theme=Theme(
            slug="capybara_onsen", name="CAPYBARA YUZU ONSEN SPA", emoji="🍊",
            tagline_vi="Thư giãn chuẩn Nhật cùng Capybara ngâm suối khoáng nóng & cam Yuzu ấm áp + 5 đồng hồ Donut bình an mỗi tuần!",
            page="#FFFBF2", card="#FFFFFF", ink="#432818", muted="#8D6E59", line="#F1DEC6",
            primary="#F97316", primary_dark="#9A5B2C", on_primary="#FFFFFF", soft="#FFEDD5",
            chart_fill="#FDBA74", chart_line="#EA580C", chart_kind="column",
            week_head=["#F97316", "#FB923C", "#38BDF8", "#D97706", "#C2410C"],
            week_tint=["#FFF7ED", "#FFF9F0", "#F0F9FF", "#FFFBEB", "#FFF5EB"],
            week_check=["#C2410C", "#EA580C", "#0284C7", "#B45309", "#9A3412"],
            week_on=["#FFFFFF", "#432818", "#0C4A6E", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFF7ED", streak_mid="#FDBA74", streak_hi="#C2410C",
            bar="#F97316", donut_rest="#FDE6C9",
            chart_title="YUZU ONSEN SPA FLOW • NĂNG LƯỢNG THƯ THÁI MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Bồn Gỗ Hinoki", "Duỗi Người Spa", "Chibi Cam Yuzu",
                "Chill Cam Vàng", "Chăn Ấm Trà Nóng", "Suối Nóng Yuzu!",
            ],
        ),
        tracker_name="🍊 Yuzu Onsen Capy",
        habits=[
            Habit("Thức dậy nhẹ nhàng không bấm snooze", goal=28, p=0.88),
            Habit("Uống trà ấm / nước chanh buổi sáng", goal=30, p=0.92),
            Habit("Giãn cổ vai gáy 10 phút giữa giờ", goal=28, p=0.87),
            Habit("Đi bộ hít thở khí trời 20 phút", goal=25, p=0.85),
            Habit("Ăn tối nhẹ nhàng trước 19h30", goal=26, p=0.84),
            Habit("Tắm nước ấm thư giãn cuối ngày", goal=30, p=0.93),
            Habit("Ghi 3 điều bình yên trong ngày", goal=28, p=0.88),
            Habit("Ngủ sâu đủ 7.5–8 tiếng mỗi đêm", goal=28, p=0.86),
        ],
        seed=490, label_tag="YUZU ONSEN SPA", garden_label="YUZU ONSEN",
        grown_label="♨️ ONSEN CALM\nDAYS (≥75%):",
        tracker_capture_range="A1:AN48",
        addon_fn=_addon_capy_onsen,
    ),
    TemplateDef(
        stem="50_Capybara_Pip_Puddle_Besties", short_key="50_capybara_pip_puddle",
        theme=Theme(
            slug="capybara_pip_puddle", name="CAPYBARA PIP & PUDDLE BESTIES", emoji="💕",
            tagline_vi="Bộ đôi bạn thân Pip & Puddle tông Hồng Phấn & Tím Lavender đáng yêu — cùng nhau tích điểm gắn kết suốt 5 tuần!",
            page="#FFF9FA", card="#FFFFFF", ink="#4A2545", muted="#936B8E", line="#F1D5E6",
            primary="#F472B6", primary_dark="#7C3AED", on_primary="#FFFFFF", soft="#FCE7F3",
            chart_fill="#DDD6FE", chart_line="#EC4899", chart_kind="line", chart_markers=True,
            week_head=["#F472B6", "#A78BFA", "#EC4899", "#8B5CF6", "#F9A8D4"],
            week_tint=["#FFF5F8", "#F7F4FF", "#FFF3F7", "#F5F3FF", "#FFF7FA"],
            week_check=["#DB2777", "#7C3AED", "#BE185D", "#6D28D9", "#EC4899"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#4A2545"],
            streak_lo="#FDF2F8", streak_mid="#F9A8D4", streak_hi="#7C3AED",
            bar="#A78BFA", donut_rest="#F3E2F4",
            chart_title="PIP & PUDDLE BOND CURVE • ĐƯỜNG CONG GẮN KẾT MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Ngủ Gối Đôi", "Đôi Bạn Tò Mò", "Chào Ngày Mới!",
                "Tiệc Bánh Quy", "Chung Khăn Ấm", "Gửi Yêu Thương!",
            ],
        ),
        tracker_name="💕 Pip & Puddle Capy",
        habits=[
            Habit("Mỉm cười & uống ly nước buổi sáng", goal=30, p=0.92),
            Habit("Nhắn hỏi thăm gia đình / bạn thân", goal=26, p=0.87),
            Habit("Hoàn thành 3 việc ưu tiên trong ngày", goal=28, p=0.89),
            Habit("Vận động / nhảy nhẹ vui vẻ 20 phút", goal=25, p=0.84),
            Habit("Nói lời cảm ơn / khen ngợi 1 người", goal=28, p=0.88),
            Habit("Đọc sách / học điều mới 20 phút", goal=26, p=0.85),
            Habit("Dọn gọn góc bàn xinh trước khi nghỉ", goal=28, p=0.87),
            Habit("Đi ngủ đúng giờ & chúc ngủ ngon", goal=28, p=0.86),
        ],
        seed=500, label_tag="PIP & PUDDLE DUO", garden_label="BESTIE DUO",
        grown_label="💕 BESTIE BOND\nDAYS (≥75%):",
        tracker_capture_range="A1:AN47",
        addon_fn=_addon_capy_pip_puddle,
    ),
    TemplateDef(
        stem="51_Capybara_Boba_Lily_Pond", short_key="51_capybara_boba_pond",
        theme=Theme(
            slug="capybara_boba_pond", name="CAPYBARA BOBA LILY POND", emoji="🧋",
            tagline_vi="Capybara ngồi lá sen uống trà sữa dâu trên hồ xanh trong vắt + bộ đếm tự động tích ly Boba thưởng mỗi tuần!",
            page="#EFF8FF", card="#FFFFFF", ink="#1E3A5F", muted="#5F82A6", line="#CBE5FB",
            primary="#0EA5E9", primary_dark="#0369A1", on_primary="#FFFFFF", soft="#E0F2FE",
            chart_fill="#7DD3FC", chart_line="#0284C7", chart_kind="column",
            week_head=["#0EA5E9", "#22C55E", "#F472B6", "#38BDF8", "#10B981"],
            week_tint=["#F0F9FF", "#F0FDF4", "#FDF2F8", "#F0F9FF", "#ECFDF5"],
            week_check=["#0284C7", "#15803D", "#DB2777", "#0369A1", "#047857"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#0C4A6E", "#FFFFFF"],
            streak_lo="#E0F2FE", streak_mid="#7DD3FC", streak_hi="#0369A1",
            bar="#F472B6", donut_rest="#D6ECFA",
            chart_title="BOBA LILY POND • TÍCH ĐIỂM TRÀ SỮA HỒ SEN MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Ly Boba Lá Sen", "Trà Sữa Đá", "Bơi Hồ Lau Sậy",
                "Đội Lá Sen Xanh", "Boba Đường Đen", "Vua Boba Hồ Sen!",
            ],
        ),
        tracker_name="🧋 Boba Lily Capy",
        habits=[
            Habit("Uống 2L nước lọc trước khi uống ngọt", goal=30, p=0.92),
            Habit("Không uống nước ngọt có ga trong ngày", goal=26, p=0.84),
            Habit("Hoàn thành Deep Work 90 phút sáng", goal=26, p=0.87),
            Habit("Đi bộ 6.000 bước giữ dáng khỏe", goal=26, p=0.85),
            Habit("Ăn trái cây tươi / sữa chua ít đường", goal=28, p=0.88),
            Habit("Ghi chép chi tiêu đồ uống & ăn vặt", goal=28, p=0.89),
            Habit("Đọc sách / học kỹ năng 20 phút", goal=26, p=0.86),
            Habit("Ngủ sớm trước 23h00 phục hồi da", goal=28, p=0.85),
        ],
        seed=510, label_tag="BOBA LILY POND", garden_label="BOBA POND",
        grown_label="🧋 BOBA POND\nDAYS (≥75%):",
        tracker_capture_range="A1:AN46",
        addon_fn=_addon_capy_boba_pond,
    ),
    TemplateDef(
        stem="52_Capybara_Bookworm_Study", short_key="52_capybara_bookworm",
        theme=Theme(
            slug="capybara_bookworm", name="CAPYBARA BOOKWORM STUDY", emoji="📚",
            tagline_vi="Góc học tập Capy & Chaptered tông giấy kem cổ điển, kèm bảng Giờ Học + Số Trang Sách & biểu đồ cột tập trung!",
            page="#FFFDF5", card="#FFFFFF", ink="#3B2414", muted="#8C735B", line="#EFE1BE",
            primary="#CA8A04", primary_dark="#854D0E", on_primary="#FFFFFF", soft="#FEF9C3",
            chart_fill="#FDE047", chart_line="#CA8A04", chart_kind="area",
            week_head=["#CA8A04", "#0284C7", "#EC4899", "#D97706", "#0D9488"],
            week_tint=["#FFFDF0", "#F0F9FF", "#FDF2F8", "#FFFBEB", "#F0FDFA"],
            week_check=["#854D0E", "#0369A1", "#BE185D", "#B45309", "#0F766E"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FEFCE8", streak_mid="#FDE047", streak_hi="#854D0E",
            bar="#CA8A04", donut_rest="#F5ECCE",
            chart_title="CAPY & CHAPTERED • ĐƯỜNG CONG HỌC TẬP MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Chồng Sách Màu", "Ghi Chép Bút Chì", "Học Trên Laptop",
                "Bảng Chữ ABC", "Ngồi Chồng Sách", "Capy & Chaptered!",
            ],
        ),
        tracker_name="📚 Bookworm Capy",
        habits=[
            Habit("Đọc tối thiểu 15 trang sách mỗi ngày", goal=28, p=0.90),
            Habit("Hoàn thành 2 phiên Pomodoro tập trung", goal=28, p=0.89),
            Habit("Học ngoại ngữ / từ vựng mới 20 phút", goal=26, p=0.86),
            Habit("Ghi chú tóm tắt bài học vào sổ tay", goal=26, p=0.85),
            Habit("Không lướt mạng xã hội khi đang học", goal=26, p=0.83),
            Habit("Uống đủ nước & nghỉ mắt mỗi 45 phút", goal=30, p=0.91),
            Habit("Ôn lại Flashcards / kiến thức cũ", goal=26, p=0.87),
            Habit("Chuẩn bị lịch học cho ngày hôm sau", goal=28, p=0.88),
        ],
        seed=520, label_tag="CAPY & CHAPTERED", garden_label="STUDY LIBRARY",
        grown_label="📚 BOOKWORM\nDAYS (≥75%):",
        tracker_capture_range="A1:AN50",
        addon_fn=_addon_capy_bookworm,
    ),
    TemplateDef(
        stem="53_Capybara_Lofi_Picnic_Beats", short_key="53_capybara_lofi_picnic",
        theme=Theme(
            slug="capybara_lofi_picnic", name="CAPYBARA LOFI PICNIC BEATS", emoji="🎧",
            tagline_vi="Đeo tai nghe xanh nghe nhạc Lofi trên thảm picnic caro đỏ — theo dõi số phút Deep Flow & playlist yêu thích mỗi ngày!",
            page="#F0F7FF", card="#FFFFFF", ink="#1E293B", muted="#64748B", line="#D0E3FA",
            primary="#2563EB", primary_dark="#1D4ED8", on_primary="#FFFFFF", soft="#DBEAFE",
            chart_fill="#93C5FD", chart_line="#2563EB", chart_kind="line", chart_markers=True,
            week_head=["#2563EB", "#EF4444", "#3B82F6", "#F87171", "#1D4ED8"],
            week_tint=["#EFF6FF", "#FEF2F2", "#F0F7FF", "#FFF5F5", "#EEF2FF"],
            week_check=["#1D4ED8", "#DC2626", "#2563EB", "#B91C1C", "#1E40AF"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#EFF6FF", streak_mid="#93C5FD", streak_hi="#1D4ED8",
            bar="#EF4444", donut_rest="#DBEAFE",
            chart_title="LOFI PICNIC BEATS • NHỊP ĐIỆU DEEP FLOW MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Giỏ Picnic Caro", "Dạo Bước Chill", "Guitar Trái Tim",
                "Đôi Bạn Phiêu", "Bánh Mì Picnic", "Lofi Picnic King!",
            ],
        ),
        tracker_name="🎧 Lofi Picnic Capy",
        habits=[
            Habit("Bật Lofi & vào phiên Deep Flow 60p", goal=28, p=0.90),
            Habit("Tắt thông báo điện thoại khi làm việc", goal=26, p=0.85),
            Habit("Viết 3 đầu việc quan trọng nhất sáng", goal=28, p=0.89),
            Habit("Nghỉ trưa nghe nhạc thư giãn 15 phút", goal=26, p=0.87),
            Habit("Ra ngoài hít thở & đi dạo buổi chiều", goal=25, p=0.84),
            Habit("Uống đủ 2L nước & ăn trái cây tươi", goal=30, p=0.92),
            Habit("Đọc sách / sáng tạo không áp lực 20p", goal=26, p=0.86),
            Habit("Nghe nhạc nhẹ & ngủ đúng giờ 23h00", goal=28, p=0.86),
        ],
        seed=530, label_tag="LOFI PICNIC BEATS", garden_label="LOFI PICNIC",
        grown_label="🎧 LOFI FLOW\nDAYS (≥75%):",
        tracker_capture_range="A1:AN47",
        addon_fn=_addon_capy_lofi_picnic,
    ),
    TemplateDef(
        stem="54_Capybara_Foodie_Snack_Club", short_key="54_capybara_foodie",
        theme=Theme(
            slug="capybara_foodie", name="CAPYBARA FOODIE SNACK CLUB", emoji="🍔",
            tagline_vi="Câu lạc bộ ẩm thực Capybara vui nhộn: Sữa dâu → Dưa hấu → Bắp rang → Pizza → Burger King + bảng Mở Khóa Món Ngon!",
            page="#FFFBEB", card="#FFFFFF", ink="#451A03", muted="#926C48", line="#FDE68A",
            primary="#EF4444", primary_dark="#B91C1C", on_primary="#FFFFFF", soft="#FEF3C7",
            chart_fill="#FCD34D", chart_line="#EF4444", chart_kind="column",
            week_head=["#EF4444", "#F59E0B", "#10B981", "#F97316", "#DC2626"],
            week_tint=["#FEF2F2", "#FFFBEB", "#ECFDF5", "#FFF7ED", "#FEF2F2"],
            week_check=["#B91C1C", "#B45309", "#047857", "#C2410C", "#991B1B"],
            week_on=["#FFFFFF", "#451A03", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFFBEB", streak_mid="#FCD34D", streak_hi="#DC2626",
            bar="#F59E0B", donut_rest="#FDE8B0",
            chart_title="FOODIE SNACK CLUB • TIẾN ĐỘ MỞ KHÓA THỰC ĐƠN",
            num_stages=6,
            stage_names=[
                "Hộp Sữa Dâu", "Uống Sữa Ngon", "Dưa Hấu Mát",
                "Bắp Rang Bơ", "Lát Pizza Phô Mai", "Vua Burger!",
            ],
        ),
        tracker_name="🍔 Foodie Capybara",
        habits=[
            Habit("Ăn sáng đủ chất không bỏ bữa sáng", goal=28, p=0.90),
            Habit("Tự nấu ăn / mang cơm trưa ngon sạch", goal=24, p=0.84),
            Habit("Ăn đủ 2 phần rau xanh & trái cây", goal=28, p=0.88),
            Habit("Uống đủ 2L nước lọc thanh lọc cơ thể", goal=30, p=0.92),
            Habit("Không ăn vặt khuya sau 21h00", goal=26, p=0.82),
            Habit("Ghi chép chi tiêu ăn uống trong ngày", goal=28, p=0.89),
            Habit("Đi bộ tiêu hóa 20 phút sau ăn", goal=26, p=0.85),
            Habit("Dọn rửa bếp gọn gàng trước khi ngủ", goal=28, p=0.87),
        ],
        seed=540, label_tag="FOODIE SNACK CLUB", garden_label="FOODIE CLUB",
        grown_label="🍔 FOODIE TREAT\nDAYS (≥75%):",
        tracker_capture_range="A1:AN46",
        addon_fn=_addon_capy_foodie,
    ),
    TemplateDef(
        stem="55_Capybara_Dino_Hoodie_Play", short_key="55_capybara_dino_hoodie",
        theme=Theme(
            slug="capybara_dino_hoodie", name="CAPYBARA DINO HOODIE PLAY", emoji="🦕",
            tagline_vi="Capybara diện áo khoác Khủng Long Xanh siêu cưng cùng bạn Vịt Vàng, thanh tiến độ 5 tuần pastel & điểm niềm vui mỗi ngày!",
            page="#F4FBF6", card="#FFFFFF", ink="#14532D", muted="#5B866B", line="#D0EED8",
            primary="#16A34A", primary_dark="#15803D", on_primary="#FFFFFF", soft="#DCFCE7",
            chart_fill="#86EFAC", chart_line="#16A34A", chart_kind="area",
            week_head=["#16A34A", "#EAB308", "#FB923C", "#22C55E", "#84CC16"],
            week_tint=["#F0FDF4", "#FEFCE8", "#FFF7ED", "#ECFDF5", "#F7FEE7"],
            week_check=["#15803D", "#A16207", "#C2410C", "#047857", "#4D7C0F"],
            week_on=["#FFFFFF", "#422006", "#FFFFFF", "#FFFFFF", "#14532D"],
            streak_lo="#F0FDF4", streak_mid="#86EFAC", streak_hi="#15803D",
            bar="#EAB308", donut_rest="#D6F5DF",
            chart_title="DINO HOODIE PLAYLAND • NĂNG LƯỢNG VUI VẺ MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Bé Dino Ngủ", "Chui Áo Dino", "Khoác Áo Dino",
                "Dino Nhảy Vui", "Dino Vui Nhộn", "Vua Dino Hoodie!",
            ],
        ),
        tracker_name="🦕 Dino Hoodie Capy",
        habits=[
            Habit("Dậy sớm vươn vai đón nắng mai", goal=28, p=0.89),
            Habit("Vận động vui vẻ / thể thao 30 phút", goal=25, p=0.86),
            Habit("Uống đủ nước & ăn trái cây tươi", goal=30, p=0.92),
            Habit("Dành 20 phút cho sở thích yêu thích", goal=26, p=0.88),
            Habit("Hoàn thành công việc đúng hạn", goal=28, p=0.87),
            Habit("Học thêm 1 điều thú vị mỗi ngày", goal=26, p=0.85),
            Habit("Cười thật tươi & ghi 1 niềm vui nhỏ", goal=28, p=0.90),
            Habit("Ngủ sớm đủ giấc trước 23h00", goal=28, p=0.86),
        ],
        seed=550, label_tag="DINO HOODIE PLAY", garden_label="DINO PLAYLAND",
        grown_label="🦕 DINO PLAY\nDAYS (≥75%):",
        tracker_capture_range="A1:AN47",
        addon_fn=_addon_capy_dino_hoodie,
    ),
    TemplateDef(
        stem="56_Capybara_Apple_Orchard_Sweet", short_key="56_capybara_apple_orchard",
        theme=Theme(
            slug="capybara_apple_orchard", name="CAPYBARA APPLE ORCHARD SWEET", emoji="🍎",
            tagline_vi="Vườn táo đỏ ngọt lành tông Cam Đào & Đỏ Táo giòn rụm — đếm từng quả táo thu hoạch & lưu giữ 3 điều biết ơn mỗi tháng!",
            page="#FFF6ED", card="#FFFFFF", ink="#4C1D24", muted="#95656C", line="#F9D5C5",
            primary="#E11D48", primary_dark="#9F1239", on_primary="#FFFFFF", soft="#FFE4E6",
            chart_fill="#FDA4AF", chart_line="#E11D48", chart_kind="column",
            week_head=["#E11D48", "#16A34A", "#F43F5E", "#22C55E", "#FB7185"],
            week_tint=["#FFF1F2", "#F0FDF4", "#FFF5F6", "#ECFDF5", "#FFF7F7"],
            week_check=["#BE123C", "#15803D", "#E11D48", "#047857", "#9F1239"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFF1F2", streak_mid="#FDA4AF", streak_hi="#BE123C",
            bar="#16A34A", donut_rest="#FADCE0",
            chart_title="APPLE ORCHARD HARVEST • SẢN LƯỢNG TÁO ĐỎ MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Quả Táo Đỏ Tươi", "Capy Ngủ Ngoan", "Ngước Nhìn Vườn",
                "Lon Ton Hái Táo", "Ôm Trái Tim Hồng", "Ôm Táo Khổng Lồ!",
            ],
        ),
        tracker_name="🍎 Apple Orchard Capy",
        habits=[
            Habit("Ăn 1 quả táo / trái cây tươi mỗi ngày", goal=28, p=0.90),
            Habit("Uống đủ 2L nước lọc tinh khiết", goal=30, p=0.92),
            Habit("Tập thể dục / chạy bộ nhẹ 25 phút", goal=25, p=0.85),
            Habit("Hoàn thành 3 việc quan trọng sáng", goal=28, p=0.89),
            Habit("Ghi lại 1 điều ngọt ngào biết ơn", goal=28, p=0.88),
            Habit("Đọc sách / trau dồi bản thân 20 phút", goal=26, p=0.86),
            Habit("Ghi chi tiêu & tiết kiệm mỗi ngày", goal=28, p=0.87),
            Habit("Đi ngủ sớm & nghỉ ngơi trọn vẹn", goal=28, p=0.86),
        ],
        seed=560, label_tag="APPLE ORCHARD SWEET", garden_label="APPLE ORCHARD",
        grown_label="🍎 APPLE HARVEST\nBASKETS (≥75%):",
        tracker_capture_range="A1:AN46",
        addon_fn=_addon_capy_apple_orchard,
    ),
    TemplateDef(
        stem="57_Capybara_Pink_Cloud_Chill", short_key="57_capybara_pink_chill",
        theme=Theme(
            slug="capybara_pink_chill", name="CAPYBARA PINK CLOUD CHILL", emoji="☁️",
            tagline_vi="Thiết kế Pastel Hồng Mây tối giản & êm dịu tuyệt đối — không rối mắt, thanh chill gọn gàng giúp bạn sống chậm nhẹ nhàng!",
            page="#FDF2F8", card="#FFFFFF", ink="#500724", muted="#9D5C79", line="#F5CFE2",
            primary="#DB2777", primary_dark="#9D174D", on_primary="#FFFFFF", soft="#FCE7F3",
            chart_fill="#F9A8D4", chart_line="#DB2777", chart_kind="area",
            week_head=["#F472B6", "#F9A8D4", "#EC4899", "#E879F9", "#DB2777"],
            week_tint=["#FFF5F9", "#FFF7FB", "#FFF2F8", "#FDF4FF", "#FFF4F9"],
            week_check=["#BE185D", "#DB2777", "#9D174D", "#A21CAF", "#BE185D"],
            week_on=["#FFFFFF", "#500724", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FDF2F8", streak_mid="#F9A8D4", streak_hi="#9D174D",
            bar="#F472B6", donut_rest="#F8DCEB",
            chart_title="PINK CLOUD CHILL • NHỊP SỐNG ÊM ÁI TỐI GIẢN",
            num_stages=6,
            stage_names=[
                "Gối Mây Hồng", "Que Kem Dâu", "Lăn Tròn Thư Thái",
                "Nụ Cười Dịu Dàng", "Bước Đi Vui Vẻ", "Ngâm Hồ Mây Hồng!",
            ],
        ),
        tracker_name="☁️ Pink Cloud Capy",
        habits=[
            Habit("Thức dậy chậm rãi & uống nước ấm", goal=28, p=0.90),
            Habit("Dưỡng da sáng & thoa chống nắng", goal=30, p=0.93),
            Habit("Uống đủ 2L nước & trà thảo mộc", goal=30, p=0.91),
            Habit("Giãn cơ nhẹ nhàng 15 phút mỗi ngày", goal=26, p=0.86),
            Habit("Tập trung hoàn thành việc chính", goal=28, p=0.88),
            Habit("Tránh tin tức tiêu cực & sống chậm", goal=26, p=0.85),
            Habit("Đọc 10 trang sách nhẹ nhàng buổi tối", goal=26, p=0.84),
            Habit("Ngủ sớm trước 23h trong bình yên", goal=28, p=0.87),
        ],
        seed=570, label_tag="PINK CLOUD MINIMAL", garden_label="PINK CLOUD",
        grown_label="☁️ PEACEFUL CHILL\nDAYS (≥75%):",
        tracker_capture_range="A1:AN43",
        addon_fn=_addon_capy_pink_chill,
    ),
    TemplateDef(
        stem="58_Capybara_Fairy_Party_Wish", short_key="58_capybara_fairy_party",
        theme=Theme(
            slug="capybara_fairy_party", name="CAPYBARA FAIRY PARTY WISH", emoji="🧚",
            tagline_vi="Tiệc Tiên Phép Màu tông Tím Lavender & Sao Vàng — tự động thắp sáng 5 Điều Ước Ngôi Sao khi bạn chinh phục từng cột mốc!",
            page="#F8F5FF", card="#FFFFFF", ink="#3B0764", muted="#7E5E99", line="#E3D5FA",
            primary="#9333EA", primary_dark="#6B21A8", on_primary="#FFFFFF", soft="#F3E8FF",
            chart_fill="#D8B4FE", chart_line="#9333EA", chart_kind="line", chart_markers=True,
            week_head=["#9333EA", "#EC4899", "#EAB308", "#A855F7", "#DB2777"],
            week_tint=["#FAF5FF", "#FDF2F8", "#FEFCE8", "#F5F3FF", "#FFF1F2"],
            week_check=["#7E22CE", "#DB2777", "#B45309", "#6B21A8", "#BE185D"],
            week_on=["#FFFFFF", "#FFFFFF", "#422006", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FAF5FF", streak_mid="#D8B4FE", streak_hi="#6B21A8",
            bar="#EAB308", donut_rest="#EDE0FC",
            chart_title="FAIRY PARTY WISH • HÀNH TRÌNH THẮP SÁNG ĐIỀU ƯỚC",
            num_stages=6,
            stage_names=[
                "Hộp Quà Hồng", "Ôm Ngôi Sao", "Ôm Trái Tim",
                "Đeo Kính Sao", "Vương Miện Quà", "Tiên Cánh Sao!",
            ],
        ),
        tracker_name="🧚 Fairy Party Capy",
        habits=[
            Habit("Viết 1 điều ước / mục tiêu nhỏ sáng", goal=28, p=0.90),
            Habit("Uống đủ nước & chăm sóc cơ thể", goal=30, p=0.92),
            Habit("Tập thể dục / nhảy theo nhạc 20p", goal=25, p=0.85),
            Habit("Hoàn thành công việc ưu tiên số 1", goal=28, p=0.89),
            Habit("Học kỹ năng sáng tạo / vẽ / viết", goal=26, p=0.86),
            Habit("Gửi năng lượng tích cực đến mọi người", goal=28, p=0.88),
            Habit("Tự thưởng niềm vui nhỏ cuối ngày", goal=28, p=0.87),
            Habit("Ngủ đủ giấc mơ đẹp trước 23h00", goal=28, p=0.86),
        ],
        seed=580, label_tag="FAIRY PARTY WISH", garden_label="FAIRY WISH",
        grown_label="⭐ STAR WISH\nDAYS (≥75%):",
        tracker_capture_range="A1:AN46",
        addon_fn=_addon_capy_fairy_party,
    ),
    TemplateDef(
        stem="59_Capybara_SelfCare_GlowUp", short_key="59_capybara_selfcare",
        theme=Theme(
            slug="capybara_selfcare", name="CAPYBARA SELFCARE GLOW-UP", emoji="🪞",
            tagline_vi="Lịch trình Glow-Up phân nhóm tự động ☀️ Sáng · 🌤️ Chiều · 🌙 Tối giúp bạn chăm da, giữ dáng & yêu thương bản thân trọn vẹn!",
            page="#FFF9FA", card="#FFFFFF", ink="#4C1D2A", muted="#9A6876", line="#F6D6DE",
            primary="#F43F5E", primary_dark="#BE123C", on_primary="#FFFFFF", soft="#FFE4E6",
            chart_fill="#FDA4AF", chart_line="#F43F5E", chart_kind="area",
            week_head=["#F43F5E", "#D97706", "#FB7185", "#9333EA", "#E11D48"],
            week_tint=["#FFF1F2", "#FFFBEB", "#FFF5F6", "#FAF5FF", "#FFF1F2"],
            week_check=["#BE123C", "#B45309", "#E11D48", "#7E22CE", "#9F1239"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFF1F2", streak_mid="#FDA4AF", streak_hi="#BE123C",
            bar="#F43F5E", donut_rest="#FADCE2",
            chart_title="SELFCARE GLOW-UP • HÀNH TRÌNH TỎA SÁNG MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Bé Gương Xinh", "Thức Dậy Sớm", "Đắp Mặt Nạ",
                "Soi Gương Glow", "Kính Tim Sành", "Nữ Hoàng Glow-Up!",
            ],
        ),
        tracker_name="🪞 SelfCare Glow Capy",
        habits=[
            # Morning (0..2)
            Habit("☀️ Skincare sáng & kem chống nắng", goal=30, p=0.94),
            Habit("☀️ Uống nước ấm & vận động 20 phút", goal=28, p=0.89),
            Habit("☀️ Ăn sáng giàu dinh dưỡng & vitamin", goal=28, p=0.88),
            # Afternoon (3..5)
            Habit("🌤️ Uống đủ 2.2L nước giữ ẩm da", goal=30, p=0.92),
            Habit("🌤️ Giữ tư thế thẳng & nghỉ mắt 10p", goal=28, p=0.86),
            Habit("🌤️ Ăn rau xanh, hạn chế đường ngọt", goal=26, p=0.84),
            # Evening (6..8)
            Habit("🌙 Tẩy trang & dưỡng da tối đầy đủ", goal=30, p=0.93),
            Habit("🌙 Đọc sách / viết nhật ký biết ơn", goal=26, p=0.86),
            Habit("🌙 Ngủ đẹp trước 23h đủ 8 tiếng", goal=28, p=0.87),
        ],
        seed=590, label_tag="SELFCARE GLOW-UP", garden_label="GLOW-UP STUDIO",
        grown_label="💐 RADIANT GLOW\nDAYS (≥75%):",
        tracker_capture_range="A1:AN46",
        addon_fn=_addon_capy_selfcare,
    ),
    TemplateDef(
        stem="60_Capybara_Snapshot_Traveler", short_key="60_capybara_traveler",
        theme=Theme(
            slug="capybara_traveler", name="CAPYBARA SNAPSHOT TRAVELER", emoji="📸",
            tagline_vi="Tông Cát Ấm & Xanh Cổ Điển Vintage Teal — đóng dấu hộ chiếu kỷ luật & lưu giữ Nhật Ký Ảnh Polaroid đáng nhớ mỗi tuần!",
            page="#FAF7F2", card="#FFFFFF", ink="#134E4A", muted="#63807C", line="#D9E6E2",
            primary="#0D9488", primary_dark="#115E59", on_primary="#FFFFFF", soft="#CCFBF1",
            chart_fill="#5EEAD4", chart_line="#0D9488", chart_kind="column",
            week_head=["#0D9488", "#EA580C", "#14B8A6", "#F97316", "#0F766E"],
            week_tint=["#F0FDFA", "#FFF7ED", "#F0FDFA", "#FFF7ED", "#ECFEFF"],
            week_check=["#0F766E", "#C2410C", "#0D9488", "#EA580C", "#115E59"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#F0FDFA", streak_mid="#5EEAD4", streak_hi="#115E59",
            bar="#EA580C", donut_rest="#D5EFEA",
            chart_title="SNAPSHOT TRAVELER • HÀNH TRÌNH KHÁM PHÁ MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Máy Ảnh Phim", "Quả Địa Cầu", "Trà Chiều Bạn",
                "Khám Phá Lá Sen", "Khăn Lữ Khách", "Chụp Khoảnh Khắc!",
            ],
        ),
        tracker_name="📸 Traveler Capy",
        habits=[
            Habit("Đi bộ khám phá 7.000 bước mỗi ngày", goal=26, p=0.87),
            Habit("Chụp 1 bức ảnh khoảnh khắc đẹp", goal=28, p=0.90),
            Habit("Học ngoại ngữ giao tiếp 20 phút", goal=26, p=0.86),
            Habit("Trích quỹ du lịch & ghi chép chi tiêu", goal=28, p=0.89),
            Habit("Uống đủ 2L nước giữ năng lượng bền", goal=30, p=0.92),
            Habit("Đọc sách / xem tư liệu vùng đất mới", goal=26, p=0.85),
            Habit("Viết 2 dòng nhật ký hành trình ngày", goal=28, p=0.88),
            Habit("Ngủ đủ giấc sạc pin cho ngày mai", goal=28, p=0.86),
        ],
        seed=600, label_tag="SNAPSHOT TRAVELER", garden_label="TRAVEL PASSPORT",
        grown_label="🛂 PASSPORT\nSTAMPS (≥75%):",
        tracker_capture_range="A1:AN46",
        addon_fn=_addon_capy_traveler,
    ),
    # =========================================================================
    #  BATCH 8: 10 BESPOKE LOOPY PASTEL TEMPLATES (#61 .. #70)
    # =========================================================================
    TemplateDef(
        stem="61_Loopy_Red_Bow_Glow_Up", short_key="61_loopy_red_bow",
        theme=Theme(
            slug="loopy_red_bow", name="LOOPY RED BOW GLOW-UP", emoji="🎀",
            tagline_vi="Hải ly hồng Loopy Nơ Đỏ siêu đáng yêu — từ lúc quên việc cuống cuồng trước bảng trống đến bình tĩnh thắt nơ đỏ, tick chăm chú & hoàn thành 100%!",
            page="#FFF8EA", card="#FFFFFF", ink="#5A2A32", muted="#9C6B73", line="#F2D7DC",
            primary="#D85A68", primary_dark="#A63442", on_primary="#FFFFFF", soft="#FDECEF",
            chart_fill="#F6A6B2", chart_line="#D85A68", chart_kind="area",
            week_head=["#D85A68", "#F6A6B2", "#8BB2C9", "#E67E8A", "#D85A68"],
            week_tint=["#FFF5F7", "#FFF8F9", "#F3F8FB", "#FFF5F7", "#FFF7F0"],
            week_check=["#A63442", "#C94859", "#4B7A96", "#B84050", "#A63442"],
            week_on=["#FFFFFF", "#5A2A32", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFF8EA", streak_mid="#F6A6B2", streak_hi="#A63442",
            bar="#D85A68", donut_rest="#FADCE2",
            chart_title="LOOPY RED BOW GLOW-UP • HÀNH TRÌNH TỎA SÁNG MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Quên Việc!!", "Ôm Má Bình Tĩnh", "Thắt Nơ Cầm Bút",
                "Chăm Chú Tick", "Gần Kín Bảng", "Hoàn Thành 100%",
            ],
        ),
        tracker_name="🎀 Loopy Red Bow",
        habits=[
            Habit("Thức dậy đúng giờ & hít thở sâu 3p", goal=28, p=0.90),
            Habit("Skincare sáng tối & thoa chống nắng", goal=30, p=0.93),
            Habit("Uống đủ 2L nước giữ da tươi tắn", goal=30, p=0.92),
            Habit("Hoàn thành 3 việc quan trọng sáng", goal=28, p=0.88),
            Habit("Vận động nhẹ / giãn cơ 20 phút", goal=26, p=0.85),
            Habit("Đọc sách / học kỹ năng mới 20 phút", goal=26, p=0.86),
            Habit("Viết 1 lời khen dịu dàng cho bản thân", goal=28, p=0.89),
            Habit("Ngủ đủ 8 tiếng trước 23h00", goal=28, p=0.86),
        ],
        seed=610, label_tag="LOOPY RED BOW GLOW", garden_label="RED BOW GARDEN",
        grown_label="🎀 GLOW-UP DAYS\n(≥75%):",
        tracker_capture_range="A1:AN47",
        addon_fn=_addon_loopy_red_bow,
    ),
    TemplateDef(
        stem="62_Loopy_Taiyaki_Street_Snack", short_key="62_loopy_taiyaki",
        theme=Theme(
            slug="loopy_taiyaki", name="LOOPY TAIYAKI STREET SNACK", emoji="🐟",
            tagline_vi="Loopy đội mũ bánh cá Taiyaki vàng ươm tích từng chiếc bánh cá nóng & xiên Dango 3 màu cho những ngày ăn lành kỷ luật!",
            page="#FFF9EE", card="#FFFFFF", ink="#543822", muted="#997B60", line="#F0DFC8",
            primary="#D99B58", primary_dark="#A66D2E", on_primary="#FFFFFF", soft="#FDF0DF",
            chart_fill="#F6CCA0", chart_line="#D99B58", chart_kind="column",
            week_head=["#D99B58", "#A8CBB7", "#E6B178", "#8FB8A0", "#C88744"],
            week_tint=["#FFF8EE", "#F3FAF6", "#FFF7EC", "#F1F9F4", "#FFF6E8"],
            week_check=["#A66D2E", "#487A5E", "#B57938", "#3E6E54", "#965E22"],
            week_on=["#FFFFFF", "#234A34", "#543822", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFF9EE", streak_mid="#F6CCA0", streak_hi="#A66D2E",
            bar="#A8CBB7", donut_rest="#F5E5CF",
            chart_title="LOOPY TAIYAKI SNACK • NHIỆT ĐỘ LÒ BÁNH KỶ LUẬT MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Túi Giấy Trống", "Đội Mũ Taiyaki", "Bánh Cá Nóng",
                "Thêm Xiên Dango", "Cắn Xiên Dango", "No Nê Ẩm Thực!",
            ],
        ),
        tracker_name="🐟 Loopy Taiyaki",
        habits=[
            Habit("Ăn sáng đủ chất & không bỏ bữa", goal=28, p=0.90),
            Habit("Uống đủ 2L nước lọc & trà ấm", goal=30, p=0.92),
            Habit("Tự nấu ăn / ăn đủ rau xanh mỗi ngày", goal=26, p=0.86),
            Habit("Hạn chế đồ ngọt & ăn vặt ngoài bữa", goal=25, p=0.83),
            Habit("Đi bộ tiêu hóa 20 phút sau bữa", goal=26, p=0.85),
            Habit("Hoàn thành việc ưu tiên trước 17h", goal=28, p=0.88),
            Habit("Ghi chép chi tiêu ăn uống gọn gàng", goal=28, p=0.89),
            Habit("Không ăn khuya sau 20h30 & ngủ sớm", goal=28, p=0.85),
        ],
        seed=620, label_tag="TAIYAKI STREET SNACK", garden_label="TAIYAKI STALL",
        grown_label="🐟 TAIYAKI DAYS\n(≥75%):",
        tracker_capture_range="A1:AN46",
        addon_fn=_addon_loopy_taiyaki,
    ),
    TemplateDef(
        stem="63_Loopy_Piggy_Dessert_Cafe", short_key="63_loopy_piggy_cafe",
        theme=Theme(
            slug="loopy_piggy_cafe", name="LOOPY PIGGY DESSERT CAFE", emoji="🧁",
            tagline_vi="Tiệm bánh Piggy Loopy màu kem bơ hồng dâu & xanh trời — mở khóa phô mai cười, kem 2 viên & bánh kem cherry cực xinh!",
            page="#FFFDF0", card="#FFFFFF", ink="#5C283B", muted="#9E6D7F", line="#F6D8E4",
            primary="#F28FB0", primary_dark="#C4567C", on_primary="#FFFFFF", soft="#FDECF2",
            chart_fill="#F9C5D7", chart_line="#F28FB0", chart_kind="area",
            week_head=["#F28FB0", "#A6D8EB", "#F5A6C1", "#8CCAE0", "#E3789C"],
            week_tint=["#FFF5F9", "#F2FAFD", "#FFF6FA", "#EFF8FC", "#FFF3F7"],
            week_check=["#C4567C", "#2B7A96", "#B54A70", "#226882", "#AD3E65"],
            week_on=["#FFFFFF", "#1E4C5E", "#5C283B", "#1E4C5E", "#FFFFFF"],
            streak_lo="#FFFDF0", streak_mid="#F9C5D7", streak_hi="#C4567C",
            bar="#A6D8EB", donut_rest="#FAE2EB",
            chart_title="PIGGY DESSERT CAFE • TIỆC NGỌT KỶ LUẬT MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Ngắm Phô Mai", "Đội Mũ Heo Hồng", "Kem 1 Viên Ngọt",
                "Kem 2 Viên Nháy Mắt", "Bánh Kem Cherry", "Đại Tiệc Cafe Ngọt!",
            ],
        ),
        tracker_name="🧁 Loopy Piggy Cafe",
        habits=[
            Habit("Bắt đầu ngày mới với ly nước ấm", goal=30, p=0.92),
            Habit("Dành 15 phút skincare & chăm sóc mình", goal=30, p=0.93),
            Habit("Tập Pilates / vận động nhẹ 25 phút", goal=25, p=0.85),
            Habit("Hoàn thành danh sách To-Do ưu tiên", goal=28, p=0.89),
            Habit("Đọc sách / nghe podcast truyền cảm hứng", goal=26, p=0.86),
            Habit("Chọn đồ uống ít đường & ăn trái cây", goal=26, p=0.84),
            Habit("Dọn gọn góc bàn xinh như quán cafe", goal=28, p=0.88),
            Habit("Viết 3 điều ngọt ngào & ngủ sớm", goal=28, p=0.87),
        ],
        seed=630, label_tag="PIGGY DESSERT CAFE", garden_label="DESSERT MENU",
        grown_label="🍒 CAFE FEAST\nDAYS (≥75%):",
        tracker_capture_range="A1:AN46",
        addon_fn=_addon_loopy_piggy_cafe,
    ),
    TemplateDef(
        stem="64_Loopy_Sauna_Sheep_Detox", short_key="64_loopy_sauna_sheep",
        theme=Theme(
            slug="loopy_sauna_sheep", name="LOOPY SAUNA SHEEP DETOX", emoji="🐑",
            tagline_vi="Tháo kính mệt mỏi, đội khăn cừu Yangmeori Hàn Quốc & thư giãn cùng 5 đồng hồ Donut Detox giúp bạn xả stress reo vui WA~!",
            page="#FDF6E9", card="#FFFFFF", ink="#543824", muted="#997E67", line="#EEDEC9",
            primary="#C99368", primary_dark="#96633B", on_primary="#FFFFFF", soft="#F9EFE2",
            chart_fill="#A8C9E8", chart_line="#C99368", chart_kind="line", chart_markers=True,
            week_head=["#C99368", "#A8C9E8", "#D6A780", "#8CB8E0", "#B57D52"],
            week_tint=["#FDF7EE", "#F2F8FD", "#FCF6EC", "#EFF6FC", "#FAF2E6"],
            week_check=["#96633B", "#3B70A0", "#8A5832", "#2F608C", "#7D4E2A"],
            week_on=["#FFFFFF", "#1E4266", "#FFFFFF", "#1E4266", "#FFFFFF"],
            streak_lo="#FDF6E9", streak_mid="#A8C9E8", streak_hi="#96633B",
            bar="#A8C9E8", donut_rest="#F2E4D2",
            chart_title="SAUNA SHEEP DETOX • NHỊP THƯ GIÃN & PHỤC HỒI MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Kính Trễ Mệt Mỏi", "Khăn Cừu Yangmeori", "Ấm Má Thư Giãn",
                "Xông Hơi Detox", "Reo Vui WA~", "Sảng Khoái 100%!",
            ],
        ),
        tracker_name="🐑 Loopy Sauna",
        habits=[
            Habit("Giãn cơ cổ vai gáy 10 phút mỗi sáng", goal=28, p=0.90),
            Habit("Uống đủ 2.2L nước ấm / trà thảo mộc", goal=30, p=0.92),
            Habit("Nghỉ mắt quy tắc 20-20-20 khi làm việc", goal=28, p=0.87),
            Habit("Đi bộ thư giãn hít thở khí trời 20p", goal=26, p=0.85),
            Habit("Tắm nước ấm / đắp mặt nạ thải độc", goal=26, p=0.88),
            Habit("Digital Detox 45p trước khi đi ngủ", goal=26, p=0.83),
            Habit("Thiền / nghe nhạc êm dịu 10 phút", goal=26, p=0.86),
            Habit("Ngủ sâu đủ 8 tiếng nạp pin cơ thể", goal=28, p=0.88),
        ],
        seed=640, label_tag="SAUNA SHEEP DETOX", garden_label="YANGMEORI SPA",
        grown_label="♨️ DETOX DAYS\n(≥75%):",
        tracker_capture_range="A1:AN48",
        addon_fn=_addon_loopy_sauna_sheep,
    ),
    TemplateDef(
        stem="65_Loopy_Honey_Bee_KPI", short_key="65_loopy_honey_bee",
        theme=Theme(
            slug="loopy_honey_bee", name="LOOPY HONEY BEE KPI", emoji="🐝",
            tagline_vi="Chú ong chăm chỉ Loopy đội mũ vàng & hội bạn gấu pastel cổ vũ — theo dõi giờ Deep Work bằng biểu đồ cột giúp vượt mọi KPI!",
            page="#FFFDF2", card="#FFFFFF", ink="#4A352C", muted="#8F766B", line="#F2E4BA",
            primary="#EAB844", primary_dark="#A87A14", on_primary="#4A352C", soft="#FEF6D6",
            chart_fill="#FCE28B", chart_line="#7A5C52", chart_kind="column",
            week_head=["#EAB844", "#7A5C52", "#F2CA66", "#947468", "#D9A42C"],
            week_tint=["#FFFCEB", "#F7F2F0", "#FFFBE6", "#F6F0ED", "#FFF9DE"],
            week_check=["#A87A14", "#5C423A", "#9E7010", "#6B4E44", "#8F640C"],
            week_on=["#4A352C", "#FFFFFF", "#4A352C", "#FFFFFF", "#4A352C"],
            streak_lo="#FFFDF2", streak_mid="#FCE28B", streak_hi="#7A5C52",
            bar="#7A5C52", donut_rest="#F7ECC8",
            chart_title="HONEY BEE KPI • NĂNG SUẤT ONG CHĂM CHỈ MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Cuộn Tròn Ngái Ngủ", "Nghiêng Đầu Mọc Râu", "Vỗ Cánh Bay Nhẹ",
                "Ôm Hũ Mật Cổ Vũ", "Bay Giữa Hoa & Gấu", "Ong Chúa Mật Vàng!",
            ],
        ),
        tracker_name="🐝 Loopy Honey Bee",
        habits=[
            Habit("Lập danh sách 3 KPI trọng tâm buổi sáng", goal=28, p=0.91),
            Habit("Hoàn thành 2 block Deep Work 50 phút", goal=28, p=0.89),
            Habit("Trả lời tin nhắn & email gọn trong 2 khung giờ", goal=26, p=0.86),
            Habit("Uống đủ 2.2L nước giữ tỉnh táo", goal=30, p=0.92),
            Habit("Học nâng cao chuyên môn 25 phút", goal=26, p=0.85),
            Habit("Không trì hoãn việc khó nhất trong ngày", goal=26, p=0.84),
            Habit("Cập nhật tiến độ & dọn bàn trước khi về", goal=28, p=0.88),
            Habit("Nghỉ ngơi đúng giờ giữ sức bền dài lâu", goal=28, p=0.87),
        ],
        seed=650, label_tag="HONEY BEE KPI", garden_label="HONEY BEE HIVE",
        grown_label="🍯 KPI TARGET\nDAYS (≥75%):",
        tracker_capture_range="A1:AN49",
        addon_fn=_addon_loopy_honey_bee,
    ),
    TemplateDef(
        stem="66_Loopy_Poolside_Duck_Chill", short_key="66_loopy_poolside_duck",
        theme=Theme(
            slug="loopy_poolside_duck", name="LOOPY POOLSIDE DUCK CHILL", emoji="🐥",
            tagline_vi="Tươi mát sắc xanh hồ bơi & phao vịt vàng nắng — tích ly nước lọc mỗi ngày cùng 5 thanh tiến độ tuần mùa hè cực chill!",
            page="#F2FBFF", card="#FFFFFF", ink="#1B495E", muted="#608BA0", line="#CBE9F5",
            primary="#6EC6E6", primary_dark="#267EA0", on_primary="#FFFFFF", soft="#E3F6FC",
            chart_fill="#A6E0F5", chart_line="#267EA0", chart_kind="area",
            week_head=["#6EC6E6", "#F7CF52", "#4EB3D9", "#F5BE38", "#389EC7"],
            week_tint=["#F0FAFE", "#FFFCEB", "#ECF8FD", "#FFF9E2", "#E8F6FC"],
            week_check=["#267EA0", "#B07D0E", "#1D6D8C", "#9E6D08", "#175E7A"],
            week_on=["#FFFFFF", "#4A3606", "#FFFFFF", "#4A3606", "#FFFFFF"],
            streak_lo="#F2FBFF", streak_mid="#A6E0F5", streak_hi="#267EA0",
            bar="#F7CF52", donut_rest="#D8F0FA",
            chart_title="POOLSIDE DUCK CHILL • LÀN SÓNG NĂNG LƯỢNG MÙA HÈ",
            num_stages=6,
            stage_names=[
                "Ôm Phao Vịt Ngại", "Đeo Phao Sẵn Sàng", "Nhảy Hồ Tung Tim",
                "Phao Sọc Vàng Trắng", "Gối Tay Nổi Chill", "Thư Thái Hồ Xanh!",
            ],
        ),
        tracker_name="🐥 Loopy Poolside",
        habits=[
            Habit("Uống 1 ly nước mát ngay khi thức dậy", goal=30, p=0.93),
            Habit("Vận động / bơi lội / cardio 30 phút", goal=25, p=0.86),
            Habit("Uống đủ 8 ly nước lọc suốt cả ngày", goal=30, p=0.92),
            Habit("Thoa kem chống nắng & chăm da tươi", goal=30, p=0.90),
            Habit("Hoàn thành công việc chính nhẹ nhàng", goal=28, p=0.88),
            Habit("Ăn thêm trái cây tươi giải nhiệt", goal=26, p=0.86),
            Habit("Dành 20 phút thư giãn không lo âu", goal=28, p=0.89),
            Habit("Ngủ ngon đủ giấc đón nắng sớm", goal=28, p=0.87),
        ],
        seed=660, label_tag="POOLSIDE DUCK CHILL", garden_label="AQUA POOL",
        grown_label="🌊 POOL CHILL\nDAYS (≥75%):",
        tracker_capture_range="A1:AN47",
        addon_fn=_addon_loopy_poolside_duck,
    ),
    TemplateDef(
        stem="67_Loopy_Fluffy_Commuter_Diary", short_key="67_loopy_fluffy_commuter",
        theme=Theme(
            slug="loopy_fluffy_commuter", name="LOOPY FLUFFY COMMUTER DIARY", emoji="🎒",
            tagline_vi="Loopy mũ bông trắng mặt cười & túi chéo da nâu ấm áp — nhật ký công sở giúp bạn đi làm vui vẻ, giữ nhịp đều & tan làm đúng giờ!",
            page="#FFFBF2", card="#FFFFFF", ink="#4A362E", muted="#8F786E", line="#EADFD4",
            primary="#8B6B5C", primary_dark="#5E4438", on_primary="#FFFFFF", soft="#F5ECE6",
            chart_fill="#FDE7A9", chart_line="#8B6B5C", chart_kind="column",
            week_head=["#8B6B5C", "#FDE7A9", "#A38272", "#F7D682", "#735548"],
            week_tint=["#FAF5F2", "#FFFDF2", "#F8F3EF", "#FFFBEB", "#F5EFEA"],
            week_check=["#5E4438", "#9E7416", "#6E5144", "#8F6710", "#4E382E"],
            week_on=["#FFFFFF", "#4A362E", "#FFFFFF", "#4A362E", "#FFFFFF"],
            streak_lo="#FFFBF2", streak_mid="#FDE7A9", streak_hi="#5E4438",
            bar="#D99B38", donut_rest="#EDE3DA",
            chart_title="FLUFFY COMMUTER DIARY • NHỊP ĐI LÀM ĐỀU ĐẶN MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Ngái Ngủ Trùm Mũ", "Khoác Túi Chỉnh Trang", "Bước Đi Tự Tin",
                "Cầm Cà Phê Cười Tươi", "Nhún Vai Tan Làm", "Bật Nhảy Đúng Giờ!",
            ],
        ),
        tracker_name="🎒 Loopy Commuter",
        habits=[
            Habit("Dậy đúng giờ, ăn sáng & ra khỏi nhà sớm", goal=28, p=0.90),
            Habit("Kiểm tra lịch & 3 đầu việc chính sáng", goal=28, p=0.91),
            Habit("Uống đủ nước & đứng dậy đi lại mỗi giờ", goal=30, p=0.89),
            Habit("Hoàn thành công việc đúng deadline", goal=28, p=0.88),
            Habit("Ghi chi tiêu đi lại & ăn trưa gọn gàng", goal=28, p=0.87),
            Habit("Tan làm đúng giờ & cất gọn laptop", goal=26, p=0.85),
            Habit("Vận động nhẹ / đi bộ 20p sau giờ làm", goal=25, p=0.84),
            Habit("Chuẩn bị đồ cho ngày mai & ngủ trước 23h", goal=28, p=0.88),
        ],
        seed=670, label_tag="FLUFFY COMMUTER", garden_label="WORKDAY DIARY",
        grown_label="🌟 ON-TIME DAYS\n(≥75%):",
        tracker_capture_range="A1:AN46",
        addon_fn=_addon_loopy_fluffy_commuter,
    ),
    TemplateDef(
        stem="68_Loopy_Panda_Zen_Study", short_key="68_loopy_panda_study",
        theme=Theme(
            slug="loopy_panda_study", name="LOOPY PANDA ZEN STUDY", emoji="🐼",
            tagline_vi="Phong cách học tập tối giản Gấu Trúc Xám Than & Bạc Hà Dịu — theo dõi phút tự học, số trang sách & giữ tâm tĩnh Zen mỗi ngày!",
            page="#F7FBF9", card="#FFFFFF", ink="#2B3036", muted="#6F7982", line="#D6E6DD",
            primary="#4E545C", primary_dark="#2F343A", on_primary="#FFFFFF", soft="#EDF4F0",
            chart_fill="#B8DEC9", chart_line="#4E545C", chart_kind="area",
            week_head=["#4E545C", "#B8DEC9", "#656D78", "#96CEB0", "#3E444C"],
            week_tint=["#F4F6F8", "#F2FAF5", "#F5F7F9", "#EFF8F3", "#F1F3F5"],
            week_check=["#2F343A", "#2E6B4B", "#3E454E", "#265E40", "#22262B"],
            week_on=["#FFFFFF", "#1E4230", "#FFFFFF", "#1E4230", "#FFFFFF"],
            streak_lo="#F7FBF9", streak_mid="#B8DEC9", streak_hi="#2F343A",
            bar="#3E7A5B", donut_rest="#DFEAE4",
            chart_title="PANDA ZEN STUDY • NHỊP TẬP TRUNG HỌC TẬP MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Chống Cằm Bối Rối", "Bóng Đèn Ý Tưởng!", "Cầm Bút Ghi Chép",
                "Đọc Sách Trúc Xanh", "Giơ Bảng Checklist", "Khép Sách Mãn Nguyện!",
            ],
        ),
        tracker_name="🐼 Loopy Panda Zen",
        habits=[
            Habit("Tự học tập trung 60 phút không điện thoại", goal=28, p=0.90),
            Habit("Đọc sách / tài liệu chuyên môn 15 trang", goal=26, p=0.87),
            Habit("Ôn từ vựng / ngoại ngữ 20 phút", goal=28, p=0.88),
            Habit("Ghi chép tóm tắt ý chính sau buổi học", goal=26, p=0.85),
            Habit("Uống đủ 2L nước / trà xanh tỉnh táo", goal=30, p=0.92),
            Habit("Nghỉ giải lao mắt & vươn vai 10 phút", goal=28, p=0.86),
            Habit("Dọn gọn góc bàn học sạch sẽ tối giản", goal=28, p=0.89),
            Habit("Ôn nhanh 5 phút trước khi ngủ đúng giờ", goal=28, p=0.86),
        ],
        seed=680, label_tag="PANDA ZEN STUDY", garden_label="ZEN LIBRARY",
        grown_label="🎋 ZEN STUDY\nDAYS (≥75%):",
        tracker_capture_range="A1:AN47",
        addon_fn=_addon_loopy_panda_study,
    ),
    TemplateDef(
        stem="69_Loopy_Ruffle_Sleep_Routine", short_key="69_loopy_ruffle_sleep",
        theme=Theme(
            slug="loopy_ruffle_sleep", name="LOOPY RUFFLE SLEEP ROUTINE", emoji="🛏️",
            tagline_vi="Giấc ngủ công chúa Rèm Bèo Nơ Hồng & Lavender dịu mắt — theo dõi giờ ngủ mỗi đêm và 3 bước thư giãn đưa bạn vào giấc mơ hoa Zzz!",
            page="#FDFBE9", card="#FFFFFF", ink="#5C2D3D", muted="#99717F", line="#F2DCE4",
            primary="#E892AC", primary_dark="#B85674", on_primary="#FFFFFF", soft="#FCEEF3",
            chart_fill="#EAE4F7", chart_line="#E892AC", chart_kind="area",
            week_head=["#E892AC", "#C8B8E6", "#EDA6BC", "#B5A2DB", "#D97A98"],
            week_tint=["#FFF5F8", "#F7F4FC", "#FFF6F9", "#F5F1FB", "#FFF3F7"],
            week_check=["#B85674", "#6B529E", "#A84A67", "#5C448C", "#9E3E5C"],
            week_on=["#FFFFFF", "#3B2860", "#FFFFFF", "#3B2860", "#FFFFFF"],
            streak_lo="#FDFBE9", streak_mid="#EAE4F7", streak_hi="#B85674",
            bar="#8B74B8", donut_rest="#F5E4EB",
            chart_title="RUFFLE SLEEP ROUTINE • NHỊP NGỦ NGON & THƯ THÁI MỖI ĐÊM",
            num_stages=6,
            stage_names=[
                "Chưa Chịu Ngủ", "Kéo Rèm Nơ Hồng", "Tựa Gối Buồn Ngủ",
                "Nhắm Mắt Êm Ái", "Bong Bóng Ngủ Ngon", "Giấc Mơ Hoa Zzz!",
            ],
        ),
        tracker_name="🛏️ Loopy Sleep",
        habits=[
            Habit("Không uống caffeine sau 15h00", goal=28, p=0.89),
            Habit("Ăn tối nhẹ nhàng trước 19h30", goal=26, p=0.86),
            Habit("Tắm ấm & dưỡng da tối thư giãn", goal=30, p=0.92),
            Habit("Cất điện thoại & bật đèn ngủ dịu 22h", goal=26, p=0.84),
            Habit("Đọc 5–10 trang sách giấy nhẹ nhàng", goal=26, p=0.86),
            Habit("Giãn cơ nhẹ & thở sâu 4-7-8 trước ngủ", goal=28, p=0.88),
            Habit("Lên giường đúng giờ trước 23h00", goal=28, p=0.85),
            Habit("Ngủ sâu đủ 7.5–8 tiếng mỗi đêm", goal=28, p=0.87),
        ],
        seed=690, label_tag="RUFFLE SLEEP ROUTINE", garden_label="DREAMY BED",
        grown_label="💤 SWEET SLEEP\nNIGHTS (≥75%):",
        tracker_capture_range="A1:AN47",
        addon_fn=_addon_loopy_ruffle_sleep,
    ),
    TemplateDef(
        stem="70_Loopy_Hair_Roller_GRWM", short_key="70_loopy_hair_roller",
        theme=Theme(
            slug="loopy_hair_roller", name="LOOPY HAIR ROLLER GRWM", emoji="💇‍♀️",
            tagline_vi="Loopy tóc đen cuốn lô mái hồng meme siêu cưng — từ lúc ngái ngủ đến nhấp trà tỉnh hồn, chấm má hồng & soi gương GRWM lung linh 100%!",
            page="#FFF7FA", card="#FFFFFF", ink="#4A3B42", muted="#8C747E", line="#F2D7E1",
            primary="#D96B8D", primary_dark="#A84264", on_primary="#FFFFFF", soft="#FDEAF1",
            chart_fill="#F7B4C9", chart_line="#D96B8D", chart_kind="line", chart_markers=True,
            week_head=["#D96B8D", "#4A3B42", "#E682A1", "#66525B", "#C45175"],
            week_tint=["#FFF4F8", "#F7F2F4", "#FFF5F9", "#F5EFF2", "#FFF2F6"],
            week_check=["#A84264", "#4A3B42", "#B84C70", "#5C4952", "#963656"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFF7FA", streak_mid="#F7B4C9", streak_hi="#A84264",
            bar="#F7B4C9", donut_rest="#F5DCE6",
            chart_title="HAIR ROLLER GRWM • NHỊP CHĂM SÓC & TỎA SÁNG MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Cuốn Lô Ngái Ngủ", "Nhấp Trà Tỉnh", "Chấm Má Hồng",
                "Tháo Lô Mái", "Mái Bồng Gương", "Tỏa Sáng GRWM!",
            ],
        ),
        tracker_name="💇‍♀️ Loopy GRWM",
        habits=[
            Habit("Dậy đúng giờ, cuốn lô mái & uống trà ấm", goal=30, p=0.92),
            Habit("Skincare sáng, dưỡng ẩm & thoa chống nắng", goal=30, p=0.93),
            Habit("Uống đủ 2L nước lọc cho làn da căng bóng", goal=30, p=0.92),
            Habit("Hoàn thành 3 ưu tiên quan trọng trong ngày", goal=28, p=0.89),
            Habit("Vận động nhẹ / giãn cơ 20 phút tươi tắn", goal=26, p=0.86),
            Habit("Đọc sách / trau dồi kỹ năng 20 phút", goal=26, p=0.86),
            Habit("Tẩy trang sạch sẽ & dưỡng tóc buổi tối", goal=30, p=0.91),
            Habit("Tổng kết ngày & ngủ làm đẹp trước 23h", goal=28, p=0.87),
        ],
        seed=700, label_tag="HAIR ROLLER GRWM", garden_label="GRWM VANITY",
        grown_label="🪞 GRWM GLOW\nDAYS (≥75%):",
        tracker_capture_range="A1:AN47",
        addon_fn=_addon_loopy_hair_roller,
    ),
    # =========================================================================
    #  BATCH 9: 10 BESPOKE LOTSO STRAWBERRY BEAR TEMPLATES (#71 .. #80)
    # =========================================================================
    TemplateDef(
        stem="71_Lotso_Strawberry_Harvest", short_key="71_lotso_strawberry",
        theme=Theme(
            slug="lotso_strawberry", name="LOTSO STRAWBERRY HARVEST", emoji="🍓",
            tagline_vi="Gấu Dâu Lotso từ lúc quay lưng lì lợm đến khi ôm trọn quả dâu chín mọng với đôi mắt hình trái tim siêu ngọt ngào!",
            page="#FFF7F9", card="#FFFFFF", ink="#592234", muted="#9C6B7C", line="#F2D7DF",
            primary="#E56B8C", primary_dark="#B53D5E", on_primary="#FFFFFF", soft="#FDECEF",
            chart_fill="#F7B3C5", chart_line="#E56B8C", chart_kind="area",
            week_head=["#E56B8C", "#95C799", "#EE87A3", "#7BB880", "#D45275"],
            week_tint=["#FFF5F8", "#F3FAF4", "#FFF6F9", "#F0F8F1", "#FFF3F7"],
            week_check=["#B53D5E", "#3B7A42", "#C44B6C", "#2F6B36", "#A32F50"],
            week_on=["#FFFFFF", "#1F4A24", "#FFFFFF", "#1F4A24", "#FFFFFF"],
            streak_lo="#FFF7F9", streak_mid="#F7B3C5", streak_hi="#B53D5E",
            bar="#95C799", donut_rest="#FADCE4",
            chart_title="LOTSO STRAWBERRY HARVEST • SẢN LƯỢNG DÂU CHÍN MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Quay Lưng Lì Lợm", "Quay Lại Tò Mò", "Dâu Xanh Vừa Nhú",
                "Ôm Dâu Chín Mọng", "Nháy Mắt Ngọt Ngào", "Mắt Tim Thu Hoạch!",
            ],
        ),
        tracker_name="🍓 Lotso Strawberry",
        habits=[
            Habit("Thức dậy đúng giờ & không ngủ nướng", goal=28, p=0.90),
            Habit("Ăn trái cây tươi & uống đủ 2L nước", goal=30, p=0.92),
            Habit("Vận động / chạy bộ nhẹ 25 phút", goal=26, p=0.86),
            Habit("Hoàn thành 3 việc quan trọng sáng", goal=28, p=0.89),
            Habit("Đọc sách / trau dồi bản thân 20p", goal=26, p=0.86),
            Habit("Ghi chi tiêu & tiết kiệm mỗi ngày", goal=28, p=0.88),
            Habit("Ghi lại 1 niềm vui ngọt ngào hôm nay", goal=28, p=0.89),
            Habit("Ngủ sớm phục hồi sức khỏe trước 23h", goal=28, p=0.87),
        ],
        seed=710, label_tag="STRAWBERRY HARVEST", garden_label="BERRY GARDEN",
        grown_label="🍓 BERRY HARVEST\nDAYS (≥75%):",
        tracker_capture_range="A1:AN46",
        addon_fn=_addon_lotso_strawberry,
    ),
    TemplateDef(
        stem="72_Lotso_Strawberry_Milk_Cafe", short_key="72_lotso_milk_cafe",
        theme=Theme(
            slug="lotso_milk_cafe", name="LOTSO STRAWBERRY MILK CAFE", emoji="🍓",
            tagline_vi="Gấu Dâu Lotso đeo tạp dề dâu tây mở quán Sữa Dâu — tự tay rót sữa dâu hồng, thêm kem tươi & mở tiệc bánh Shortcake 100%!",
            page="#FFF8F5", card="#FFFFFF", ink="#542230", muted="#996B78", line="#F0D8DF",
            primary="#D65076", primary_dark="#A32E52", on_primary="#FFFFFF", soft="#FDEAF0",
            chart_fill="#F7B2C4", chart_line="#D65076", chart_kind="column",
            week_head=["#D65076", "#8CC5A3", "#E36B8D", "#73B58E", "#BF3D62"],
            week_tint=["#FFF4F7", "#F2FAF5", "#FFF5F8", "#EFF8F3", "#FFF2F6"],
            week_check=["#A32E52", "#2F6E4C", "#B53B60", "#265E40", "#8F2444"],
            week_on=["#FFFFFF", "#1E4A32", "#FFFFFF", "#1E4A32", "#FFFFFF"],
            streak_lo="#FFF8F5", streak_mid="#F7B2C4", streak_hi="#A32E52",
            bar="#8CC5A3", donut_rest="#F5DCE4",
            chart_title="STRAWBERRY MILK CAFE • NHỊP PHA CHẾ & KỶ LUẬT MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Uể Oải Ly Rỗng", "Đeo Tạp Dề Sữa Dâu", "Rót Sữa Dâu Hồng",
                "Thêm Kem & Dâu Tươi", "Ôm Ly Hút Ngon Lành", "Tiệc Sữa Dâu Shortcake!",
            ],
        ),
        tracker_name="🍓 Lotso Milk Cafe",
        habits=[
            Habit("Dậy đúng giờ & uống 1 ly nước ấm sáng", goal=30, p=0.92),
            Habit("Ăn sáng đầy đủ dinh dưỡng, không bỏ bữa", goal=28, p=0.90),
            Habit("Uống đủ 8 ly nước / sữa hạt lành mạnh", goal=30, p=0.92),
            Habit("Hoàn thành 3 đầu việc ưu tiên đúng hạn", goal=28, p=0.89),
            Habit("Đi bộ / vận động nhẹ 25 phút giữ dáng", goal=25, p=0.86),
            Habit("Đọc sách / học kỹ năng mới 20 phút", goal=26, p=0.86),
            Habit("Ghi chi tiêu ăn uống & dọn gọn góc bàn", goal=28, p=0.88),
            Habit("Không ăn khuya sau 20h30 & ngủ đủ 8h", goal=28, p=0.87),
        ],
        seed=720, label_tag="STRAWBERRY MILK CAFE", garden_label="MILK CAFE BAR",
        grown_label="🥛 CAFE TREAT\nDAYS (≥75%):",
        tracker_capture_range="A1:AN46",
        addon_fn=_addon_lotso_milk_cafe,
    ),
    TemplateDef(
        stem="73_Lotso_Berry_Flower_Crown", short_key="73_lotso_flower_crown",
        theme=Theme(
            slug="lotso_flower_crown", name="LOTSO BERRY FLOWER CROWN", emoji="👑",
            tagline_vi="Kết từng bông cúc trắng, lá xanh & quả dâu đỏ thành chiếc Vương Miện Dâu rực rỡ cho mỗi ngày bạn sống dịu dàng và kỷ luật!",
            page="#FFF9F5", card="#FFFFFF", ink="#592234", muted="#9C6E7C", line="#F2D9DF",
            primary="#D94A6B", primary_dark="#A62D4B", on_primary="#FFFFFF", soft="#FDE9EE",
            chart_fill="#F5A6BA", chart_line="#D94A6B", chart_kind="area",
            week_head=["#D94A6B", "#78B886", "#E36884", "#64A673", "#C43B5C"],
            week_tint=["#FFF4F7", "#F2FAF4", "#FFF5F8", "#EFF8F1", "#FFF2F5"],
            week_check=["#A62D4B", "#2F6E3D", "#B83958", "#265E33", "#94233F"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFF9F5", streak_mid="#F5A6BA", streak_hi="#A62D4B",
            bar="#78B886", donut_rest="#FADCE4",
            chart_title="BERRY FLOWER CROWN • NHỊP KẾT VƯƠNG MIỆN HOA DÂU",
            num_stages=6,
            stage_names=[
                "Vườn Trống Háo Hức", "Cài Hoa Cúc Tai", "Nửa Vòng Lá Hoa",
                "Vương Miện Dâu Đầy", "Cầm Chùm Dâu Chín", "Hoàng Tử Vườn Dâu!",
            ],
        ),
        tracker_name="👑 Lotso Crown",
        habits=[
            Habit("Chào sáng tươi tắn & uống 1 ly nước ấm", goal=30, p=0.92),
            Habit("Chăm da sáng tối & thoa chống nắng", goal=30, p=0.93),
            Habit("Đi bộ ngoài trời hít thở khí trời 20p", goal=26, p=0.86),
            Habit("Hoàn thành 3 việc quan trọng trong ngày", goal=28, p=0.89),
            Habit("Ăn đủ rau xanh & trái cây giàu vitamin", goal=28, p=0.87),
            Habit("Đọc sách / nghe podcast truyền cảm hứng", goal=26, p=0.86),
            Habit("Viết 3 điều dịu dàng đáng biết ơn", goal=28, p=0.89),
            Habit("Ngủ sớm dưỡng nhan trước 23h00", goal=28, p=0.87),
        ],
        seed=730, label_tag="BERRY FLOWER CROWN", garden_label="CROWN GARDEN",
        grown_label="👑 CROWNED DAYS\n(≥75%):",
        tracker_capture_range="A1:AN46",
        addon_fn=_addon_lotso_flower_crown,
    ),
    TemplateDef(
        stem="74_Lotso_Overalls_Toy_Workshop", short_key="74_lotso_overalls",
        theme=Theme(
            slug="lotso_overalls", name="LOTSO OVERALLS TOY WORKSHOP", emoji="🚀",
            tagline_vi="Lotso mặc quần yếm kem túi trái tim hồng phong cách sổ tay sticker handmade — vẫy chào Hi! & phóng tên lửa vượt mọi tiến độ!",
            page="#FFFBF0", card="#FFFFFF", ink="#2E4A32", muted="#708A74", line="#D8E6D9",
            primary="#6D9F71", primary_dark="#46754A", on_primary="#FFFFFF", soft="#EAF4EB",
            chart_fill="#B8DBBB", chart_line="#6D9F71", chart_kind="column",
            week_head=["#6D9F71", "#E3657B", "#82B086", "#EB8092", "#598A5D"],
            week_tint=["#F3FAF4", "#FFF4F6", "#F4FAF5", "#FFF5F7", "#F0F8F1"],
            week_check=["#46754A", "#B53850", "#4E7D52", "#C4465E", "#3A633E"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFFBF0", streak_mid="#B8DBBB", streak_hi="#46754A",
            bar="#E3657B", donut_rest="#DCEADC",
            chart_title="TOY WORKSHOP SPRINT • TỐC ĐỘ SÁNG TẠO XƯỞNG ĐỒ CHƠI",
            num_stages=6,
            stage_names=[
                "Áo Xanh Ngái Ngủ", "Mặc Yếm Trái Tim", "Vẫy Tay Chào Hi!",
                "Sticker Sổ Tay", "Tên Lửa Tăng Tốc", "Xưởng Đồ Chơi 100%!",
            ],
        ),
        tracker_name="🚀 Lotso Workshop",
        habits=[
            Habit("Khởi động sáng gọn gàng & lập kế hoạch", goal=28, p=0.90),
            Habit("Làm việc sáng tạo / dự án chính 60 phút", goal=28, p=0.89),
            Habit("Học kỹ năng mới / thiết kế / lập trình 30p", goal=26, p=0.86),
            Habit("Uống đủ 2L nước & ăn trưa đủ chất", goal=30, p=0.92),
            Habit("Dọn gọn góc bàn làm việc handmade", goal=28, p=0.88),
            Habit("Vận động / giãn cơ giữa giờ 15 phút", goal=26, p=0.85),
            Habit("Tổng kết thành quả & dán sticker ngày", goal=28, p=0.89),
            Habit("Nghỉ ngơi đúng giờ nạp pin sáng tạo", goal=28, p=0.87),
        ],
        seed=740, label_tag="OVERALLS WORKSHOP", garden_label="TOY WORKSHOP",
        grown_label="🚀 ROCKET DAYS\n(≥75%):",
        tracker_capture_range="A1:AN46",
        addon_fn=_addon_lotso_overalls,
    ),
    TemplateDef(
        stem="75_Lotso_LoFi_Earphones_Flow", short_key="75_lotso_lofi",
        theme=Theme(
            slug="lotso_lofi", name="LOTSO LO-FI EARPHONES FLOW", emoji="🎧",
            tagline_vi="Đeo tai nghe dây nâu, đắm mình giữa làn sóng nhạc hồng – kem & tích lũy từng phút Deep Flow cực mượt cùng Lotso Lo-Fi!",
            page="#FFF4F2", card="#FFFFFF", ink="#542822", muted="#996F69", line="#F0D5D1",
            primary="#C84B6E", primary_dark="#962B4B", on_primary="#FFFFFF", soft="#FCE8EE",
            chart_fill="#F2A7BC", chart_line="#6B3A2E", chart_kind="line", chart_markers=True,
            week_head=["#C84B6E", "#6B3A2E", "#D66584", "#854D3E", "#B03A5C"],
            week_tint=["#FFF3F6", "#FAF2F0", "#FFF5F7", "#F8F0EE", "#FFF1F4"],
            week_check=["#962B4B", "#542B21", "#A63858", "#6B3A2E", "#852240"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFF4F2", streak_mid="#F2A7BC", streak_hi="#6B3A2E",
            bar="#6B3A2E", donut_rest="#F5DCE3",
            chart_title="LO-FI EARPHONES FLOW • SÓNG ÂM TẬP TRUNG MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Dây Rối Xao Nhãng", "Đeo 1 Bên Tai", "Nốt Nhạc Bắt Nhịp",
                "Sóng Nhạc Deep Flow", "Đung Đưa Ngân Nga", "Phiêu Nhạc 100%!",
            ],
        ),
        tracker_name="🎧 Lotso Lo-Fi",
        habits=[
            Habit("Vào bàn học / làm việc đúng giờ sáng", goal=28, p=0.90),
            Habit("Bật nhạc Lo-Fi & tập trung 45p không chạm máy", goal=28, p=0.89),
            Habit("Đọc sách / ghi chú kiến thức 20 phút", goal=26, p=0.86),
            Habit("Uống đủ 2L nước lọc & cà phê điều độ", goal=30, p=0.92),
            Habit("Đi bộ nghe podcast / nhạc thư giãn 20p", goal=26, p=0.85),
            Habit("Hoàn thành xong mục tiêu chính trước tối", goal=28, p=0.88),
            Habit("Nghe nhạc nhẹ thả lỏng mắt cuối ngày", goal=28, p=0.88),
            Habit("Tắt thiết bị sớm & ngủ ngon trước 23h", goal=28, p=0.86),
        ],
        seed=750, label_tag="LO-FI EARPHONES", garden_label="SOUNDWAVE FLOW",
        grown_label="🎵 DEEP FLOW\nDAYS (≥75%):",
        tracker_capture_range="A1:AN47",
        addon_fn=_addon_lotso_lofi,
    ),
    TemplateDef(
        stem="76_Lotso_Mood_Detox_Comic", short_key="76_lotso_mood_detox",
        theme=Theme(
            slug="lotso_mood_detox", name="LOTSO MOOD DETOX COMIC", emoji="⚡",
            tagline_vi="Chuyển hóa 4 tia sét bực bội thành mưa trái tim ngọt ngào — kèm 5 đồng hồ Donut Giải Độc Cảm Xúc & thước đo tâm trạng 1–5!",
            page="#FDF6FA", card="#FFFFFF", ink="#4F1E31", muted="#946879", line="#EED5E1",
            primary="#B8456A", primary_dark="#8A2848", on_primary="#FFFFFF", soft="#FAE8F0",
            chart_fill="#F4C860", chart_line="#B8456A", chart_kind="area",
            week_head=["#B8456A", "#F4C860", "#CC5C80", "#E8B746", "#A13457"],
            week_tint=["#FDF3F7", "#FFFCEB", "#FCF4F8", "#FFF9E0", "#FAF0F4"],
            week_check=["#8A2848", "#9E700B", "#9E3557", "#8C6208", "#781F3D"],
            week_on=["#FFFFFF", "#4F3604", "#FFFFFF", "#4F3604", "#FFFFFF"],
            streak_lo="#FDF6FA", streak_mid="#F4C860", streak_hi="#8A2848",
            bar="#F4C860", donut_rest="#F2DCE6",
            chart_title="MOOD DETOX COMIC • HÀNH TRÌNH CHUYỂN HÓA STRESS THÀNH TIM",
            num_stages=6,
            stage_names=[
                "Vỡ Bánh Tia Sét", "Dán Băng Trái Tim", "Cầm Bóng Tim Nhỏ",
                "Ôm 2 Bóng Bay", "Bay Bổng Chùm Bóng", "Mưa Tim Detox 100%!",
            ],
        ),
        tracker_name="⚡ Lotso Mood Detox",
        habits=[
            Habit("Hít thở sâu 5 nhịp khi thấy căng thẳng", goal=28, p=0.90),
            Habit("Uống đủ 2L nước & ăn bữa đủ dinh dưỡng", goal=30, p=0.92),
            Habit("Hoàn thành 1 việc nhỏ nhất trước để lấy đà", goal=28, p=0.91),
            Habit("Vận động giải tỏa năng lượng 20 phút", goal=26, p=0.85),
            Habit("Hạn chế đọc tin tức tiêu cực / lướt vô thức", goal=26, p=0.84),
            Habit("Trò chuyện / chia sẻ cảm xúc tích cực", goal=26, p=0.86),
            Habit("Viết nhật ký xả stress & chấm điểm tâm trạng", goal=28, p=0.89),
            Habit("Ngủ đủ giấc để sáng mai nhẹ lòng hơn", goal=28, p=0.87),
        ],
        seed=760, label_tag="MOOD DETOX COMIC", garden_label="DETOX STUDIO",
        grown_label="💖 CALM DETOX\nDAYS (≥75%):",
        tracker_capture_range="A1:AN48",
        addon_fn=_addon_lotso_mood_detox,
    ),
    TemplateDef(
        stem="77_Lotso_Floral_Sweet_Dreams", short_key="77_lotso_sweet_dreams",
        theme=Theme(
            slug="lotso_sweet_dreams", name="LOTSO FLORAL SWEET DREAMS", emoji="🐑",
            tagline_vi="Gấu Dâu Lotso dạo bước hái hoa hồng đỏ, bó hoa xinh & chìm vào giấc mơ cừu tím pastel bồng bềnh — theo dõi giờ ngủ mỗi đêm thật êm ái!",
            page="#FFF7FB", card="#FFFFFF", ink="#542535", muted="#946B7A", line="#EFD8E4",
            primary="#C25674", primary_dark="#913550", on_primary="#FFFFFF", soft="#FCEBF1",
            chart_fill="#B89EDB", chart_line="#C25674", chart_kind="area",
            week_head=["#C25674", "#B89EDB", "#D16D89", "#A588CF", "#AD4462"],
            week_tint=["#FFF4F8", "#F7F3FC", "#FFF5F9", "#F5F0FA", "#FFF2F6"],
            week_check=["#913550", "#61428F", "#A3415D", "#523580", "#822A44"],
            week_on=["#FFFFFF", "#3B225E", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFF7FB", streak_mid="#B89EDB", streak_hi="#913550",
            bar="#B89EDB", donut_rest="#F2DFE8",
            chart_title="FLORAL SWEET DREAMS • NHỊP NGỦ NGON & BÌNH YÊN MỖI ĐÊM",
            num_stages=6,
            stage_names=[
                "Ngắm Khóm Hoa", "Hái Hoa Đầu", "Buộc Bó Hoa",
                "Ôm Hoa Ngắm Mây", "Mơ Cừu Tím", "Giấc Mơ Cừu!",
            ],
        ),
        tracker_name="🐑 Lotso Dreams",
        habits=[
            Habit("Không uống trà đặc / cà phê sau 15h00", goal=28, p=0.89),
            Habit("Ăn tối thanh đạm trước 19h30", goal=26, p=0.86),
            Habit("Tắm ấm & dưỡng da tối nhẹ nhàng", goal=30, p=0.92),
            Habit("Tổng kết thói quen & viết 1 điều biết ơn", goal=28, p=0.90),
            Habit("Cất điện thoại xa giường trước 22h15", goal=26, p=0.84),
            Habit("Đọc 10 trang sách êm dịu trước khi ngủ", goal=26, p=0.86),
            Habit("Giãn cơ nhẹ & hít thở sâu thả lỏng vai", goal=28, p=0.88),
            Habit("Ngủ sâu đủ 7.5–8 giờ mơ đẹp bên cừu tím", goal=28, p=0.87),
        ],
        seed=770, label_tag="FLORAL SWEET DREAMS", garden_label="DREAMY CLOUDS",
        grown_label="🐑 SWEET DREAM\nNIGHTS (≥75%):",
        tracker_capture_range="A1:AN47",
        addon_fn=_addon_lotso_sweet_dreams,
    ),
    TemplateDef(
        stem="78_Lotso_Daisy_Cheek_Glow", short_key="78_lotso_daisy_glow",
        theme=Theme(
            slug="lotso_daisy_glow", name="LOTSO DAISY CHEEK GLOW", emoji="🌼",
            tagline_vi="Lotso dạo bước bắt gặp bông cúc trắng, cúi nhặt, cài lên tai & áp má nháy mắt rạng rỡ — cùng 5 thanh tiến độ tuần nắng vàng!",
            page="#FFF9F2", card="#FFFFFF", ink="#542430", muted="#966C76", line="#F0DADF",
            primary="#B94E66", primary_dark="#8A2F44", on_primary="#FFFFFF", soft="#FCEBEF",
            chart_fill="#F6CE55", chart_line="#B94E66", chart_kind="column",
            week_head=["#B94E66", "#F6CE55", "#C9637A", "#EBC03D", "#A33E55"],
            week_tint=["#FFF4F6", "#FFFCEB", "#FFF5F7", "#FFF9E0", "#FFF2F4"],
            week_check=["#8A2F44", "#997006", "#9E3B52", "#876104", "#782438"],
            week_on=["#FFFFFF", "#4D3702", "#FFFFFF", "#4D3702", "#FFFFFF"],
            streak_lo="#FFF9F2", streak_mid="#F6CE55", streak_hi="#8A2F44",
            bar="#F6CE55", donut_rest="#F5DFE4",
            chart_title="DAISY CHEEK GLOW • ĐỘ RẠNG RỠ HOA CÚC MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Thấy Hoa Cúc", "Cúi Nhặt Hoa", "Ngắm Hoa Cúc",
                "Cài Lên Tai", "Áp Má Nháy Mắt", "Hoa Cúc Rạng Rỡ",
            ],
        ),
        tracker_name="🌼 Lotso Daisy Glow",
        habits=[
            Habit("Mỉm cười dịu dàng & uống nước ấm sáng", goal=30, p=0.92),
            Habit("Skincare giữ ẩm & thoa kem chống nắng", goal=30, p=0.93),
            Habit("Giãn cơ / Yoga nhẹ 20 phút buổi sáng", goal=26, p=0.86),
            Habit("Hoàn thành 3 ưu tiên chính thật bình thản", goal=28, p=0.89),
            Habit("Uống đủ 2L nước lọc cho làn da rạng rỡ", goal=30, p=0.91),
            Habit("Đọc sách / học điều mới mẻ 20 phút", goal=26, p=0.86),
            Habit("Gửi lời khen ấm áp đến chính mình", goal=28, p=0.89),
            Habit("Đi ngủ sớm & nghỉ ngơi trọn vẹn 8h", goal=28, p=0.87),
        ],
        seed=780, label_tag="DAISY CHEEK GLOW", garden_label="DAISY FIELD",
        grown_label="🌼 DAISY GLOW\nDAYS (≥75%):",
        tracker_capture_range="A1:AN47",
        addon_fn=_addon_lotso_daisy_glow,
    ),
    TemplateDef(
        stem="79_Lotso_Bunny_Headband_Selfcare", short_key="79_lotso_bunny_selfcare",
        theme=Theme(
            slug="lotso_bunny_selfcare", name="LOTSO BUNNY HEADBAND SELFCARE", emoji="🐰",
            tagline_vi="Chu trình Spa Self-Care phân nhóm tự động ☀️ Sáng · 🍓 Ban Ngày · 🐰 Spa Tối cùng Lotso đeo bờm tai thỏ tím viền bèo cực yêu!",
            page="#FCF7FC", card="#FFFFFF", ink="#472644", muted="#8B6B88", line="#EBD8EA",
            primary="#A8649E", primary_dark="#783D70", on_primary="#FFFFFF", soft="#F6EAF5",
            chart_fill="#EB7B9B", chart_line="#A8649E", chart_kind="area",
            week_head=["#A8649E", "#EB7B9B", "#BA79B0", "#F090AC", "#914E87"],
            week_tint=["#FAF2FA", "#FFF4F7", "#FBF3FB", "#FFF5F8", "#F7EEF7"],
            week_check=["#783D70", "#B53D60", "#8A4A82", "#C44B6E", "#693261"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FCF7FC", streak_mid="#EB7B9B", streak_hi="#783D70",
            bar="#EB7B9B", donut_rest="#EFE0EE",
            chart_title="BUNNY HEADBAND SELFCARE • CHU TRÌNH CHĂM SÓC BẢN THÂN",
            num_stages=6,
            stage_names=[
                "Lướt Điện Thoại Thỏ", "Cầm Bờm Tai Thỏ", "Đeo Bờm Nơ Xinh",
                "Đắp Mặt Nạ Dâu", "Tự Tin Nghiêng Đầu", "Rạng Ngời Self-Care!",
            ],
        ),
        tracker_name="🐰 Lotso SelfCare",
        habits=[
            # Morning (0..2)
            Habit("☀️ Rửa mặt sạch, dưỡng ẩm & chống nắng", goal=30, p=0.94),
            Habit("☀️ Uống nước ấm & vận động 15 phút", goal=28, p=0.89),
            Habit("☀️ Ăn sáng lành mạnh & bổ sung vitamin", goal=28, p=0.88),
            # Daytime (3..5)
            Habit("🍓 Uống đủ 2.2L nước giữ ẩm làn da", goal=30, p=0.92),
            Habit("🍓 Nghỉ mắt & ngồi thẳng lưng khi làm việc", goal=28, p=0.87),
            Habit("🍓 Ăn nhiều rau quả, hạn chế đồ ngọt", goal=26, p=0.85),
            # Night Spa (6..8)
            Habit("🐰 Đặt điện thoại xuống & đeo bờm thỏ spa", goal=28, p=0.88),
            Habit("🐰 Tẩy trang, đắp mặt nạ / skincare tối", goal=30, p=0.93),
            Habit("🐰 Ngủ sớm làm đẹp trước 23h đủ 8 tiếng", goal=28, p=0.87),
        ],
        seed=790, label_tag="BUNNY SELFCARE SPA", garden_label="BUNNY SPA",
        grown_label="🐰 SPA SELF-CARE\nDAYS (≥75%):",
        tracker_capture_range="A1:AN46",
        addon_fn=_addon_lotso_bunny_selfcare,
    ),
    TemplateDef(
        stem="80_Lotso_Berry_Gift_Box_Party", short_key="80_lotso_gift_box",
        theme=Theme(
            slug="lotso_gift_box", name="LOTSO BERRY GIFT BOX PARTY", emoji="🎁",
            tagline_vi="Gấu Dâu Lotso lấp ló sau hộp quà hồng, đội mũ tiệc vàng, ôm bánh Cupcake ước nguyện & bật nhảy tung Confetti ăn mừng 100%!",
            page="#FFF6F9", card="#FFFFFF", ink="#541C30", muted="#966374", line="#F0D4DE",
            primary="#C43E67", primary_dark="#942449", on_primary="#FFFFFF", soft="#FCE7EF",
            chart_fill="#F396B4", chart_line="#C43E67", chart_kind="line", chart_markers=True,
            week_head=["#C43E67", "#F5CB69", "#D95980", "#EAB948", "#AD2E56"],
            week_tint=["#FFF3F7", "#FFFCEB", "#FFF4F8", "#FFF9E0", "#FFF1F5"],
            week_check=["#942449", "#8A6208", "#A83056", "#7A5404", "#821C3E"],
            week_on=["#FFFFFF", "#4D3504", "#FFFFFF", "#4D3504", "#FFFFFF"],
            streak_lo="#FFF6F9", streak_mid="#F396B4", streak_hi="#942449",
            bar="#F5CB69", donut_rest="#F5DCE5",
            chart_title="BERRY GIFT BOX PARTY • NHỊP MỞ HỘP QUÀ & ĂN MỪNG MỖI NGÀY",
            num_stages=6,
            stage_names=[
                "Hộp Quà Lấp Ló", "Đẩy Nắp Tò Mò", "Chui Ra Mũ Tiệc",
                "Ôm Bánh Cupcake", "Nhắm Mắt Ước Nguyện", "Nhảy Mừng Confetti!",
            ],
        ),
        tracker_name="🎁 Lotso Gift Party",
        habits=[
            Habit("Khởi đầu ngày mới tích cực & đúng giờ", goal=30, p=0.92),
            Habit("Uống đủ 2L nước giữ sức bền cả ngày", goal=30, p=0.92),
            Habit("Tập thể dục / đi bộ sôi động 25 phút", goal=26, p=0.86),
            Habit("Hoàn thành 3 việc quan trọng nhất ngày", goal=28, p=0.89),
            Habit("Đọc sách / trau dồi kỹ năng 20 phút", goal=26, p=0.86),
            Habit("Kết nối / lan tỏa năng lượng vui đến bạn bè", goal=28, p=0.88),
            Habit("Ghi lại 1 thành tích đáng ăn mừng hôm nay", goal=28, p=0.89),
            Habit("Tổng kết ngày & ngủ ngon trước 23h00", goal=28, p=0.87),
        ],
        seed=800, label_tag="BERRY GIFT PARTY", garden_label="GIFT BOX PARTY",
        grown_label="🎁 GIFT PARTY\nDAYS (≥75%):",
        tracker_capture_range="A1:AN47",
        addon_fn=_addon_lotso_gift_box,
    ),
    # =========================================================================
    #  BATCH 10: 8 CHRISTMAS HOLIDAY THEMES (#81 .. #88 — Authentic Irasutoya!)
    # =========================================================================
    TemplateDef(
        stem="81_Christmas_Tree_Glow", short_key="81_xmas_tree_glow",
        theme=Theme(
            slug="xmas_tree_glow", name="CHRISTMAS TREE GLOW", emoji="🎄",
            tagline_vi="Từ cây thông mộc xanh đến quả châu đỏ, đèn dây lấp lánh, ngôi sao đỉnh & hộp quà Giáng Sinh rực sáng 100%!",
            page="#F4FAF6", card="#FFFFFF", ink="#1E3A2B", muted="#638070", line="#D2E6DA",
            primary="#1E6B47", primary_dark="#134B31", on_primary="#FFFFFF", soft="#E5F4EC",
            chart_fill="#8CD1AC", chart_line="#1E6B47", chart_kind="area",
            week_head=["#1E6B47", "#C63637", "#2B7D55", "#D49B2A", "#17593A"],
            week_tint=["#F1F9F4", "#FDF2F2", "#F2FAF5", "#FDF8EC", "#EDF7F1"],
            week_check=["#134B31", "#992223", "#1C5C3D", "#9E6E10", "#0E3D27"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#3B2804", "#FFFFFF"],
            streak_lo="#F4FAF6", streak_mid="#8CD1AC", streak_hi="#134B31",
            bar="#C63637", donut_rest="#DCECE3",
            chart_title="CHRISTMAS TREE GLOW • NHỊP THẮP SÁNG CÂY THÔNG MỖI NGÀY",
            num_stages=6,
            stage_names=["Cây Thông Mộc", "Quả Châu Đỏ", "Cây Thông Nhỏ", "Trang Trí Đèn", "Ngôi Sao Đỉnh", "Rực Sáng 100%"],
        ),
        tracker_name="🎄 Christmas Tree",
        habits=[
            Habit("Thức dậy đúng giờ & hít thở không khí sáng", goal=30, p=0.92),
            Habit("Uống đủ 2L nước giữ cơ thể tràn sức sống", goal=30, p=0.92),
            Habit("Tập thể dục / đi bộ ấm người 25 phút", goal=26, p=0.86),
            Habit("Hoàn thành 3 ưu tiên quan trọng nhất ngày", goal=28, p=0.90),
            Habit("Đọc sách / trau dồi kỹ năng 20 phút", goal=26, p=0.86),
            Habit("Dọn gọn góc bàn & không gian ấm cúng", goal=28, p=0.88),
            Habit("Ghi lại 1 điều biết ơn ấm áp cuối ngày", goal=28, p=0.89),
            Habit("Đi ngủ sớm đủ 8 tiếng trước 23h00", goal=28, p=0.87),
        ],
        seed=810, label_tag="CHRISTMAS TREE GLOW", garden_label="PINE TREE GLOW",
        grown_label="🎄 GLOWING TREE\nDAYS (≥75%):",
        tracker_capture_range="A1:AN44",
        addon_fn=_addon_holiday_weekly,
    ),
    TemplateDef(
        stem="82_Cozy_Snowman_Build", short_key="82_xmas_snowman_build",
        theme=Theme(
            slug="xmas_snowman_build", name="COZY SNOWMAN BUILD", emoji="⛄",
            tagline_vi="Từ bông tuyết đầu mùa, viên tuyết tròn, đắp thân quấn khăn mũ đến gia đình người tuyết rạng rỡ 100%!",
            page="#F3F9FE", card="#FFFFFF", ink="#1E364D", muted="#66829B", line="#D3E4F2",
            primary="#2E74A8", primary_dark="#1D537D", on_primary="#FFFFFF", soft="#E6F2FC",
            chart_fill="#93C5E8", chart_line="#2E74A8", chart_kind="area",
            week_head=["#2E74A8", "#5899C9", "#D95D5D", "#4285B8", "#225E8C"],
            week_tint=["#F1F8FE", "#F4FAFE", "#FEF4F4", "#F2F8FD", "#EEF6FC"],
            week_check=["#1D537D", "#2E6A96", "#A63737", "#235C87", "#16466B"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#F3F9FE", streak_mid="#93C5E8", streak_hi="#1D537D",
            bar="#5899C9", donut_rest="#DCEBF7",
            chart_title="COZY SNOWMAN BUILD • NHỊP ĐẮP NGƯỜI TUYẾT MỖI NGÀY",
            num_stages=6,
            stage_names=["Bông Tuyết Rơi", "Viên Tuyết Nhỏ", "Đắp Thân Tuyết", "Quấn Khăn Mũ", "Mũi Cà Rốt Vui", "Gia Đình Tuyết"],
        ),
        tracker_name="⛄ Cozy Snowman",
        habits=[
            Habit("Khởi động buổi sáng nhẹ nhàng & uống nước ấm", goal=30, p=0.92),
            Habit("Giữ ấm cơ thể & dưỡng ẩm da mùa đông", goal=30, p=0.91),
            Habit("Vận động 20 phút đánh thức năng lượng", goal=26, p=0.86),
            Habit("Tập trung hoàn thành đầu việc trọng tâm", goal=28, p=0.89),
            Habit("Đọc 15 trang sách bên tách trà ấm", goal=26, p=0.86),
            Habit("Giảm màn hình vô thức, giữ tâm trí tĩnh", goal=26, p=0.85),
            Habit("Nhắn tin hỏi thăm người thân / bạn bè", goal=24, p=0.84),
            Habit("Ngủ sớm êm ấm đủ 7.5–8 tiếng mỗi đêm", goal=28, p=0.88),
        ],
        seed=820, label_tag="COZY SNOWMAN BUILD", garden_label="SNOWMAN YARD",
        grown_label="⛄ SNOWMAN\nDAYS (≥75%):",
        tracker_capture_range="A1:AN44",
        addon_fn=_addon_holiday_weekly,
    ),
    TemplateDef(
        stem="83_Gingerbread_Bakery", short_key="83_xmas_gingerbread_bakery",
        theme=Theme(
            slug="xmas_gingerbread_bakery", name="GINGERBREAD BAKERY", emoji="🍪",
            tagline_vi="Từ bột mì & khuôn bánh quy đến chú bánh gừng cười tươi, ngôi nhà bánh ngọt & tiệc Bûche de Noël thơm lừng 100%!",
            page="#FDF7F0", card="#FFFFFF", ink="#4A2A1A", muted="#8E6C5A", line="#EEDBC8",
            primary="#A3562A", primary_dark="#783B18", on_primary="#FFFFFF", soft="#F9ECDE",
            chart_fill="#E0A579", chart_line="#A3562A", chart_kind="column",
            week_head=["#A3562A", "#C44536", "#B86B3B", "#3B7A57", "#8C461F"],
            week_tint=["#FCF5EE", "#FDF3F1", "#FCF6F0", "#F2F8F4", "#FAF2EA"],
            week_check=["#783B18", "#962B1E", "#874923", "#24573B", "#663012"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FDF7F0", streak_mid="#E0A579", streak_hi="#783B18",
            bar="#C44536", donut_rest="#F2E2D2",
            chart_title="GINGERBREAD BAKERY • MẺ BÁNH KỶ LUẬT NGỌT NGÀO MỖI NGÀY",
            num_stages=6,
            stage_names=["Bột & Nguyên Liệu", "Khuôn Bánh Quy", "Bánh Quy Nướng", "Bánh Gừng Cười", "Nhà Bánh Gừng", "Tiệc Bánh Noel"],
        ),
        tracker_name="🍪 Gingerbread",
        habits=[
            Habit("Ăn sáng đủ chất & hạn chế đồ ngọt dư", goal=28, p=0.90),
            Habit("Uống đủ 2L nước lọc thanh lọc cơ thể", goal=30, p=0.92),
            Habit("Tự chuẩn bị ít nhất 1 bữa ăn lành mạnh", goal=26, p=0.86),
            Habit("Hoàn thành 3 việc quan trọng đúng hạn", goal=28, p=0.89),
            Habit("Vận động đốt năng lượng 25 phút", goal=26, p=0.85),
            Habit("Học thêm 1 kiến thức / công thức mới", goal=24, p=0.84),
            Habit("Ghi chép thu chi gọn gàng cuối ngày", goal=28, p=0.88),
            Habit("Dọn sạch bếp/bàn & ngủ trước 23h00", goal=28, p=0.87),
        ],
        seed=830, label_tag="GINGERBREAD BAKERY", garden_label="BAKERY OVEN",
        grown_label="🍪 SWEET BAKERY\nDAYS (≥75%):",
        tracker_capture_range="A1:AN44",
        addon_fn=_addon_holiday_minimal,
    ),
    TemplateDef(
        stem="84_Santa_Gift_Delivery", short_key="84_xmas_santa_delivery",
        theme=Theme(
            slug="xmas_santa_delivery", name="SANTA GIFT DELIVERY", emoji="🎅",
            tagline_vi="Từ lá thư gửi ông già Noel, tất treo quà, núi hộp quà đến xe tuần lộc bay & ông già Noel ăn mừng 100%!",
            page="#FFF5F6", card="#FFFFFF", ink="#4D1920", muted="#94626A", line="#F2D4D8",
            primary="#BA2634", primary_dark="#8C1722", on_primary="#FFFFFF", soft="#FCE8EA",
            chart_fill="#E88A94", chart_line="#BA2634", chart_kind="line", chart_markers=True,
            week_head=["#BA2634", "#1F6F4A", "#D43B49", "#D9A026", "#9E1E2B"],
            week_tint=["#FFF2F3", "#F1F9F5", "#FFF4F5", "#FEF9EC", "#FDEFF1"],
            week_check=["#8C1722", "#145235", "#A12531", "#996C0C", "#78131D"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#422E04", "#FFFFFF"],
            streak_lo="#FFF5F6", streak_mid="#E88A94", streak_hi="#8C1722",
            bar="#1F6F4A", donut_rest="#F5DCE0",
            chart_title="SANTA GIFT DELIVERY • TIẾN ĐỘ TRAO QUÀ KỶ LUẬT MỖI NGÀY",
            num_stages=6,
            stage_names=["Thư Gửi Noel", "Tất Treo Quà", "Núi Hộp Quà", "Santa Vác Quà", "Xe Tuần Lộc", "Phát Quà 100%"],
        ),
        tracker_name="🎅 Santa Delivery",
        habits=[
            Habit("Lập danh sách 3 mục tiêu quà tặng ngày", goal=30, p=0.92),
            Habit("Bắt tay vào việc khó nhất trước 10h sáng", goal=28, p=0.89),
            Habit("Uống đủ 2L nước & giữ năng lượng bền", goal=30, p=0.92),
            Habit("Vận động / chạy bộ rèn sức bền 25 phút", goal=26, p=0.86),
            Habit("Hoàn thành công việc đúng deadline", goal=28, p=0.90),
            Habit("Đọc sách / nghe podcast phát triển 20p", goal=26, p=0.86),
            Habit("Làm 1 hành động tử tế cho người xung quanh", goal=26, p=0.87),
            Habit("Tổng kết & nghỉ ngơi nạp sức trước 23h", goal=28, p=0.88),
        ],
        seed=840, label_tag="SANTA GIFT DELIVERY", garden_label="SANTA EXPRESS",
        grown_label="🎁 GIFTS DELIVERED\nDAYS (≥75%):",
        tracker_capture_range="A1:AN44",
        addon_fn=_addon_holiday_weekly,
    ),
    TemplateDef(
        stem="85_Winter_Hot_Cocoa_Cafe", short_key="85_xmas_hot_cocoa_cafe",
        theme=Theme(
            slug="xmas_hot_cocoa_cafe", name="WINTER HOT COCOA CAFE", emoji="☕",
            tagline_vi="Từ chiếc cốc sứ mùa đông, bột ca cao ấm, kẹo marshmallow mềm mịn đến ly kem tươi & góc cafe bánh Noel 100%!",
            page="#FCF6F2", card="#FFFFFF", ink="#422B22", muted="#8A7065", line="#EADAD0",
            primary="#7D4A34", primary_dark="#593221", on_primary="#FFFFFF", soft="#F5E9E2",
            chart_fill="#CCA38E", chart_line="#7D4A34", chart_kind="area",
            week_head=["#7D4A34", "#B86B4B", "#945B42", "#C9896B", "#693C29"],
            week_tint=["#FAF3EE", "#FDF5F0", "#FBF4EF", "#FCF6F2", "#F7EFEA"],
            week_check=["#593221", "#8A462B", "#6B3D29", "#945B40", "#4A2719"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FCF6F2", streak_mid="#CCA38E", streak_hi="#593221",
            bar="#B86B4B", donut_rest="#EDE0D8",
            chart_title="WINTER HOT COCOA CAFE • NHỊP SỐNG ẤM ÁP & TỈNH TÁO MỖI NGÀY",
            num_stages=6,
            stage_names=["Cốc Mùa Đông", "Bột Ca Cao Ấm", "Kẹo Dẻo Mềm", "Pha Ca Cao Nóng", "Kem Tươi Quế", "Góc Cafe Noel"],
        ),
        tracker_name="☕ Hot Cocoa Cafe",
        habits=[
            Habit("Dậy sớm thong thả thưởng thức đồ uống ấm", goal=30, p=0.92),
            Habit("Tập trung Deep Work 2 phiên không phân tâm", goal=28, p=0.89),
            Habit("Uống đủ 2L nước xen kẽ trà / ca cao ấm", goal=30, p=0.91),
            Habit("Nghỉ giữa giờ 10 phút giãn vai & mắt", goal=28, p=0.88),
            Habit("Đọc 20 phút sách yêu thích buổi chiều", goal=26, p=0.86),
            Habit("Đi bộ thư giãn 20 phút cuối ngày", goal=26, p=0.85),
            Habit("Viết nhật ký cảm xúc & 3 điều ấm lòng", goal=28, p=0.89),
            Habit("Tắt thiết bị sớm & ngủ ngon trước 23h", goal=28, p=0.87),
        ],
        seed=850, label_tag="WINTER HOT COCOA CAFE", garden_label="COCOA LOUNGE",
        grown_label="☕ COZY COCOA\nDAYS (≥75%):",
        tracker_capture_range="A1:AN44",
        addon_fn=_addon_holiday_minimal,
    ),
    TemplateDef(
        stem="86_Reindeer_Bell_Parade", short_key="86_xmas_reindeer_parade",
        theme=Theme(
            slug="xmas_reindeer_parade", name="REINDEER BELL PARADE", emoji="🦌",
            tagline_vi="Từ tiếng chuông vàng Giáng Sinh, mũ Noel đỏ đến bé tuần lộc mũi đỏ rạng rỡ diện áo Noel tung tăng nhảy múa 100%!",
            page="#FEF8F2", card="#FFFFFF", ink="#4F241D", muted="#966C64", line="#F0DACF",
            primary="#B03E2E", primary_dark="#82291C", on_primary="#FFFFFF", soft="#FCEBE8",
            chart_fill="#E69E73", chart_line="#B03E2E", chart_kind="column",
            week_head=["#B03E2E", "#D49B2A", "#C45443", "#2E7855", "#943123"],
            week_tint=["#FDF3F1", "#FEF9EB", "#FDF4F2", "#F1F9F5", "#FBEFED"],
            week_check=["#82291C", "#996C0C", "#943627", "#1C593C", "#6E1F14"],
            week_on=["#FFFFFF", "#3D2A04", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FEF8F2", streak_mid="#E69E73", streak_hi="#82291C",
            bar="#D49B2A", donut_rest="#F5E2DC",
            chart_title="REINDEER BELL PARADE • NHỊP CHUÔNG VUI TƯƠI MỖI NGÀY",
            num_stages=6,
            stage_names=["Chuông Vàng", "Mũ Noel Đỏ", "Bé Tuần Lộc", "Mũi Đỏ Rạng Rỡ", "Áo Noel Xinh", "Tung Tăng 100%"],
        ),
        tracker_name="🦌 Reindeer Parade",
        habits=[
            Habit("Khởi đầu buổi sáng đầy năng lượng tích cực", goal=30, p=0.92),
            Habit("Chạy bộ / vận động sôi động 25 phút", goal=26, p=0.87),
            Habit("Uống đủ 2L nước giữ sức bền cả ngày", goal=30, p=0.92),
            Habit("Chinh phục 3 nhiệm vụ quan trọng nhất", goal=28, p=0.89),
            Habit("Luyện ngoại ngữ / kỹ năng mới 20 phút", goal=26, p=0.86),
            Habit("Ăn nhiều rau xanh & trái cây tươi", goal=28, p=0.88),
            Habit("Chia sẻ năng lượng vui vẻ với bạn bè", goal=26, p=0.87),
            Habit("Ngủ sớm đúng giờ phục hồi năng lượng", goal=28, p=0.87),
        ],
        seed=860, label_tag="REINDEER BELL PARADE", garden_label="RUDOLPH PARADE",
        grown_label="🔔 JINGLE BELL\nDAYS (≥75%):",
        tracker_capture_range="A1:AN44",
        addon_fn=_addon_holiday_weekly,
    ),
    TemplateDef(
        stem="87_Christmas_Snow_Village", short_key="87_xmas_cozy_village",
        theme=Theme(
            slug="xmas_cozy_village", name="CHRISTMAS SNOW VILLAGE", emoji="🏘️",
            tagline_vi="Từ cánh đồng tuyết trắng, đèn đường ấm, nhà gỗ mái tuyết, lò sưởi hồng đến quả cầu tuyết ngôi làng Giáng Sinh 100%!",
            page="#F4F7FD", card="#FFFFFF", ink="#1E304D", muted="#667996", line="#D5E0F0",
            primary="#34568B", primary_dark="#223B63", on_primary="#FFFFFF", soft="#E7EEF9",
            chart_fill="#8EAAD4", chart_line="#34568B", chart_kind="area",
            week_head=["#34568B", "#C84B4B", "#4A6FA5", "#D9A13B", "#264270"],
            week_tint=["#F1F5FC", "#FDF2F2", "#F3F6FC", "#FEF9EE", "#EDF2FA"],
            week_check=["#223B63", "#942E2E", "#2F5080", "#996C15", "#182D4F"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#3D2B05", "#FFFFFF"],
            streak_lo="#F4F7FD", streak_mid="#8EAAD4", streak_hi="#223B63",
            bar="#D9A13B", donut_rest="#DCE5F2",
            chart_title="CHRISTMAS SNOW VILLAGE • THẮP ĐÈN NGÔI LÀNG TUYẾT MỖI NGÀY",
            num_stages=6,
            stage_names=["Đất Tuyết Trắng", "Đèn Đường Ấm", "Nhà Gỗ Tuyết", "Mái Phủ Tuyết", "Lò Sưởi Ấm Áp", "Làng Tuyết 100%"],
        ),
        tracker_name="🏘️ Snow Village",
        habits=[
            Habit("Dậy đúng giờ & mở rèm đón ánh sáng", goal=30, p=0.92),
            Habit("Dọn gọn phòng ngủ & bàn làm việc 10p", goal=28, p=0.90),
            Habit("Uống đủ 2L nước & ăn uống lành mạnh", goal=30, p=0.91),
            Habit("Hoàn thành công việc trọng tâm trong ngày", goal=28, p=0.89),
            Habit("Vận động nhẹ / đi bộ ngoài trời 20p", goal=26, p=0.86),
            Habit("Đọc sách / viết nhật ký tĩnh tâm 20p", goal=26, p=0.86),
            Habit("Kiểm soát chi tiêu & tiết kiệm mỗi ngày", goal=28, p=0.88),
            Habit("Thư giãn buổi tối & ngủ đủ 8 tiếng", goal=28, p=0.87),
        ],
        seed=870, label_tag="CHRISTMAS SNOW VILLAGE", garden_label="SNOWY VILLAGE",
        grown_label="🏡 VILLAGE LIGHT\nDAYS (≥75%):",
        tracker_capture_range="A1:AN44",
        addon_fn=_addon_holiday_minimal,
    ),
    TemplateDef(
        stem="88_Christmas_Wreath_Candle", short_key="88_xmas_wreath_candle",
        theme=Theme(
            slug="xmas_wreath_candle", name="CHRISTMAS WREATH & CANDLE", emoji="🕯️",
            tagline_vi="Từ nhành lá nhựa ruồi xanh, vòng lá mộc, chuông nơ đỏ, ánh nến ấm áp đến vòng nguyệt quế trái tim hoàn hảo 100%!",
            page="#F6FAF5", card="#FFFFFF", ink="#233D2E", muted="#6B8574", line="#D7E6D9",
            primary="#2A704A", primary_dark="#1C5234", on_primary="#FFFFFF", soft="#E8F4EB",
            chart_fill="#90C7A5", chart_line="#2A704A", chart_kind="line", chart_markers=True,
            week_head=["#2A704A", "#B83B48", "#3B855C", "#C99A36", "#1F5C3B"],
            week_tint=["#F2F9F3", "#FDF2F3", "#F3FAF4", "#FDF8EC", "#EEF7F0"],
            week_check=["#1C5234", "#8A242F", "#276643", "#8F6914", "#144229"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#3B2B06", "#FFFFFF"],
            streak_lo="#F6FAF5", streak_mid="#90C7A5", streak_hi="#1C5234",
            bar="#B83B48", donut_rest="#DFECE1",
            chart_title="WREATH & CANDLE • NHỊP THẮP NẾN AN LÀNH MỖI NGÀY",
            num_stages=6,
            stage_names=["Cành Thông Lá", "Vòng Lá Mộc", "Chuông Nơ Đỏ", "Vòng Hoa Xanh", "Thắp Nến Ấm", "Vòng Hoa 100%"],
        ),
        tracker_name="🕯️ Wreath & Candle",
        habits=[
            Habit("Thiền / hít thở sâu chánh niệm 10 phút", goal=28, p=0.90),
            Habit("Uống đủ 2L nước & ăn nhiều rau xanh", goal=30, p=0.92),
            Habit("Tập Yoga / giãn cơ nhẹ nhàng 25 phút", goal=26, p=0.86),
            Habit("Hoàn thành 3 ưu tiên chính thật bình tĩnh", goal=28, p=0.89),
            Habit("Đọc sách nuôi dưỡng tâm hồn 20 phút", goal=26, p=0.87),
            Habit("Dành 15 phút không mạng xã hội buổi tối", goal=26, p=0.85),
            Habit("Viết 3 điều biết ơn bên ánh nến ấm", goal=28, p=0.89),
            Habit("Đi ngủ sớm êm đềm trước 23h00", goal=28, p=0.88),
        ],
        seed=880, label_tag="WREATH & CANDLE", garden_label="HOLIDAY WREATH",
        grown_label="🕯️ PEACEFUL\nDAYS (≥75%):",
        tracker_capture_range="A1:AN44",
        addon_fn=_addon_holiday_weekly,
    ),
    # =========================================================================
    #  BATCH 11: 7 NEW YEAR CELEBRATION THEMES (#89 .. #95)
    # =========================================================================
    TemplateDef(
        stem="89_Fireworks_Countdown", short_key="89_ny_fireworks_countdown",
        theme=Theme(
            slug="ny_fireworks_countdown", name="FIREWORKS COUNTDOWN", emoji="🎆",
            tagline_vi="Từ đồng hồ đếm ngược 12h, pháo tép khởi động, bầu trời ánh sao đến pháo hoa nở rộ & đại tiệc giao thừa 100%!",
            page="#F5F4FD", card="#FFFFFF", ink="#26204A", muted="#6E6994", line="#DCD8F2",
            primary="#4C389E", primary_dark="#342378", on_primary="#FFFFFF", soft="#ECE9FA",
            chart_fill="#9D8CE0", chart_line="#4C389E", chart_kind="column",
            week_head=["#4C389E", "#D97724", "#634EB8", "#D63E6C", "#3A2882"],
            week_tint=["#F3F1FC", "#FEF6EE", "#F5F3FD", "#FDF2F6", "#EFECFA"],
            week_check=["#342378", "#9E4F0D", "#463494", "#A12249", "#271961"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#F5F4FD", streak_mid="#9D8CE0", streak_hi="#342378",
            bar="#D97724", donut_rest="#E2DFF5",
            chart_title="FIREWORKS COUNTDOWN • NHỊP BỨT PHÁ ĐẾM NGƯỢC MỖI NGÀY",
            num_stages=6,
            stage_names=["Đếm Ngược 12h", "Pháo Tép Nhỏ", "Ánh Sao Đêm", "Pháo Hoa Nở Rộ", "Cầu Giấy Mừng", "Giao Thừa 100%"],
        ),
        tracker_name="🎆 Fireworks NY",
        habits=[
            Habit("Dậy sớm bắt đầu ngày mới thật chủ động", goal=30, p=0.92),
            Habit("Hoàn thành 1 mục tiêu bứt phá quan trọng", goal=28, p=0.90),
            Habit("Uống đủ 2L nước & ăn uống khoa học", goal=30, p=0.92),
            Habit("Tập luyện thể lực 30 phút tràn năng lượng", goal=26, p=0.86),
            Habit("Học kỹ năng mới / đọc sách 25 phút", goal=26, p=0.87),
            Habit("Ghi lại tiến độ mục tiêu năm mỗi ngày", goal=28, p=0.89),
            Habit("Không trì hoãn — xử lý việc gọn trong ngày", goal=26, p=0.85),
            Habit("Ngủ đủ 8 tiếng sẵn sàng cho ngày mai", goal=28, p=0.88),
        ],
        seed=890, label_tag="FIREWORKS COUNTDOWN", garden_label="FIREWORKS SKY",
        grown_label="🎆 FIREWORKS\nDAYS (≥75%):",
        tracker_capture_range="A1:AN44",
        addon_fn=_addon_holiday_weekly,
    ),
    TemplateDef(
        stem="90_Lucky_Red_Envelope", short_key="90_ny_lucky_red_envelope",
        theme=Theme(
            slug="ny_lucky_red_envelope", name="LUCKY RED ENVELOPE", emoji="🧧",
            tagline_vi="Từ bao lì xì đỏ khai xuân, đồng xu vàng, túi lộc đầy tay, núi vàng tài lộc & hoa mai nở đến thuyền châu báu 100%!",
            page="#FFF6F4", card="#FFFFFF", ink="#541C1A", muted="#996462", line="#F2D7D4",
            primary="#C02A2A", primary_dark="#8F1A1A", on_primary="#FFFFFF", soft="#FDEAE8",
            chart_fill="#F0B85A", chart_line="#C02A2A", chart_kind="area",
            week_head=["#C02A2A", "#D99B26", "#D44242", "#C4841D", "#A32020"],
            week_tint=["#FFF3F2", "#FEF9EC", "#FFF4F3", "#FDF6E6", "#FDEFEF"],
            week_check=["#8F1A1A", "#96660B", "#A32828", "#875608", "#7A1414"],
            week_on=["#FFFFFF", "#3D2904", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFF6F4", streak_mid="#F0B85A", streak_hi="#8F1A1A",
            bar="#D99B26", donut_rest="#F5DFDC",
            chart_title="LUCKY RED ENVELOPE • TÍCH LŨY LỘC KỶ LUẬT MỖI NGÀY",
            num_stages=6,
            stage_names=["Bao Lì Xì Đỏ", "Đồng Xu Vàng", "Túi Lộc Xuân", "Núi Vàng Lộc", "Cành Mai Nở", "Thuyền Báu 100%"],
        ),
        tracker_name="🧧 Lucky Envelope",
        habits=[
            Habit("Ghi chép thu chi rõ ràng 100% cuối ngày", goal=30, p=0.93),
            Habit("Tiết kiệm / bỏ ống heo mục tiêu năm mới", goal=28, p=0.90),
            Habit("Không mua sắm bốc đồng (No-spend check)", goal=26, p=0.86),
            Habit("Hoàn thành 3 đầu việc tạo giá trị chính", goal=28, p=0.90),
            Habit("Đọc sách tài chính / chuyên môn 20 phút", goal=26, p=0.86),
            Habit("Uống đủ 2L nước & ăn uống tiết kiệm sạch", goal=30, p=0.91),
            Habit("Vận động 25 phút giữ sức khỏe vàng", goal=26, p=0.86),
            Habit("Ngủ sớm dưỡng thần trước 23h00", goal=28, p=0.87),
        ],
        seed=900, label_tag="LUCKY RED ENVELOPE", garden_label="FORTUNE VAULT",
        grown_label="🧧 LUCKY FORTUNE\nDAYS (≥75%):",
        tracker_capture_range="A1:AN44",
        addon_fn=_addon_holiday_minimal,
    ),
    TemplateDef(
        stem="91_Maneki_Neko_Fortune", short_key="91_ny_maneki_neko",
        theme=Theme(
            slug="ny_maneki_neko", name="MANEKI NEKO FORTUNE", emoji="🐱",
            tagline_vi="Từ chiếc chuông vàng, đệm đỏ truyền thống, chú mèo thần tài vẫy tay gọi lộc ôm tiền vàng đến phú quý viên mãn 100%!",
            page="#FFF8F2", card="#FFFFFF", ink="#52221E", muted="#946864", line="#F0DDD2",
            primary="#BD3630", primary_dark="#8C221D", on_primary="#FFFFFF", soft="#FCECE6",
            chart_fill="#F2B866", chart_line="#BD3630", chart_kind="line", chart_markers=True,
            week_head=["#BD3630", "#DE9E2C", "#CF4D47", "#3D8260", "#A12B25"],
            week_tint=["#FFF4F0", "#FEF9EB", "#FFF5F2", "#F2FAF5", "#FDF0EC"],
            week_check=["#8C221D", "#99690E", "#9E302B", "#245E41", "#781B17"],
            week_on=["#FFFFFF", "#402B04", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFF8F2", streak_mid="#F2B866", streak_hi="#8C221D",
            bar="#DE9E2C", donut_rest="#F5E4DA",
            chart_title="MANEKI NEKO FORTUNE • NHỊP VẪY LỘC MAY MẮN MỖI NGÀY",
            num_stages=6,
            stage_names=["Chuông Vàng", "Đệm Đỏ May", "Mèo Ngồi Ngoan", "Mèo Vẫy Gọi Lộc", "Ôm Đồng Vàng", "Phú Quý 100%"],
        ),
        tracker_name="🐱 Maneki Neko",
        habits=[
            Habit("Mỉm cười đón ngày mới & dọn bàn hút lộc", goal=30, p=0.92),
            Habit("Uống đủ 2L nước giữ tinh thần minh mẫn", goal=30, p=0.92),
            Habit("Chủ động hoàn thành 3 việc quan trọng", goal=28, p=0.90),
            Habit("Theo dõi chi tiêu & quỹ tiết kiệm ngày", goal=28, p=0.89),
            Habit("Tập thể dục / đi bộ 25 phút khỏe khoắn", goal=26, p=0.86),
            Habit("Học hỏi 1 kỹ năng mới sinh giá trị 20p", goal=26, p=0.86),
            Habit("Ghi lại 1 điều may mắn & biết ơn hôm nay", goal=28, p=0.89),
            Habit("Ngủ sớm đầy giấc trước 23h00", goal=28, p=0.87),
        ],
        seed=910, label_tag="MANEKI NEKO FORTUNE", garden_label="LUCKY NEKO",
        grown_label="🐱 LUCKY NEKO\nDAYS (≥75%):",
        tracker_capture_range="A1:AN44",
        addon_fn=_addon_holiday_weekly,
    ),
    TemplateDef(
        stem="92_Sakura_Blossom_New_Year", short_key="92_ny_sakura_blossom",
        theme=Theme(
            slug="ny_sakura_blossom", name="SAKURA BLOSSOM NEW YEAR", emoji="🌸",
            tagline_vi="Từ bông hoa đào đầu xuân, khóm hoa rực hồng, cành chớm nở, cơn mưa cánh hoa đến vườn anh đào nở rộ 100%!",
            page="#FFF6F9", card="#FFFFFF", ink="#542236", muted="#996B7D", line="#F2D8E2",
            primary="#CC4E7A", primary_dark="#9C3157", on_primary="#FFFFFF", soft="#FDEBF2",
            chart_fill="#F5A9C3", chart_line="#CC4E7A", chart_kind="area",
            week_head=["#CC4E7A", "#E685A6", "#B8406A", "#F09BB8", "#A3355C"],
            week_tint=["#FFF3F7", "#FFF6F9", "#FEF1F6", "#FFF7FA", "#FCEEF3"],
            week_check=["#9C3157", "#B5486E", "#8A2649", "#BD5378", "#7A1F3F"],
            week_on=["#FFFFFF", "#4D172B", "#FFFFFF", "#4D172B", "#FFFFFF"],
            streak_lo="#FFF6F9", streak_mid="#F5A9C3", streak_hi="#9C3157",
            bar="#E685A6", donut_rest="#F5DFE8",
            chart_title="SAKURA BLOSSOM NEW YEAR • SẮC XUÂN TỎA NỞ MỖI NGÀY",
            num_stages=6,
            stage_names=["Bông Hoa Đầu", "Khóm Hoa Xuân", "Cành Chớm Nở", "Mưa Hoa Bay", "Cây Hoa Nở Rộ", "Vườn Xuân 100%"],
        ),
        tracker_name="🌸 Sakura New Year",
        habits=[
            Habit("Thức dậy dịu dàng & chăm sóc da sáng", goal=30, p=0.93),
            Habit("Uống đủ 2L nước giữ làn da tươi tắn", goal=30, p=0.92),
            Habit("Tập Yoga / pilates / đi bộ 25 phút", goal=26, p=0.86),
            Habit("Hoàn thành 3 việc quan trọng trong ngày", goal=28, p=0.89),
            Habit("Đọc sách / viết nhật ký phát triển 20p", goal=26, p=0.87),
            Habit("Ăn nhiều rau quả tươi, hạn chế đồ ngọt", goal=26, p=0.85),
            Habit("Dành 15 phút thư giãn không điện thoại", goal=28, p=0.88),
            Habit("Skincare tối & ngủ sớm trước 23h00", goal=28, p=0.88),
        ],
        seed=920, label_tag="SAKURA NEW YEAR", garden_label="SPRING SAKURA",
        grown_label="🌸 SAKURA BLOOM\nDAYS (≥75%):",
        tracker_capture_range="A1:AN44",
        addon_fn=_addon_holiday_minimal,
    ),
    TemplateDef(
        stem="93_Daruma_Wish_Goal", short_key="93_ny_daruma_wish",
        theme=Theme(
            slug="ny_daruma_wish", name="DARUMA WISH GOAL", emoji="🏮",
            tagline_vi="Từ bùa cầu may đầu năm, đặt ước nguyện cùng Daruma trắng/đỏ/vàng kiên định đến chinh phục ước nguyện 100%!",
            page="#FEF6F4", card="#FFFFFF", ink="#4A1A1A", muted="#8E6262", line="#EED5D2",
            primary="#B22222", primary_dark="#821414", on_primary="#FFFFFF", soft="#FCE8E6",
            chart_fill="#E38B7E", chart_line="#B22222", chart_kind="column",
            week_head=["#B22222", "#333333", "#C73838", "#D49B2A", "#911818"],
            week_tint=["#FDF2F1", "#F5F5F5", "#FDF3F2", "#FEF9EC", "#FBEFEE"],
            week_check=["#821414", "#242424", "#992121", "#96680B", "#6B0F0F"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#3D2904", "#FFFFFF"],
            streak_lo="#FEF6F4", streak_mid="#E38B7E", streak_hi="#821414",
            bar="#D49B2A", donut_rest="#F2DCD9",
            chart_title="DARUMA WISH GOAL • Ý CHÍ CHINH PHỤC MỤC TIÊU MỖI NGÀY",
            num_stages=6,
            stage_names=["Bùa Cầu May", "Daruma Khởi Đầu", "Đặt Mục Tiêu", "Daruma Vàng", "Tỏa Sáng Đạt", "Ước Nguyện 100%"],
        ),
        tracker_name="🏮 Daruma Wish",
        habits=[
            Habit("Xem lại mục tiêu trọng tâm năm mỗi sáng", goal=30, p=0.93),
            Habit("Thực hiện 60 phút Deep Work tập trung cao", goal=28, p=0.90),
            Habit("Rèn luyện thể lực / chạy bộ 30 phút", goal=26, p=0.86),
            Habit("Uống đủ 2L nước & ăn uống kỷ luật", goal=30, p=0.92),
            Habit("Học ngoại ngữ / chuyên môn 30 phút", goal=28, p=0.88),
            Habit("Đọc 20 trang sách mở rộng tư duy", goal=26, p=0.86),
            Habit("Đánh giá 1 bài học cải tiến cuối ngày", goal=28, p=0.89),
            Habit("Ngủ đúng giờ trước 23h giữ phong độ", goal=28, p=0.88),
        ],
        seed=930, label_tag="DARUMA WISH GOAL", garden_label="DARUMA SHRINE",
        grown_label="🎯 DARUMA GOAL\nDAYS (≥75%):",
        tracker_capture_range="A1:AN44",
        addon_fn=_addon_holiday_weekly,
    ),
    TemplateDef(
        stem="94_Cozy_Tea_New_Year_Mochi", short_key="94_ny_tea_mochi",
        theme=Theme(
            slug="ny_tea_mochi", name="COZY TEA & NEW YEAR MOCHI", emoji="🍵",
            tagline_vi="Từ ấm trà đầu năm, chén trà xanh ấm, bánh mochi trắng đến tháp bánh Kagami Mochi 3 tầng quýt vàng an yên 100%!",
            page="#F6FAF4", card="#FFFFFF", ink="#263B25", muted="#6E856C", line="#D9E6D6",
            primary="#487A44", primary_dark="#31592E", on_primary="#FFFFFF", soft="#EAF4E8",
            chart_fill="#9EC799", chart_line="#487A44", chart_kind="area",
            week_head=["#487A44", "#D9822B", "#5C8F57", "#B8503D", "#396636"],
            week_tint=["#F3F9F2", "#FEF7EE", "#F4FAF3", "#FDF3F1", "#EFF7EE"],
            week_check=["#31592E", "#9E560E", "#3F6E3B", "#8A3222", "#264723"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#F6FAF4", streak_mid="#9EC799", streak_hi="#31592E",
            bar="#D9822B", donut_rest="#E0ECE0",
            chart_title="COZY TEA & MOCHI • NHỊP TRÀ ĐẠO AN YÊN ĐẦU NĂM",
            num_stages=6,
            stage_names=["Ấm Trà Đầu Năm", "Chén Trà Nóng", "Bộ Trà Đón Xuân", "Bánh Mochi", "Kagami 2 Tầng", "Kagami 3 Tầng"],
        ),
        tracker_name="🍵 Tea & Mochi",
        habits=[
            Habit("Thức dậy nhẹ nhàng & uống trà xanh ấm", goal=30, p=0.92),
            Habit("Thiền / hít thở chánh niệm 10 phút", goal=28, p=0.89),
            Habit("Ăn uống thanh đạm, đủ rau xanh tươi", goal=28, p=0.88),
            Habit("Uống đủ 2L nước lọc tinh khiết mỗi ngày", goal=30, p=0.92),
            Habit("Hoàn thành công việc trong tâm thế bình an", goal=28, p=0.89),
            Habit("Đi bộ thư giãn / giãn cơ 20 phút", goal=26, p=0.86),
            Habit("Đọc 15 trang sách giấy & viết 3 dòng biết ơn", goal=26, p=0.87),
            Habit("Đi ngủ sớm an lành trước 22h45", goal=28, p=0.88),
        ],
        seed=940, label_tag="COZY TEA & MOCHI", garden_label="ZEN TEA TABLE",
        grown_label="🍵 ZEN MOCHI\nDAYS (≥75%):",
        tracker_capture_range="A1:AN44",
        addon_fn=_addon_holiday_minimal,
    ),
    TemplateDef(
        stem="95_New_Year_Festival_Lantern", short_key="95_ny_festival_lantern",
        theme=Theme(
            slug="ny_festival_lantern", name="NEW YEAR FESTIVAL LANTERN", emoji="🏮",
            tagline_vi="Từ đèn lồng trắng mở hội, thắp đèn lồng đỏ rực, quầy bánh lễ hội, pháo hoa bầu trời đến cổng Kadomatsu rực rỡ 100%!",
            page="#FFF7F2", card="#FFFFFF", ink="#4F1E1A", muted="#946762", line="#F0DAD2",
            primary="#BC342A", primary_dark="#8C2018", on_primary="#FFFFFF", soft="#FCECE6",
            chart_fill="#F09B65", chart_line="#BC342A", chart_kind="line", chart_markers=True,
            week_head=["#BC342A", "#2E754E", "#D44C42", "#D99A26", "#9E261E"],
            week_tint=["#FFF3F0", "#F1F9F4", "#FFF4F2", "#FEF9EB", "#FDF0ED"],
            week_check=["#8C2018", "#1D5436", "#A12E26", "#96670B", "#781812"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#3D2904", "#FFFFFF"],
            streak_lo="#FFF7F2", streak_mid="#F09B65", streak_hi="#8C2018",
            bar="#2E754E", donut_rest="#F5E2DA",
            chart_title="NEW YEAR FESTIVAL • KHÍ THẾ LỄ HỘI ĐÈN LỒNG MỖI NGÀY",
            num_stages=6,
            stage_names=["Đèn Lồng Trắng", "Thắp Đèn Đỏ", "Dãy Đèn Lễ Hội", "Quầy Bánh Ấm", "Pháo Hoa Rực", "Lễ Hội 100%"],
        ),
        tracker_name="🏮 NY Festival",
        habits=[
            Habit("Khởi đầu ngày mới đúng giờ & hứng khởi", goal=30, p=0.92),
            Habit("Uống đủ 2L nước giữ sức bền cả ngày", goal=30, p=0.92),
            Habit("Tập thể dục / đi bộ ngoài trời 25 phút", goal=26, p=0.86),
            Habit("Hoàn thành 3 ưu tiên quan trọng nhất ngày", goal=28, p=0.90),
            Habit("Đọc sách / trau dồi chuyên môn 20 phút", goal=26, p=0.86),
            Habit("Kết nối vui vẻ với gia đình / bạn bè", goal=26, p=0.87),
            Habit("Ghi lại 1 khoảnh khắc đáng nhớ hôm nay", goal=28, p=0.89),
            Habit("Nghỉ ngơi đủ giấc 8 tiếng trước 23h00", goal=28, p=0.88),
        ],
        seed=950, label_tag="NEW YEAR FESTIVAL", garden_label="LANTERN STREET",
        grown_label="🏮 FESTIVAL\nDAYS (≥75%):",
        tracker_capture_range="A1:AN44",
        addon_fn=_addon_holiday_weekly,
    ),
    # === BONUS #101: Shota Sassy Meme Cat (101st Milestone Bonus!) ===
    TemplateDef(
        stem="101_Shota_Sassy_Meme_Cat", short_key="101_shota_cat",
        theme=Theme(
            slug="shota_sassy_cat", name="SHOTA SASSY MEME CAT", emoji="🐱",
            tagline_vi="Shota Mèo Cợt Nhả — Từ ánh mắt phán xét 0% đến cú bùng nổ 100% Pure Chaos sĩ tới nóc!",
            page="#F3F4F6", card="#FFFFFF", ink="#1F2937", muted="#6B7280", line="#D1D5DB",
            primary="#1F2937", primary_dark="#111827", on_primary="#FFFFFF", soft="#F3F4F6",
            chart_fill="#FDE68A", chart_line="#E11D48", chart_kind="column",
            week_head=["#1F2937", "#E11D48", "#D97706", "#374151", "#BE123C"],
            week_tint=["#F3F4F6", "#FFF1F2", "#FFFBEB", "#F3F4F6", "#FFF1F2"],
            week_check=["#1F2937", "#E11D48", "#B45309", "#111827", "#9F1239"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#F3F4F6", streak_mid="#FCD34D", streak_hi="#E11D48",
            bar="#E11D48", donut_rest="#E5E7EB",
            hero_header_bg="#1F2937", hero_header_fg="#F59E0B",
            chart_title="SHOTA SASSY METER • NHỊP ĐỘ CHĂM CHỈ KHÔNG CÒN LƯỜI",
            num_stages=6,
            stage_names=[
                "S0: Deadpan", "S1: Nheo Mắt", "S2: Cười Nhếch",
                "S3: Thè Lưỡi Nhẹ", "S4: Sốc Lè Lưỡi", "S5: Sĩ Tới Nóc!",
            ],
        ),
        tracker_name="🐱 Shota Mèo Cợt Nhả",
        habits=[
            Habit("Uống đủ 2L nước lọc, bớt trà sữa lại", goal=30, p=0.92),
            Habit("Vận động 25 phút cho đỡ đau lưng", goal=26, p=0.86),
            Habit("Đọc sách 15p (lướt Threads không tính)", goal=26, p=0.85),
            Habit("Làm xong việc chính, cấm mở 20 tab", goal=28, p=0.89),
            Habit("Ăn cơm đàng hoàng, bớt ăn mì gói đêm", goal=28, p=0.87),
            Habit("Học ngoại ngữ / kỹ năng mới 20 phút", goal=26, p=0.85),
            Habit("Ghi chi tiêu (bớt chốt đơn 2h sáng)", goal=28, p=0.88),
            Habit("Ngủ trước 23h30, cấm lướt Threads đêm", goal=28, p=0.86),
        ],
        seed=1010, label_tag="SHOTA MEME CAT", garden_label="SHOTA MOOD METER",
        grown_label="🐱 NGÀY MÈO SỐC\nNẶNG (≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_shota_sassy_cat,
    ),
    # === GRAND FINALE v5.0 (#102–#110): 9 Unique Chiikawa Worlds (Total 110 Templates!) ===
    TemplateDef(
        stem="102_Chiikawa_Cloud_Dreamland", short_key="102_chii_cloud",
        theme=Theme(
            slug="chii_cloud_dreamland", name="CHIIKAWA CLOUD DREAMLAND", emoji="☁️",
            tagline_vi="Xứ sở mây hồng bồng bềnh của Chiikawa — dịu dàng pastel, bong bóng mây bay lên & kỷ luật êm ái mỗi ngày!",
            page="#F8FAFC", card="#FFFFFF", ink="#475569", muted="#94A3B8", line="#DBEAFE",
            primary="#7DD3FC", primary_dark="#0369A1", on_primary="#0F172A", soft="#F0F9FF",
            chart_fill="#FBCFE8", chart_line="#38BDF8", chart_kind="area",
            week_head=["#7DD3FC", "#F9A8D4", "#93C5FD", "#FBCFE8", "#67E8F9"],
            week_tint=["#F0F9FF", "#FDF2F8", "#EFF6FF", "#FDF2F8", "#ECFEFF"],
            week_check=["#0284C7", "#DB2777", "#2563EB", "#BE185D", "#0891B2"],
            week_on=["#0F172A", "#4A044E", "#1E3A8A", "#4A044E", "#164E63"],
            streak_lo="#F8FAFC", streak_mid="#BAE6FD", streak_hi="#0284C7",
            bar="#F472B6", donut_rest="#E0F2FE",
            chart_title="CLOUD DREAMLAND • NHỊP BỒNG BỀNH BONG BÓNG MÂY",
            num_stages=6,
            stage_names=["Mây Mờ Ngái Ngủ", "Thả Bong Bóng Nhỏ", "Ngồi Trên Đám Mây", "Cười Tít Mắt Hồng", "Bay Giữa Cầu Vồng", "Thiên Đường Mây 100%!"],
        ),
        tracker_name="☁️ Chiikawa Cloud",
        habits=[
            Habit("Thức dậy nhẹ nhàng & uống ly nước ấm", goal=30, p=0.92),
            Habit("Dưỡng da sáng tối kiểu mây mềm mịn", goal=30, p=0.93),
            Habit("Đi bộ thư giãn hít thở khí trời 20p", goal=26, p=0.86),
            Habit("Hoàn thành 3 việc quan trọng nhất ngày", goal=28, p=0.89),
            Habit("Uống đủ 2L nước & ăn trái cây tươi", goal=30, p=0.91),
            Habit("Đọc sách / nghe nhạc chill 15 phút", goal=26, p=0.85),
            Habit("Viết 3 điều dịu dàng đáng biết ơn", goal=28, p=0.88),
            Habit("Tắt đèn ngủ sớm êm ái trước 23h00", goal=28, p=0.87),
        ],
        seed=1020, label_tag="CLOUD DREAMLAND", garden_label="CLOUD SKY GARDEN",
        grown_label="☁️ NGÀY MÂY HỒNG\n(≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_chiikawa_finale,
    ),
    TemplateDef(
        stem="103_Hachiware_Starry_Midnight", short_key="103_hachi_midnight",
        theme=Theme(
            slug="hachi_starry_midnight", name="HACHIWARE STARRY MIDNIGHT", emoji="🌌",
            tagline_vi="Dark Mode Aesthetic độc bản! Hachiware gảy đàn dưới mưa sao băng 45° & bầu trời đêm sâu huyền ảo!",
            page="#0F172A", card="#1E293B", ink="#F8FAFC", muted="#CBD5E1", line="#334155",
            primary="#263449", primary_dark="#FACC15", on_primary="#F8FAFC", soft="#263449",
            chart_fill="#38BDF8", chart_line="#FACC15", chart_kind="line", chart_markers=True,
            week_head=["#1D4ED8", "#0369A1", "#4338CA", "#0F766E", "#6D28D9"],
            week_tint=["#1E293B", "#172554", "#1E1B4B", "#132A2E", "#2E1065"],
            week_check=["#FACC15", "#38BDF8", "#FDE047", "#34D399", "#F472B6"],
            week_on=["#F8FAFC", "#F8FAFC", "#F8FAFC", "#F8FAFC", "#F8FAFC"],
            streak_lo="#1E293B", streak_mid="#0284C7", streak_hi="#FACC15",
            bar="#38BDF8", donut_rest="#334155",
            check_fill_override="#1E3A5F",
            hero_header_bg="#1D4ED8", hero_header_fg="#FACC15",
            warn_fill="#263449", warn_line="#FACC15",
            chart_title="STARRY MIDNIGHT • QUỸ ĐẠO ÁNH SAO ĐÊM HACHIWARE",
            num_stages=6,
            stage_names=["Đêm Tĩnh Lặng", "Cầm Đàn Lên Dây", "Gảy Nốt Nhạc Sao", "Ngắm Trăng Ngân Hà", "Mưa Sao Băng 45°", "Chòm Sao 100%!"],
        ),
        tracker_name="🌌 Hachiware Night",
        habits=[
            Habit("Khởi động sáng tỉnh táo & lập checklist", goal=30, p=0.91),
            Habit("Deep Work tập trung cao độ 60 phút", goal=28, p=0.89),
            Habit("Tự học ngoại ngữ / kỹ năng mới 30 phút", goal=26, p=0.86),
            Habit("Uống đủ 2L nước & ăn uống khoa học", goal=30, p=0.92),
            Habit("Vận động / giãn cơ buổi chiều 25 phút", goal=26, p=0.85),
            Habit("Đọc sách / ghi chép kiến thức 20 phút", goal=28, p=0.87),
            Habit("Nghe nhạc chill / tắt thông báo sau 22h", goal=28, p=0.88),
            Habit("Ngủ đủ giấc sâu trước 23h30 mỗi đêm", goal=28, p=0.86),
        ],
        seed=1030, label_tag="STARRY MIDNIGHT", garden_label="MIDNIGHT SKY",
        grown_label="🌠 ĐÊM SAO BĂNG\n(≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_chiikawa_finale,
    ),
    TemplateDef(
        stem="104_Usagi_Yaha_PopArt_Arcade", short_key="104_usagi_popart",
        theme=Theme(
            slug="usagi_yaha_popart", name="USAGI YAHA POP-ART ARCADE", emoji="💥",
            tagline_vi="Năng lượng truyện tranh Pop-Art rực rỡ cùng Usagi siêu quậy — bấm nút phá đảo điểm cao YAHA!!",
            page="#FEFCE8", card="#FFFFFF", ink="#451A03", muted="#92400E", line="#FDBA74",
            primary="#EA580C", primary_dark="#9A3412", on_primary="#FFFFFF", soft="#FEF08A",
            chart_fill="#FDBA74", chart_line="#E11D48", chart_kind="column",
            week_head=["#EA580C", "#E11D48", "#CA8A04", "#F97316", "#BE123C"],
            week_tint=["#FFF7ED", "#FFF1F2", "#FEFCE8", "#FFEDD5", "#FFE4E6"],
            week_check=["#C2410C", "#BE123C", "#A16207", "#EA580C", "#9F1239"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FEFCE8", streak_mid="#FB923C", streak_hi="#E11D48",
            bar="#E11D48", donut_rest="#FDE68A",
            hero_header_bg="#451A03", hero_header_fg="#FEF08A",
            chart_title="YAHA! ARCADE SCORE • NĂNG LƯỢNG PHÁ ĐẢO MỖI NGÀY",
            num_stages=6,
            stage_names=["Nạp Pin Pudding", "Nhảy Lò Cò YAHA", "Cầm Gậy Phép Bứt Tốc", "Combo Sao Vàng", "Bùng Nổ Pop-Art", "HIGH SCORE 100%!"],
        ),
        tracker_name="💥 Usagi Pop-Art",
        habits=[
            Habit("Bật dậy đúng giờ không bấm báo thức lại", goal=28, p=0.90),
            Habit("Tập cardio / vận động đốt calo 30 phút", goal=26, p=0.86),
            Habit("Chốt xong task khó nhất trước 11h trưa", goal=28, p=0.89),
            Habit("Uống đủ 2.5L nước lọc nạp năng lượng", goal=30, p=0.92),
            Habit("Luyện kỹ năng sáng tạo / nói chuyện 25p", goal=26, p=0.86),
            Habit("Ăn đủ chất, thưởng pudding đúng bữa", goal=28, p=0.88),
            Habit("Dọn bàn làm việc gọn gàng 10 phút", goal=28, p=0.87),
            Habit("Nghỉ ngơi đúng giờ giữ pin cho ngày mai", goal=28, p=0.86),
        ],
        seed=1040, label_tag="YAHA POP-ART", garden_label="ARCADE COMBO",
        grown_label="💥 NGÀY PHÁ ĐẢO\n(≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_chiikawa_finale,
    ),
    TemplateDef(
        stem="105_Momonga_Velvet_Berry_Y2K", short_key="105_momo_y2k",
        theme=Theme(
            slug="momo_velvet_y2k", name="MOMONGA VELVET BERRY Y2K", emoji="💜",
            tagline_vi="Dreamy Y2K Glossy cực cuốn! Tím oải hương, hồng berry, sao pha lê 4 cánh & xoắn ốc lung linh cùng Momonga!",
            page="#F5F3FF", card="#FFFFFF", ink="#3B0764", muted="#7E22CE", line="#DDD6FE",
            primary="#5B21B6", primary_dark="#4C1D95", on_primary="#FFFFFF", soft="#EDE9FE",
            chart_fill="#F9A8D4", chart_line="#7C3AED", chart_kind="area",
            week_head=["#5B21B6", "#DB2777", "#7C3AED", "#EC4899", "#6D28D9"],
            week_tint=["#F5F3FF", "#FDF2F8", "#FAF5FF", "#FCE7F3", "#EDE9FE"],
            week_check=["#5B21B6", "#BE185D", "#6D28D9", "#DB2777", "#4C1D95"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#F5F3FF", streak_mid="#F472B6", streak_hi="#5B21B6",
            bar="#F472B6", donut_rest="#E9D5FF",
            hero_header_bg="#5B21B6", hero_header_fg="#FBCFE8",
            chart_title="VELVET BERRY Y2K • SÓNG LẤP LÁNH SAO PHA LÊ",
            num_stages=6,
            stage_names=["Nằm Mơ Màng", "Bật Mode Xinh Xắn", "Bay Lượn Oải Hương", "Ôm Hoa Tỏa Sáng", "Hào Quang Pha Lê", "Y2K ICON 100%!"],
        ),
        tracker_name="💜 Momonga Y2K",
        habits=[
            Habit("Skincare bóng khỏe & chống nắng đầy đủ", goal=30, p=0.93),
            Habit("Uống nước & ăn trái cây berry đẹp da", goal=30, p=0.91),
            Habit("Học / làm việc tập trung 60 phút không sao nhãng", goal=28, p=0.89),
            Habit("Tập pilates / yoga giữ dáng 25 phút", goal=26, p=0.86),
            Habit("Cập nhật sổ kế hoạch & chi tiêu cá nhân", goal=28, p=0.88),
            Habit("Học thêm từ vựng / nghe podcast 20 phút", goal=26, p=0.85),
            Habit("Chăm sóc tóc & không gian phòng xinh xắn", goal=28, p=0.88),
            Habit("Ngủ đẹp giấc trước 23h00 để mai rạng rỡ", goal=28, p=0.87),
        ],
        seed=1050, label_tag="VELVET BERRY Y2K", garden_label="Y2K STARLIGHT",
        grown_label="💜 NGÀY TỎA SÁNG\n(≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_chiikawa_finale,
    ),
    TemplateDef(
        stem="106_Kurimanju_Golden_Sunset", short_key="106_kuri_sunset",
        theme=Theme(
            slug="kuri_golden_sunset", name="KURIMANJU GOLDEN SUNSET", emoji="🍁",
            tagline_vi="Hoàng hôn mùa thu hổ phách ấm áp — thong dong thưởng trà, đèn lồng đung đưa & kỷ luật bền bỉ cùng Kurimanju!",
            page="#FFFBEB", card="#FFFFFF", ink="#451A03", muted="#92400E", line="#FDE68A",
            primary="#D97706", primary_dark="#92400E", on_primary="#FFFFFF", soft="#FEF3C7",
            chart_fill="#FCD34D", chart_line="#EA580C", chart_kind="area",
            week_head=["#D97706", "#EA580C", "#B45309", "#C2410C", "#92400E"],
            week_tint=["#FFFBEB", "#FFF7ED", "#FEF3C7", "#FFEDD5", "#FEF9C3"],
            week_check=["#B45309", "#C2410C", "#92400E", "#EA580C", "#78350F"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFFBEB", streak_mid="#FBBF24", streak_hi="#C2410C",
            bar="#EA580C", donut_rest="#FDE68A",
            hero_header_bg="#451A03", hero_header_fg="#FCD34D",
            chart_title="GOLDEN SUNSET • NHỊP CHIỀU THU THONG DONG",
            num_stages=6,
            stage_names=["Nắng Chiều Nhẹ", "Pha Ấm Trà Thu", "Thưởng Vị Haaah~", "Đèn Lồng Hoàng Hôn", "Lá Phong Rực Vàng", "HAAAH~ 100%!"],
        ),
        tracker_name="🍁 Kurimanju Sunset",
        habits=[
            Habit("Khởi đầu sáng chậm rãi & pha tách trà ấm", goal=30, p=0.92),
            Habit("Xử lý trọn vẹn 3 đầu việc chính trong ngày", goal=28, p=0.90),
            Habit("Ăn trưa ngon miệng, không bỏ bữa vội vàng", goal=30, p=0.91),
            Habit("Đi bộ ngắm chiều thu thư giãn 20 phút", goal=26, p=0.86),
            Habit("Đọc sách / báo chuyên ngành 20 phút", goal=26, p=0.86),
            Habit("Ghi chép thu chi & tiết kiệm đều đặn", goal=28, p=0.88),
            Habit("Nấu bữa tối ấm cúng & dọn bếp sạch sẽ", goal=28, p=0.87),
            Habit("Thả lỏng tâm trí & ngủ sâu trước 23h00", goal=28, p=0.88),
        ],
        seed=1060, label_tag="GOLDEN SUNSET", garden_label="AUTUMN LANTERNS",
        grown_label="🍁 CHIỀU HOÀNG HÔN\n(≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_chiikawa_finale,
    ),
    TemplateDef(
        stem="107_Rakko_Royal_Chronicle", short_key="107_rakko_royal",
        theme=Theme(
            slug="rakko_royal_chronicle", name="RAKKO ROYAL CHRONICLE", emoji="⚔️",
            tagline_vi="Biên niên sử Hiệp sĩ Hạng Nhất phong cách sách cổ tích giấy da cổ — kỷ luật thép & đường kiếm ánh vàng!",
            page="#FAF6ED", card="#FFFFFF", ink="#292524", muted="#78716C", line="#E7DFCE",
            primary="#065F46", primary_dark="#064E3B", on_primary="#FFFFFF", soft="#ECFDF5",
            chart_fill="#A7F3D0", chart_line="#B45309", chart_kind="column",
            week_head=["#065F46", "#B45309", "#047857", "#92400E", "#064E3B"],
            week_tint=["#ECFDF5", "#FFFBEB", "#F0FDF4", "#FEF3C7", "#ECFDF5"],
            week_check=["#065F46", "#B45309", "#047857", "#92400E", "#064E3B"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FAF6ED", streak_mid="#F59E0B", streak_hi="#065F46",
            bar="#B45309", donut_rest="#D1FAE5",
            hero_header_bg="#064E3B", hero_header_fg="#FDE68A",
            chart_title="ROYAL CHRONICLE • CHỈ SỐ CHIẾN CÔNG HIỆP SĨ",
            num_stages=6,
            stage_names=["Tập Sự Cầm Kiếm", "Rèn Ý Chí Thép", "Tuần Tra Bình Minh", "Đường Kiếm Vàng", "Huân Chương Hoàng Gia", "HIỆP SĨ #1 100%!"],
        ),
        tracker_name="⚔️ Rakko Royal",
        habits=[
            Habit("Thức dậy sớm đúng giờ chuẩn kỷ luật thép", goal=28, p=0.90),
            Habit("Rèn luyện thể lực / gym / chạy bộ 30p", goal=26, p=0.87),
            Habit("Hoàn thành nhiệm vụ quan trọng nhất (MIT)", goal=28, p=0.91),
            Habit("Học chuyên môn / đọc sách rèn trí 30 phút", goal=28, p=0.88),
            Habit("Uống đủ 2L nước & ăn uống lành mạnh", goal=30, p=0.92),
            Habit("Kiểm soát ngân sách & mục tiêu tài chính", goal=28, p=0.87),
            Habit("Tổng kết chiến công & lên lịch ngày mai", goal=28, p=0.89),
            Habit("Nghỉ ngơi hồi phục sức lực trước 23h00", goal=28, p=0.87),
        ],
        seed=1070, label_tag="ROYAL CHRONICLE", garden_label="KNIGHT MEDALS",
        grown_label="⚔️ NGÀY CHIẾN THẮNG\n(≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_chiikawa_finale,
    ),
    TemplateDef(
        stem="108_Shisa_Okinawa_Beach", short_key="108_shisa_beach",
        theme=Theme(
            slug="shisa_okinawa_beach", name="SHISA OKINAWA BEACH", emoji="🌺",
            tagline_vi="Biển xanh ngọc Okinawa & năng lượng nhiệt đới rạng rỡ — sóng vỗ pastel, hoa dâm bụt & nụ cười tích cực của Shisa!",
            page="#F5FDFC", card="#FFFFFF", ink="#134E4A", muted="#0F766E", line="#99F6E4",
            primary="#0D9488", primary_dark="#0F766E", on_primary="#FFFFFF", soft="#CCFBF1",
            chart_fill="#99F6E4", chart_line="#FB7185", chart_kind="area",
            week_head=["#0D9488", "#FB7185", "#14B8A6", "#F43F5E", "#0F766E"],
            week_tint=["#F0FDFA", "#FFF1F2", "#CCFBF1", "#FFE4E6", "#F0FDFA"],
            week_check=["#0F766E", "#E11D48", "#0D9488", "#BE123C", "#115E59"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#F5FDFC", streak_mid="#5EEAD4", streak_hi="#0F766E",
            bar="#FB7185", donut_rest="#CCFBF1",
            hero_header_bg="#0F766E", hero_header_fg="#FFFDF7",
            chart_title="OKINAWA BEACH • NHỊP SÓNG BIỂN NGỌC TÍCH CỰC",
            num_stages=6,
            stage_names=["Gió Biển Sáng", "Cười Tươi Chào Ngày", "Vẫy Sóng Xanh Ngọc", "Đeo Hoa Dâm Bụt", "Nắng Hè Rạng Rỡ", "OKINAWA 100%!"],
        ),
        tracker_name="🌺 Shisa Beach",
        habits=[
            Habit("Mỉm cười buổi sáng & uống 1 ly nước chanh", goal=30, p=0.92),
            Habit("Uống đủ 2.5L nước mát suốt cả ngày", goal=30, p=0.93),
            Habit("Vận động ngoài trời / đi bộ đón nắng 25p", goal=26, p=0.86),
            Habit("Chủ động học hỏi & hoàn thành tốt công việc", goal=28, p=0.90),
            Habit("Ăn nhiều rau xanh & trái cây nhiệt đới", goal=28, p=0.88),
            Habit("Nhắn hỏi thăm / lan tỏa năng lượng tích cực", goal=26, p=0.86),
            Habit("Ghi lại 1 niềm vui nhỏ đáng nhớ hôm nay", goal=28, p=0.89),
            Habit("Thư giãn & ngủ ngon đủ giấc trước 23h", goal=28, p=0.87),
        ],
        seed=1080, label_tag="OKINAWA BEACH", garden_label="TROPICAL WAVES",
        grown_label="🌺 NGÀY NẮNG ĐẸP\n(≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_chiikawa_finale,
    ),
    TemplateDef(
        stem="109_Kani_Vintage_Manga_Studio", short_key="109_kani_manga",
        theme=Theme(
            slug="kani_vintage_manga", name="KANI VINTAGE MANGA STUDIO", emoji="📖",
            tagline_vi="Nghệ thuật trang truyện tranh Nhật Bản: giấy trắng manga, halftone mực đen sắc nét & điểm nhấn nơ hồng kẹp tóc Kani-chan!",
            page="#FAFAFA", card="#FFFFFF", ink="#18181B", muted="#52525B", line="#D4D4D8",
            primary="#18181B", primary_dark="#18181B", on_primary="#FFFFFF", soft="#F4F4F5",
            chart_fill="#FDA4AF", chart_line="#18181B", chart_kind="column",
            week_head=["#18181B", "#FB7185", "#27272A", "#F43F5E", "#3F3F46"],
            week_tint=["#F4F4F5", "#FFF1F2", "#F4F4F5", "#FFE4E6", "#F4F4F5"],
            week_check=["#18181B", "#E11D48", "#27272A", "#BE123C", "#18181B"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FAFAFA", streak_mid="#FDA4AF", streak_hi="#18181B",
            bar="#FB7185", donut_rest="#E4E4E7",
            hero_header_bg="#18181B", hero_header_fg="#FDA4AF",
            chart_title="MANGA STUDIO • TIẾN ĐỘ BẢN THẢO TRUYỆN TRANH",
            num_stages=6,
            stage_names=["Mở Trang Trắng", "Phác Thảo Bút Chì", "Đi Nét Mực Đậm", "Gắn Kẹp Nơ Hồng", "Đổ Bóng Halftone", "COMPLETE! 100%"],
        ),
        tracker_name="📖 Kani Manga",
        habits=[
            Habit("Sắp xếp góc bàn học / làm việc tối giản", goal=28, p=0.90),
            Habit("Đọc sách / truyện / tài liệu mới 25 phút", goal=28, p=0.89),
            Habit("Viết nhật ký / phác thảo ý tưởng sáng tạo", goal=26, p=0.86),
            Habit("Tập trung sâu 50 phút hoàn thành deadline", goal=28, p=0.90),
            Habit("Uống đủ 2L nước & nghỉ mắt mỗi 45 phút", goal=30, p=0.92),
            Habit("Vận động nhẹ giãn cổ vai gáy 15 phút", goal=26, p=0.85),
            Habit("Kiểm tra tiến độ & đóng dấu hoàn thành", goal=28, p=0.88),
            Habit("Tắt màn hình sớm & ngủ đúng giờ 23h", goal=28, p=0.87),
        ],
        seed=1090, label_tag="MANGA STUDIO", garden_label="MANGA CHAPTERS",
        grown_label="🎀 CHƯƠNG HOÀN TẤT\n(≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_chiikawa_finale,
    ),
    TemplateDef(
        stem="110_Chiikawa_AllStars_Grand_Finale", short_key="110_allstars_finale",
        theme=Theme(
            slug="chii_allstars_finale", name="CHIIKAWA ALL-STARS GRAND FINALE", emoji="🎆",
            tagline_vi="MẪU TRÙM CUỐI MỐC 110 TEMPLATE! Biệt đội Chiikawa hội tụ Holographic Carnival — Spotlight, Pháo hoa 3 đợt & Vũ điệu ăn mừng!",
            page="#FEFCFF", card="#FFFFFF", ink="#3B0764", muted="#7E22CE", line="#F3E8FF",
            primary="#A855F7", primary_dark="#7E22CE", on_primary="#FFFFFF", soft="#FAF5FF",
            chart_fill="#FBCFE8", chart_line="#A855F7", chart_kind="area",
            week_head=["#EC4899", "#38BDF8", "#F59E0B", "#A855F7", "#10B981"],
            week_tint=["#FDF2F8", "#F0F9FF", "#FFFBEB", "#FAF5FF", "#ECFDF5"],
            week_check=["#DB2777", "#0284C7", "#D97706", "#7C3AED", "#059669"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FEFCFF", streak_mid="#F9A8D4", streak_hi="#7E22CE",
            bar="#EC4899", donut_rest="#F3E8FF",
            hero_header_bg="#7E22CE", hero_header_fg="#FEF08A",
            chart_title="ALL-STARS GRAND FINALE 110 • ĐẠI TIỆC CẦU VỒNG",
            num_stages=6,
            stage_names=["Tập Hợp Biệt Đội", "Treo Cờ Carnival", "Bật Đèn Spotlight", "Nhảy Múa Sôi Động", "Pháo Hoa Rực Trời", "FINALE 110 — 100%!"],
        ),
        tracker_name="🎆 Chiikawa 110 Finale",
        habits=[
            Habit("Khởi động sáng tràn năng lượng & uống nước", goal=30, p=0.93),
            Habit("Hoàn thành 3 mục tiêu trọng tâm trong ngày", goal=28, p=0.91),
            Habit("Vận động / thể dục nâng cao sức khỏe 25p", goal=26, p=0.87),
            Habit("Học tập / đọc sách nâng cấp bản thân 25p", goal=28, p=0.89),
            Habit("Ăn uống cân bằng, đủ rau xanh & vitamin", goal=30, p=0.91),
            Habit("Quản lý tài chính & tiết kiệm có kỷ luật", goal=28, p=0.88),
            Habit("Lan tỏa niềm vui & viết 3 điều biết ơn", goal=28, p=0.89),
            Habit("Ngủ sớm chất lượng trước 23h00 mỗi đêm", goal=28, p=0.88),
        ],
        seed=1100, label_tag="GRAND FINALE 110", garden_label="CARNIVAL FINALE",
        grown_label="🎆 NGÀY LỄ HỘI\n(≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_chiikawa_finale,
    ),
    # =========================================================================
    #  BATCH 12 (v5.1 Final): 10 UNIQUE POKÉMON EVOLUTION TEMPLATES (#111 .. #120)
    #  Artwork: In-Progress Pokémon (inprogresspokemon.tumblr.com)
    # =========================================================================
    TemplateDef(
        stem="111_Pokemon_Pikachu_Electric_Pokedex", short_key="111_pkm_pikachu",
        theme=Theme(
            slug="pkm_pikachu", name="PIKACHU ELECTRIC POKÉDEX", emoji="⚡",
            tagline_vi="Phong cách máy Pokédex đỏ-vàng sét! Tiến hóa 6 cấp từ Trứng Pokémon → Pichu → Pikachu → Raichu + Thunderbolt Surge!",
            page="#FFFDF2", card="#FFFFFF", ink="#292524", muted="#78716C", line="#FDE68A",
            primary="#DC2626", primary_dark="#991B1B", on_primary="#FFFFFF", soft="#FEF9C3",
            chart_fill="#FDE047", chart_line="#DC2626", chart_kind="area",
            week_head=["#DC2626", "#D97706", "#B91C1C", "#CA8A04", "#991B1B"],
            week_tint=["#FEF2F2", "#FFFBEB", "#FEF2F2", "#FEFCE8", "#FFF7ED"],
            week_check=["#DC2626", "#D97706", "#B91C1C", "#CA8A04", "#991B1B"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFFBEB", streak_mid="#FACC15", streak_hi="#DC2626",
            bar="#EAB308", donut_rest="#FEF3C7",
            hero_header_bg="#DC2626", hero_header_fg="#FEF08A",
            chart_title="PIKACHU ELECTRIC POKÉDEX • CÔNG SUẤT NĂNG LƯỢNG",
            num_stages=6,
            stage_names=["Trứng Pokémon", "Pichu", "Pichu → Pikachu", "Pikachu", "Pikachu → Raichu", "Raichu MAX!"],
        ),
        tracker_name="⚡ Pikachu Pokédex",
        habits=[
            Habit("Thức dậy nhanh không bấm snooze 6h30", goal=28, p=0.90),
            Habit("Sạc năng lượng sáng: 500ml nước & vươn vai", goal=30, p=0.93),
            Habit("Sprint tập trung 45p tốc độ cao không điện thoại", goal=28, p=0.89),
            Habit("Học nhanh 1 kỹ năng / 20 từ vựng mỗi ngày", goal=26, p=0.86),
            Habit("Đi bộ nhanh / nhảy dây 20 phút nạp pin", goal=25, p=0.84),
            Habit("Dọn hộp thư & hoàn tất 3 việc ưu tiên nhất", goal=28, p=0.88),
            Habit("Giảm caffeine sau 15h & ăn tối gọn nhẹ", goal=26, p=0.83),
            Habit("Cắm sạc bản thân: ngủ đủ giấc trước 23h00", goal=28, p=0.87),
        ],
        seed=1110, label_tag="ELECTRIC POKÉDEX", garden_label="THUNDER LAB",
        grown_label="⚡ NGÀY ĐẦY ĐIỆN\n(≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_pokemon_final,
    ),
    TemplateDef(
        stem="112_Pokemon_Charmander_Volcano_Forge", short_key="112_pkm_charmander",
        theme=Theme(
            slug="pkm_charmander", name="CHARMANDER VOLCANO FORGE", emoji="🔥",
            tagline_vi="Lò rèn núi lửa rực cháy! Tiến hóa 6 cấp từ Trứng Pokémon → Charmander → Charmeleon → Charizard + Blaze Inferno Burst!",
            page="#FFF7ED", card="#FFFFFF", ink="#3B1A0D", muted="#9A5B3E", line="#FED7AA",
            primary="#EA580C", primary_dark="#9A3412", on_primary="#FFFFFF", soft="#FFEDD5",
            chart_fill="#FDBA74", chart_line="#B91C1C", chart_kind="column",
            week_head=["#EA580C", "#B91C1C", "#D97706", "#C2410C", "#991B1B"],
            week_tint=["#FFF7ED", "#FEF2F2", "#FFFBEB", "#FFEDD5", "#FEF2F2"],
            week_check=["#EA580C", "#B91C1C", "#D97706", "#C2410C", "#991B1B"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFF7ED", streak_mid="#FB923C", streak_hi="#B91C1C",
            bar="#EA580C", donut_rest="#FFEDD5",
            hero_header_bg="#B91C1C", hero_header_fg="#FEF3C7",
            chart_title="VOLCANO FORGE • CƯỜNG ĐỘ NGỌN LỬA KỶ LUẬT",
            num_stages=6,
            stage_names=["Trứng Pokémon", "Charmander", "Charmander → II", "Charmeleon", "Charmeleon → III", "Charizard MAX!"],
        ),
        tracker_name="🔥 Charmander Forge",
        habits=[
            Habit("Khởi động nóng người / cardio 25 phút", goal=26, p=0.87),
            Habit("Chinh phục việc khó nhất ngay đầu buổi sáng", goal=28, p=0.89),
            Habit("Tập trung sâu 2 phiên Pomodoro rực lửa", goal=28, p=0.88),
            Habit("Uống đủ 2.2L nước giữ bền bỉ cả ngày", goal=30, p=0.92),
            Habit("Rèn kỹ năng chuyên môn / dự án cá nhân 30p", goal=26, p=0.85),
            Habit("Ăn đủ đạm & hạn chế đồ ngọt công nghiệp", goal=25, p=0.83),
            Habit("Ghi lại 1 bài học chiến thắng cuối ngày", goal=28, p=0.88),
            Habit("Hạ nhiệt màn hình & ngủ trước 23h00", goal=27, p=0.85),
        ],
        seed=1120, label_tag="VOLCANO FORGE", garden_label="FLAME ARENA",
        grown_label="🔥 NGÀY RỰC LỬA\n(≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_pokemon_final,
    ),
    TemplateDef(
        stem="113_Pokemon_Bulbasaur_Botanical_Dex", short_key="113_pkm_bulbasaur",
        theme=Theme(
            slug="pkm_bulbasaur", name="BULBASAUR BOTANICAL DEX", emoji="🌿",
            tagline_vi="Nhật ký thực vật xanh ngọc & cánh hoa hồng! Tiến hóa 6 cấp Bulbasaur → Ivysaur → Venusaur + Solar Petal Storm!",
            page="#F3FAF5", card="#FFFFFF", ink="#143321", muted="#557A63", line="#BBF7D0",
            primary="#15803D", primary_dark="#166534", on_primary="#FFFFFF", soft="#DCFCE7",
            chart_fill="#86EFAC", chart_line="#EC4899", chart_kind="area",
            week_head=["#15803D", "#DB2777", "#059669", "#BE185D", "#166534"],
            week_tint=["#F0FDF4", "#FDF2F8", "#ECFDF5", "#FDF2F8", "#F0FDF4"],
            week_check=["#15803D", "#DB2777", "#059669", "#BE185D", "#166534"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#F0FDF4", streak_mid="#4ADE80", streak_hi="#15803D",
            bar="#16A34A", donut_rest="#DCFCE7",
            hero_header_bg="#15803D", hero_header_fg="#FCE7F3",
            chart_title="BOTANICAL DEX • NHỊP QUANG HỢP & NỞ HOA",
            num_stages=6,
            stage_names=["Trứng Pokémon", "Bulbasaur", "Bulbasaur → II", "Ivysaur", "Ivysaur → III", "Venusaur MAX!"],
        ),
        tracker_name="🌿 Bulbasaur Dex",
        habits=[
            Habit("Đón nắng sáng sớm 10 phút & hít thở sâu", goal=28, p=0.90),
            Habit("Ăn nhiều rau xanh & trái cây tươi mỗi bữa", goal=30, p=0.92),
            Habit("Uống đủ 2L nước lọc hoặc trà thảo mộc", goal=30, p=0.91),
            Habit("Chăm cây xanh / dạo công viên 20 phút", goal=25, p=0.84),
            Habit("Đọc sách giấy & ghi chú kiến thức 25 phút", goal=27, p=0.87),
            Habit("Giãn cơ / Yoga nhẹ nhàng buổi chiều 20p", goal=25, p=0.85),
            Habit("Dọn gọn góc học tập tối giản xanh mát", goal=28, p=0.88),
            Habit("Ngủ sớm nuôi dưỡng sức sống trước 23h00", goal=28, p=0.86),
        ],
        seed=1130, label_tag="BOTANICAL DEX", garden_label="SOLAR GARDEN",
        grown_label="🌸 NGÀY HOA NỞ\n(≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_pokemon_final,
    ),
    TemplateDef(
        stem="114_Pokemon_Squirtle_Hydro_Tide", short_key="114_pkm_squirtle",
        theme=Theme(
            slug="pkm_squirtle", name="SQUIRTLE HYDRO TIDE", emoji="🌊",
            tagline_vi="Sóng thủy quân xanh biển sâu & khiên mai rùa! Tiến hóa 6 cấp Squirtle → Wartortle → Blastoise + Hydro Cannon Splash!",
            page="#F0F9FF", card="#FFFFFF", ink="#0C2D48", muted="#477294", line="#BAE6FD",
            primary="#0369A1", primary_dark="#075985", on_primary="#FFFFFF", soft="#E0F2FE",
            chart_fill="#7DD3FC", chart_line="#0369A1", chart_kind="area",
            week_head=["#0369A1", "#0284C7", "#0E7490", "#1D4ED8", "#075985"],
            week_tint=["#F0F9FF", "#E0F2FE", "#ECFEFF", "#EFF6FF", "#F0F9FF"],
            week_check=["#0369A1", "#0284C7", "#0E7490", "#1D4ED8", "#075985"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#F0F9FF", streak_mid="#38BDF8", streak_hi="#0369A1",
            bar="#0284C7", donut_rest="#E0F2FE",
            hero_header_bg="#0369A1", hero_header_fg="#E0F2FE",
            chart_title="HYDRO TIDE • DÒNG CHẢY THỦY QUÂN MỖI NGÀY",
            num_stages=6,
            stage_names=["Trứng Pokémon", "Squirtle", "Squirtle → II", "Wartortle", "Wartortle → III", "Blastoise MAX!"],
        ),
        tracker_name="🌊 Squirtle Hydro",
        habits=[
            Habit("Uống đủ 8 ly nước tinh khiết chuẩn Hydro", goal=30, p=0.94),
            Habit("Bơi lội / chạy bộ hoặc tập thể lực 30 phút", goal=25, p=0.85),
            Habit("Giữ cái đầu lạnh: thiền 10 phút đầu ngày", goal=28, p=0.88),
            Habit("Hoàn thành trọn vẹn 3 nhiệm vụ cốt lõi", goal=28, p=0.89),
            Habit("Rèn kỹ năng mới / ngoại ngữ đều đặn 30p", goal=26, p=0.86),
            Habit("Kiểm soát chi tiêu & ghi sổ tài chính ngày", goal=28, p=0.87),
            Habit("Đọc sách / nghe podcast phát triển bản thân", goal=26, p=0.84),
            Habit("Thư giãn nước ấm & ngủ đúng giờ 23h00", goal=28, p=0.87),
        ],
        seed=1140, label_tag="HYDRO TIDE", garden_label="OCEAN HARBOR",
        grown_label="🌊 NGÀY SÓNG LỚN\n(≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_pokemon_final,
    ),
    TemplateDef(
        stem="115_Pokemon_Gengar_Shadow_Night", short_key="115_pkm_gengar",
        theme=Theme(
            slug="pkm_gengar", name="GENGAR SHADOW NIGHT", emoji="👻",
            tagline_vi="DARK MODE huyền bí tím đêm & đỏ mắt! Tiến hóa 6 cấp Gastly → Haunter → Gengar + Shadow Ball & Phantom Mist!",
            page="#151226", card="#221C3D", ink="#F8F7FF", muted="#CBD5E1", line="#3B3166",
            primary="#3B256B", primary_dark="#D8B4FE", on_primary="#F8F7FF", soft="#2D2252",
            chart_fill="#A855F7", chart_line="#F43F5E", chart_kind="line", chart_markers=True,
            week_head=["#7C3AED", "#9333EA", "#BE123C", "#6D28D9", "#A21CAF"],
            week_tint=["#221C3D", "#261B47", "#311834", "#1F193B", "#2D1942"],
            week_check=["#D8B4FE", "#F472B6", "#FB7185", "#C084FC", "#FDE047"],
            week_on=["#F8F7FF", "#F8F7FF", "#F8F7FF", "#F8F7FF", "#F8F7FF"],
            streak_lo="#221C3D", streak_mid="#9333EA", streak_hi="#F43F5E",
            bar="#A855F7", donut_rest="#3B3166",
            check_fill_override="#2E2252",
            hero_header_bg="#6D28D9", hero_header_fg="#FDE047",
            warn_fill="#2D2252", warn_line="#A855F7",
            chart_title="SHADOW NIGHT • TẦN SỐ TẬP TRUNG MÀN ĐÊM",
            num_stages=6,
            stage_names=["Trứng Pokémon", "Gastly", "Gastly → II", "Haunter", "Haunter → III", "Gengar MAX!"],
        ),
        tracker_name="👻 Gengar Night",
        habits=[
            Habit("Khởi động ngày mới tỉnh táo không lướt mạng", goal=28, p=0.88),
            Habit("Deep Work yên tĩnh 60 phút chế độ Dark Focus", goal=28, p=0.90),
            Habit("Học lập trình / ngoại ngữ / nghiên cứu 35p", goal=26, p=0.87),
            Habit("Uống đủ 2L nước & giữ năng lượng ổn định", goal=30, p=0.92),
            Habit("Vận động / giãn cơ giảm mỏi vai gáy 20p", goal=25, p=0.84),
            Habit("Đọc sách hoặc viết ghi chú ý tưởng 20p", goal=27, p=0.86),
            Habit("Tắt thông báo & dọn danh sách ngày mai 22h", goal=28, p=0.88),
            Habit("Ngủ sâu chất lượng đủ 7.5–8 tiếng mỗi đêm", goal=28, p=0.85),
        ],
        seed=1150, label_tag="SHADOW NIGHT", garden_label="PHANTOM REALM",
        grown_label="👻 ĐÊM PHÁ ĐẢO\n(≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_pokemon_final,
    ),
    TemplateDef(
        stem="116_Pokemon_Azumarill_Bubble_Fairy", short_key="116_pkm_azumarill",
        theme=Theme(
            slug="pkm_azumarill", name="AZUMARILL BUBBLE FAIRY", emoji="🫧",
            tagline_vi="Bong bóng xanh thiên thanh & hồng tai tiên pastel! Tiến hóa 6 cấp Azurill → Marill → Azumarill + Aqua Fairy Bubbles!",
            page="#F2FAFF", card="#FFFFFF", ink="#163650", muted="#5C7F9C", line="#BAE6FD",
            primary="#0284C7", primary_dark="#0369A1", on_primary="#FFFFFF", soft="#FCE7F3",
            chart_fill="#7DD3FC", chart_line="#EC4899", chart_kind="area",
            week_head=["#0284C7", "#EC4899", "#0EA5E9", "#DB2777", "#0369A1"],
            week_tint=["#F0F9FF", "#FDF2F8", "#F0F9FF", "#FDF2F8", "#E0F2FE"],
            week_check=["#0284C7", "#DB2777", "#0284C7", "#EC4899", "#0369A1"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#F0F9FF", streak_mid="#38BDF8", streak_hi="#EC4899",
            bar="#38BDF8", donut_rest="#E0F2FE",
            hero_header_bg="#0284C7", hero_header_fg="#FCE7F3",
            chart_title="BUBBLE FAIRY • CHUỖI BONG BÓNG HẠNH PHÚC",
            num_stages=6,
            stage_names=["Trứng Pokémon", "Azurill", "Azurill → II", "Marill", "Marill → III", "Azumarill MAX!"],
        ),
        tracker_name="🫧 Azumarill Fairy",
        habits=[
            Habit("Uống 8 ly nước mát & chăm da sáng tối", goal=30, p=0.93),
            Habit("Mỉm cười đón ngày mới & nghe nhạc vui 15p", goal=28, p=0.90),
            Habit("Hoàn thành 3 việc quan trọng nhẹ nhàng", goal=28, p=0.88),
            Habit("Đi bộ / Pilates / nhảy nhẹ 25 phút", goal=25, p=0.85),
            Habit("Học điều mới / đọc sách yêu thích 20 phút", goal=26, p=0.86),
            Habit("Ăn đủ trái cây, sữa chua & hạn chế đường", goal=26, p=0.83),
            Habit("Viết 3 điều dễ thương khiến mình vui hôm nay", goal=28, p=0.89),
            Habit("Rửa mặt thư giãn & ngủ sớm trước 23h00", goal=28, p=0.87),
        ],
        seed=1160, label_tag="BUBBLE FAIRY", garden_label="FAIRY LAGOON",
        grown_label="🫧 NGÀY SAO TIÊN\n(≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_pokemon_final,
    ),
    TemplateDef(
        stem="117_Pokemon_Blissey_Center_Wellness", short_key="117_pkm_blissey",
        theme=Theme(
            slug="pkm_blissey", name="BLISSEY CENTER WELLNESS", emoji="💗",
            tagline_vi="Trung tâm hồi phục HP Hồng Phấn & Trắng Tinh Khôi! Tiến hóa Happiny → Chansey → Blissey + Soft-Boiled Healing Aura!",
            page="#FFF9FB", card="#FFFFFF", ink="#4A1D33", muted="#9D647D", line="#FBCFE8",
            primary="#DB2777", primary_dark="#9D174D", on_primary="#FFFFFF", soft="#FCE7F3",
            chart_fill="#F9A8D4", chart_line="#FB7185", chart_kind="area",
            week_head=["#DB2777", "#F43F5E", "#EC4899", "#E11D48", "#BE185D"],
            week_tint=["#FDF2F8", "#FFF1F2", "#FDF2F8", "#FFF1F2", "#FCE7F3"],
            week_check=["#DB2777", "#E11D48", "#EC4899", "#BE185D", "#9D174D"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#FFF1F2", streak_mid="#F9A8D4", streak_hi="#DB2777",
            bar="#EC4899", donut_rest="#FCE7F3",
            hero_header_bg="#DB2777", hero_header_fg="#FFF1F2",
            chart_title="POKÉMON CENTER • THANH HỒI PHỤC HP WELLNESS",
            num_stages=6,
            stage_names=["Trứng Pokémon", "Happiny", "Happiny → II", "Chansey", "Chansey → III", "Blissey MAX!"],
        ),
        tracker_name="💗 Blissey Wellness",
        habits=[
            Habit("Ngủ đủ 8 tiếng hồi phục 100% thanh HP", goal=28, p=0.89),
            Habit("Uống vitamin & đủ 2L nước ấm trong ngày", goal=30, p=0.93),
            Habit("Ăn đủ 3 bữa lành mạnh không bỏ bữa sáng", goal=29, p=0.91),
            Habit("Nghỉ mắt 20-20-20 & giãn cổ vai gáy", goal=28, p=0.87),
            Habit("Vận động nhẹ / đi bộ 30 phút ngoài trời", goal=25, p=0.85),
            Habit("Skincare dịu nhẹ & dưỡng ẩm đầy đủ", goal=30, p=0.92),
            Habit("Check-in cảm xúc & thả lỏng tâm trí 15p", goal=28, p=0.88),
            Habit("Tắt thiết bị điện tử 30 phút trước khi ngủ", goal=26, p=0.83),
        ],
        seed=1170, label_tag="CENTER WELLNESS", garden_label="HEALING SUITE",
        grown_label="💗 NGÀY ĐẦY HP\n(≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_pokemon_final,
    ),
    TemplateDef(
        stem="118_Pokemon_Aggron_Steel_Blueprint", short_key="118_pkm_aggron",
        theme=Theme(
            slug="pkm_aggron", name="AGGRON STEEL BLUEPRINT", emoji="🛡️",
            tagline_vi="Bản vẽ kỹ thuật Giáp Thép Titan & Đinh Tán Bạc! Tiến hóa Aron → Lairon → Aggron + Iron Tail Shockwave!",
            page="#F1F5F9", card="#FFFFFF", ink="#1E293B", muted="#475569", line="#CBD5E1",
            primary="#334155", primary_dark="#0F172A", on_primary="#FFFFFF", soft="#E2E8F0",
            chart_fill="#94A3B8", chart_line="#0284C7", chart_kind="column",
            week_head=["#334155", "#0284C7", "#1E293B", "#0369A1", "#475569"],
            week_tint=["#F8FAFC", "#F0F9FF", "#F1F5F9", "#F0F9FF", "#F8FAFC"],
            week_check=["#334155", "#0284C7", "#1E293B", "#0369A1", "#475569"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#F1F5F9", streak_mid="#64748B", streak_hi="#0F172A",
            bar="#475569", donut_rest="#E2E8F0",
            hero_header_bg="#1E293B", hero_header_fg="#38BDF8",
            chart_title="STEEL BLUEPRINT • ĐỘ BỀN GIÁP THÉP KỶ LUẬT",
            num_stages=6,
            stage_names=["Trứng Pokémon", "Aron", "Aron → II", "Lairon", "Lairon → III", "Aggron MAX!"],
        ),
        tracker_name="🛡️ Aggron Steel",
        habits=[
            Habit("Lập kế hoạch 3 hạng mục kỹ thuật trước 8h", goal=28, p=0.90),
            Habit("Tập trung sâu 90 phút không đa nhiệm", goal=28, p=0.89),
            Habit("Tập sức mạnh / gym hoặc chống đẩy 30 phút", goal=25, p=0.85),
            Habit("Học nâng cao chuyên môn / đọc tài liệu 30p", goal=27, p=0.87),
            Habit("Kiểm toán tài chính & kỷ luật tiết kiệm", goal=28, p=0.88),
            Habit("Uống đủ 2.5L nước & ăn giàu protein", goal=30, p=0.91),
            Habit("Rà soát tiến độ KPI & dọn sạch bàn làm việc", goal=28, p=0.88),
            Habit("Ngủ đúng giờ chuẩn quân đội trước 23h00", goal=27, p=0.84),
        ],
        seed=1180, label_tag="STEEL BLUEPRINT", garden_label="TITAN FORGE",
        grown_label="🛡️ NGÀY GIÁP THÉP\n(≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_pokemon_final,
    ),
    TemplateDef(
        stem="119_Pokemon_Swampert_Hoenn_Lagoon", short_key="119_pkm_swampert",
        theme=Theme(
            slug="pkm_swampert", name="SWAMPERT HOENN LAGOON", emoji="🧭",
            tagline_vi="Bản đồ thám hiểm Đầm Phá Hoenn Xanh Ngọc & Vây Cam! Tiến hóa Mudkip → Marshtomp → Swampert + Muddy Surf Surge!",
            page="#F0F9FF", card="#FFFFFF", ink="#1E293B", muted="#475569", line="#BAE6FD",
            primary="#0284C7", primary_dark="#0C4A6E", on_primary="#FFFFFF", soft="#FFEDD5",
            chart_fill="#38BDF8", chart_line="#F97316", chart_kind="area",
            week_head=["#0284C7", "#EA580C", "#0E7490", "#D97706", "#0369A1"],
            week_tint=["#F0F9FF", "#FFF7ED", "#ECFEFF", "#FFFBEB", "#E0F2FE"],
            week_check=["#0284C7", "#EA580C", "#0E7490", "#D97706", "#0369A1"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#F0F9FF", streak_mid="#38BDF8", streak_hi="#EA580C",
            bar="#0284C7", donut_rest="#E0F2FE",
            hero_header_bg="#0369A1", hero_header_fg="#FFEDD5",
            chart_title="HOENN LAGOON • NHỊP VƯỢT SÓNG THÁM HIỂM",
            num_stages=6,
            stage_names=["Trứng Pokémon", "Mudkip", "Mudkip → II", "Marshtomp", "Marshtomp → III", "Swampert MAX!"],
        ),
        tracker_name="🧭 Swampert Hoenn",
        habits=[
            Habit("Khởi động ngoài trời / chạy bền 30 phút", goal=26, p=0.87),
            Habit("Xác định tọa độ 3 mục tiêu lớn trong ngày", goal=28, p=0.90),
            Habit("Làm việc bền bỉ 2 phiên Deep Work trọn vẹn", goal=28, p=0.88),
            Habit("Uống đủ 2.2L nước & ăn uống đầy đủ năng lượng", goal=30, p=0.92),
            Habit("Khám phá kiến thức mới / học ngoại ngữ 25p", goal=26, p=0.86),
            Habit("Kết nối gia đình / bạn bè bằng 1 lời hỏi thăm", goal=26, p=0.85),
            Habit("Ghi nhật ký hành trình & rút kinh nghiệm ngày", goal=28, p=0.87),
            Habit("Nghỉ ngơi phục hồi & ngủ sớm trước 23h00", goal=28, p=0.86),
        ],
        seed=1190, label_tag="HOENN LAGOON", garden_label="HOENN EXPEDITION",
        grown_label="🧭 NGÀY VƯỢT SÓNG\n(≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_pokemon_final,
    ),
    TemplateDef(
        stem="120_Pokemon_Serperior_Unova_Royalty", short_key="120_pkm_serperior",
        theme=Theme(
            slug="pkm_serperior", name="SERPERIOR UNOVA ROYALTY", emoji="👑",
            tagline_vi="MẪU CHỐT HẠ MỐC 120 TEMPLATE! Ngọc Lục Bảo & Vàng Kim Art-Nouveau — Snivy → Servine → Serperior + Leaf Storm Coronation!",
            page="#FFFDF5", card="#FFFFFF", ink="#132E24", muted="#4D7060", line="#D1FAE5",
            primary="#047857", primary_dark="#065F46", on_primary="#FFFFFF", soft="#FEF3C7",
            chart_fill="#6EE7B7", chart_line="#D97706", chart_kind="area",
            week_head=["#047857", "#B45309", "#059669", "#BE123C", "#065F46"],
            week_tint=["#ECFDF5", "#FFFBEB", "#F0FDF4", "#FFF1F2", "#ECFDF5"],
            week_check=["#047857", "#B45309", "#059669", "#BE123C", "#065F46"],
            week_on=["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"],
            streak_lo="#ECFDF5", streak_mid="#10B981", streak_hi="#D97706",
            bar="#047857", donut_rest="#FEF3C7",
            hero_header_bg="#065F46", hero_header_fg="#FEF08A",
            chart_title="UNOVA ROYALTY #120 • VƯƠNG MIỆN LÁ NGỌC LỤC BẢO",
            num_stages=6,
            stage_names=["Trứng Pokémon", "Snivy", "Snivy → II", "Servine", "Servine → III", "Serperior 120!"],
        ),
        tracker_name="👑 Serperior 120",
        habits=[
            Habit("Thức dậy thanh lịch 6h30 & mở đầu điềm tĩnh", goal=28, p=0.91),
            Habit("Hoàn thành 3 ưu tiên chiến lược quan trọng nhất", goal=28, p=0.92),
            Habit("Đọc sách tinh hoa / trau dồi tư duy 30 phút", goal=27, p=0.89),
            Habit("Vận động giữ vóc dáng & tư thế chuẩn 30p", goal=26, p=0.87),
            Habit("Ăn uống thanh sạch & uống đủ 2L nước trà", goal=30, p=0.92),
            Habit("Quản trị tài sản & kỷ luật tích lũy dài hạn", goal=28, p=0.89),
            Habit("Viết phản tư hoàng gia & 3 điều biết ơn", goal=28, p=0.90),
            Habit("Ngủ sớm dưỡng thần trước 23h00 mỗi đêm", goal=28, p=0.88),
        ],
        seed=1200, label_tag="UNOVA ROYALTY 120", garden_label="EMERALD PALACE",
        grown_label="👑 NGÀY ĐĂNG QUANG\n(≥ 75%):",
        tracker_capture_range="A1:AN45",
        addon_fn=_addon_pokemon_final,
    ),
]


def _month_dyn_anims(sheet_name: str, tr: TrackerRefs, prefix: str | None = None,
                     assets_range: str = "$B$2:$B$8") -> list[dict]:
    """Manifest of 31 dynamic Daily Linked Pictures + 1 dynamic Monthly Hero Linked Picture."""
    items = []
    for k in range(1, 32):
        nm = f"Anim_{prefix}_D{k:02d}" if prefix else f"Anim_Day{k:02d}"
        items.append({
            "name": nm,
            "refers_to": f"=INDEX({ASSETS_SHEET}!{assets_range},{CALC_SHEET}!${colname(k)}${tr.stage_row + 1})",
            "sheet": sheet_name, "r1": R_IMG, "c1": day_col(k), "r2": R_IMG, "c2": day_col(k),
            "align_bottom": True,
        })
    r1, c1, r2, c2 = tr.hero_icon_box
    hero_nm = f"Anim_{prefix}_Hero" if prefix else "Anim_MonthlyHero"
    items.append({
        "name": hero_nm,
        "refers_to": f"=INDEX({ASSETS_SHEET}!{assets_range},{tr.hero_stage_cell})",
        "sheet": sheet_name, "r1": r1, "c1": c1, "r2": r2, "c2": c2,
        "align_bottom": False,
    })
    return items


# =========================================================================== #
#  MASTER BUILDER — UNIFIED 4-VISIBLE-TAB ARCHITECTURE FOR ALL 3 EDITIONS!
# =========================================================================== #
def build_template(tdef: TemplateDef, out_path: Path, edition: str = "pro_xlsm") -> dict:
    """
    Unified 4 visible tabs across ALL 3 editions & ALL 10 templates:
      1. `📖 Hướng Dẫn`
      2. `<Template Monthly Tracker>` (with each template's signature in-sheet addon block!)
      3. `🎯 Yearly Goals & Habits` (themed, Year dropdown I2, live dynamic Anim_YearlyGoals)
      4. `🏆 Tổng Kết & Thành Tựu Năm` (themed, Year dropdown B3, 4 KPIs, 12-Month Garden, 8 Badges)
    Hidden sheets:
      - `pro_xlsm`: `_Calc`, `_Database`, `_Assets` (+ VBA `modHabitState.bas`)
      - `offline`:  `_Calc`, `_Database`, `_Assets` (pure `.xlsx`, ZERO macros!)
      - `gsheets`:  `_Calc`, `_Database` (`=IMAGE()` on `main` + 1-click Apps Script `onEdit`)
    """
    universal = edition in ("pro_xlsm", "offline")
    gsheets = (edition == "gsheets")
    pro_mode = (edition == "pro_xlsm")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb = xlsxwriter.Workbook(str(out_path))
    is_batch_61_80 = tdef.short_key[:2].isdigit() and 61 <= int(tdef.short_key[:2]) <= 80
    if gsheets or is_batch_61_80:
        theme = replace(
            tdef.theme,
            font="Be Vietnam Pro",
            font_title="Be Vietnam Pro",
            font_month="Be Vietnam Pro",
        )
        wb.formats[0].set_font_name("Be Vietnam Pro")
        wb.formats[0].set_font_size(10)
        styles = Styles(wb, theme, gsheets=gsheets)
    else:
        theme = tdef.theme
        styles = Styles(wb, theme, gsheets=False)

    stg_txt = (
        "8 giai đoạn siêu tiến hóa Digimon" if theme.num_stages == 8
        else ("7 giai đoạn tiến hóa Digimon" if theme.num_stages == 7 else "6 giai đoạn")
    )
    extra_tab_docs = [
        (DAILY_TASKS_SHEET, "Quản lý nhiệm vụ đột xuất theo từng ngày (Ngày/Tháng/Năm), nhóm ưu tiên & hoạt ảnh lớn dần 0% → 100%!"),
        (YEARLY_GOALS_SHEET, f"Lập mục tiêu năm (2024–2040), chia nhỏ Tháng/Tuần/Ngày & bộ đếm hoạt ảnh động {stg_txt}."),
        (ANNUAL_SHEET, "Tổng kết 12 tháng thiết kế riêng theo chủ đề, 4 thẻ KPI, khu vườn 12 biểu tượng & 8 Huy hiệu kỷ luật!"),
    ]
    g_info = build_guide(wb, styles, tdef.tracker_name, extra_tab_docs, edition=edition)

    ws_calc = init_calc_sheet(wb, active_year=2026, last_loaded_key="2026-10",
                              last_goal_year=2026, theme=theme)

    dyn_anims: list[dict] = []
    static_pics: list[dict] = list(g_info["linked_pictures"])
    checkboxes: dict[str, list] = {}

    # Tab 2: Monthly Tracker (single ultra-clean tab with template's signature addon block!)
    ws_tr = wb.add_worksheet(tdef.tracker_name)
    cv = Canvas(wb, ws_tr, styles, tdef.tracker_name, universal=universal, gsheets=gsheets)
    tr = build_tracker(wb, styles, cv, TrackerSpec(
        sheet=tdef.tracker_name, habits=tdef.habits, month="October", year=2026, seed=tdef.seed,
        label_tag=tdef.label_tag, garden_label=tdef.garden_label, grown_label=tdef.grown_label,
        right_labels=tdef.right_labels, top_right=tdef.top_right, extra_cols=tdef.extra_cols,
        universal=universal, gsheets=gsheets, pro_mode=pro_mode, calc_slot=0, fixed_month=None,
        sample_mode="oct", form_rows=N_FORM_ROWS,
    ), ws_calc=ws_calc)
    if tdef.addon_fn:
        tdef.addon_fn(wb, cv, tr, tdef.seed)
    cv.flush()
    if universal:
        checkboxes[tdef.tracker_name] = cv.form_checkboxes
        dyn_anims.extend(_month_dyn_anims(tdef.tracker_name, tr, prefix=None,
                                          assets_range=tdef.theme.assets_range))

    # Tab 3 (v3.0 NEW!): Daily One-Off Tasks (`📝 Nhiệm Vụ Ngày`) right next to Monthly Tracker!
    dt_info = build_daily_tasks_sheet(
        wb, styles, ws_calc, universal=universal, gsheets=gsheets, pro_mode=pro_mode
    )
    if universal:
        checkboxes.update(dt_info["checkboxes"])
        dyn_anims.extend(dt_info["dyn_anims"])

    # Tab 4: Yearly Goals & Habits (themed + Year dropdown + Dynamic Anim_YearlyGoals!)
    yg_info = build_yearly_goals_v21(wb, styles, ws_calc, year=2026, universal=universal,
                                     gsheets=gsheets, pro_mode=pro_mode)
    if universal:
        checkboxes.update(yg_info["checkboxes"])
        dyn_anims.extend(yg_info["dyn_anims"])

    # Tab 5: Bespoke Theme-Specific Annual Summary & Achievements (reads live active month + _Database!)
    ann_info = build_annual_achievements_sheet(
        wb, styles, ws_calc, mode=edition, pro_tr=tr, year=2026, universal=universal, gsheets=gsheets
    )
    if universal:
        dyn_anims.extend(ann_info["dyn_anims"])

    # Hidden `_Database` pre-seeded with `2026-10` + `2026` Yearly Goals + `2026-10-21` Daily Tasks
    build_database_sheet(wb, styles, tdef.habits,
                         seed_months=[(2026, 10, tr.ticks_2d)],
                         seed_goal_year=2026)

    ws_calc.hide()
    if universal:
        add_assets_placeholder(wb, styles)
    elif gsheets:
        add_gsheets_assets_sheet(wb, styles)
    wb.close()

    captures = [
        {"sheet": tdef.tracker_name, "range": tdef.tracker_capture_range, "out": f"{tdef.short_key}_tracker.png"},
        {"sheet": ANNUAL_SHEET, "range": ann_info["capture_range"], "out": f"{tdef.short_key}_annual_achievements.png"},
    ]
    g_col = g_info.get("guide_last_col", "H")
    if tdef.short_key in ("01_sunflower", "36_digimon_veemon", "41_digimon_patamon", "44_digimon_guilmon", "48_capybara_avocado", "50_capybara_pip_puddle"):
        captures.append({"sheet": GUIDE_SHEET, "range": f"A1:{g_col}{g_info['guide_last_row']}", "out": f"{tdef.short_key}_guide.png"})
    if tdef.short_key in ("01_sunflower", "20_alpaca_cream", "24_royal_cat_cash", "26_purple_cat",
                          "30_shiba_inu", "31_akita_inu", "33_mochi_cat", "35_milk_mocha",
                          "36_digimon_veemon", "37_digimon_agumon", "44_digimon_guilmon", "46_digimon_renamon",
                          "48_capybara_avocado", "50_capybara_pip_puddle"):
        captures.append({"sheet": DAILY_TASKS_SHEET, "range": dt_info["capture_range"], "out": f"{tdef.short_key}_daily_tasks.png"})
    if tdef.short_key in ("01_sunflower", "20_alpaca_cream", "30_shiba_inu", "35_milk_mocha",
                          "36_digimon_veemon", "44_digimon_guilmon", "48_capybara_avocado"):
        captures.append({"sheet": YEARLY_GOALS_SHEET, "range": "A1:J26", "out": f"{tdef.short_key}_yearly_goals.png"})

    return {
        "edition": edition,
        "stem": tdef.stem,
        "short_key": tdef.short_key,
        "slug": tdef.theme.slug,
        "num_stages": tdef.theme.num_stages,
        "theme_primary": tdef.theme.primary,
        "theme_primary_dark": tdef.theme.primary_dark,
        "theme_soft": tdef.theme.soft,
        "theme_ink": tdef.theme.ink,
        "theme_on_primary": tdef.theme.on_primary,
        "tracker_sheet": tdef.tracker_name,
        "daily_tasks_sheet": DAILY_TASKS_SHEET,
        "yearly_goals_sheet": YEARLY_GOALS_SHEET,
        "annual_sheet": ANNUAL_SHEET,
        "dyn_anims": dyn_anims,
        "static_pics": static_pics,
        "checkboxes": checkboxes,
        "tracker_unlock_ranges": cv.unlock_ranges,
        "captures": captures,
        "base_path": str(out_path),
    }


def build_base_pro(only: list[str] | None = None) -> list[dict]:
    tmp = BUILD_TMP / "pro"
    tmp.mkdir(parents=True, exist_ok=True)
    manifests = []
    for tdef in TEMPLATES:
        if only and tdef.stem not in only and tdef.short_key not in only:
            continue
        out = tmp / f"{tdef.stem}_Pro_base.xlsx"
        meta = build_template(tdef, out, edition="pro_xlsm")
        (tmp / f"{tdef.stem}.manifest.json").write_text(
            json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        manifests.append(meta)
        cb_n = sum(len(v) for v in meta["checkboxes"].values())
        print(f"  [PRO base] {tdef.stem}  cbs={cb_n}, dyn_anims={len(meta['dyn_anims'])}, static={len(meta['static_pics'])}", flush=True)
    return manifests


def build_base_offline(only: list[str] | None = None) -> list[dict]:
    tmp = BUILD_TMP / "offline"
    tmp.mkdir(parents=True, exist_ok=True)
    manifests = []
    for tdef in TEMPLATES:
        if only and tdef.stem not in only and tdef.short_key not in only:
            continue
        out = tmp / f"{tdef.stem}_offline_base.xlsx"
        meta = build_template(tdef, out, edition="offline")
        (tmp / f"{tdef.stem}.manifest.json").write_text(
            json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        manifests.append(meta)
        cb_n = sum(len(v) for v in meta["checkboxes"].values())
        print(f"  [OFFLINE base] {tdef.stem}  cbs={cb_n}, dyn_anims={len(meta['dyn_anims'])}, static={len(meta['static_pics'])}", flush=True)
    return manifests


def build_all_gsheets(only: list[str] | None = None) -> list[Path]:
    GSHEETS_DIR.mkdir(parents=True, exist_ok=True)
    paths = []
    for tdef in TEMPLATES:
        if only and tdef.stem not in only and tdef.short_key not in only:
            continue
        out = GSHEETS_DIR / f"{tdef.stem}.xlsx"
        build_template(tdef, out, edition="gsheets")
        paths.append(out)
        print(f"  [GSHEETS] {out.name} ({out.stat().st_size:,} bytes)", flush=True)
    return paths


if __name__ == "__main__":
    args = sys.argv[1:]
    mode = args[0] if args else "all"
    only = args[1:] or None
    if mode in ("all", "pro"):
        build_base_pro(only)
    if mode in ("all", "offline"):
        build_base_offline(only)
    if mode in ("all", "gsheets"):
        build_all_gsheets(only)
