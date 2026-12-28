"""
generate_manifest.py — Unified Manifest Generator for Habit & Focus Tracker Collection.

Scans BOTH:
  - `templates/`    -> Version 1 (#01-#120, 120 themes × 4 editions = 480 files)
  - `templates_v2/` -> Version 2 (#121-#130, 10 Editorial Focus Studio themes × 4 editions = 40 files + soft_chime.wav)

Change `DEFAULT_BRANCH` to `"main"` when merging into `main`!
"""
from __future__ import annotations

import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts" / "v2_editorial"))

from editorial_tokens import EDITORIAL_ANIMALS

# Change this ONE line to "main" after merging `v6-editorial-animals` into `main`
DEFAULT_BRANCH = "v6-editorial-animals"
REPO_SLUG = "Thitrongdan202/Habit-tracker-for-everyone-by-Dyu"

V1_DIR = ROOT / "templates"
V2_DIR = ROOT / "templates_v2"
MANIFEST_PATH = ROOT / "manifest.json"


def _parse_v1_titles_from_install_sh() -> dict[int, str]:
    """Read existing clean Vietnamese titles for #01-#120 from `install.sh` (zero duplication!)."""
    sh_p = ROOT / "install.sh"
    titles: dict[int, str] = {}
    if not sh_p.exists():
        return titles
    txt = sh_p.read_text(encoding="utf-8")
    m = re.search(r"TITLES=\((.*?)\n\)", txt, flags=re.S)
    if not m:
        return titles
    entries = re.findall(r'"([^"]*)"', m.group(1))
    # entries[0] is "" placeholder -> entries[1] = #1 .. entries[120] = #120
    for idx in range(1, len(entries)):
        titles[idx] = entries[idx]
    return titles


def _v1_category(tid: int) -> str:
    if tid <= 60:
        return "Core Collection (#01-#60)"
    if tid <= 80:
        return "Loopy & Lotso Collection (#61-#80)"
    if tid <= 95:
        return "Holiday Special (#81-#95)"
    if tid <= 100:
        return "Chiikawa Vocabulary Trackers (#96-#100)"
    if tid == 101:
        return "Bonus Meme Edition (#101)"
    if tid <= 110:
        return "Chiikawa Grand Finale (#102-#110)"
    return "Pokemon Evolution Finale (#111-#120)"


def scan_v1_templates() -> list[dict]:
    titles = _parse_v1_titles_from_install_sh()
    pro_files = sorted((V1_DIR / "pro_macro").glob("*_Pro.xlsm"))
    items: list[dict] = []
    for pf in pro_files:
        m = re.match(r"^(\d+)_(.+)_Pro\.xlsm$", pf.name)
        if not m:
            continue
        tid = int(m.group(1))
        stem = f"{m.group(1)}_{m.group(2)}"
        ed_map = {
            "pro_macro": f"templates/pro_macro/{stem}_Pro.xlsm",
            "excel_universal_offline": f"templates/excel_universal_offline/{stem}.xlsx",
            "google_sheets_edition": f"templates/google_sheets_edition/{stem}.xlsx",
            "mobile_portrait_sheets": f"templates/mobile_portrait_sheets/{stem}_Mobile.xlsx",
        }
        for rel in ed_map.values():
            if not (ROOT / rel).exists():
                raise FileNotFoundError(f"Missing V1 file referenced by manifest: {rel}")
        items.append({
            "id": tid,
            "version": "v1",
            "category": _v1_category(tid),
            "stem": stem,
            "title_vi": titles.get(tid, stem.replace("_", " ")),
            "editions": ed_map,
        })
    items.sort(key=lambda x: x["id"])
    return items


def scan_v2_templates() -> list[dict]:
    by_num = {a.num: a for a in EDITORIAL_ANIMALS}
    pro_files = sorted((V2_DIR / "pro_macro").glob("*_Pro.xlsm"))
    items: list[dict] = []
    for pf in pro_files:
        m = re.match(r"^(\d+)_(.+)_Pro\.xlsm$", pf.name)
        if not m:
            continue
        tid = int(m.group(1))
        stem = f"{m.group(1)}_{m.group(2)}"
        ed_map = {
            "pro_macro": f"templates_v2/pro_macro/{stem}_Pro.xlsm",
            "excel_universal_offline": f"templates_v2/excel_universal_offline/{stem}.xlsx",
            "google_sheets_edition": f"templates_v2/google_sheets_edition/{stem}.xlsx",
            "mobile_portrait_sheets": f"templates_v2/mobile_portrait_sheets/{stem}_Mobile.xlsx",
        }
        for rel in ed_map.values():
            if not (ROOT / rel).exists():
                raise FileNotFoundError(f"Missing V2 file referenced by manifest: {rel}")
        animal = by_num.get(tid)
        items.append({
            "id": tid,
            "version": "v2",
            "category": "Editorial Focus Studio v2 (#121-#130)",
            "stem": stem,
            "title_vi": animal.vi_menu_name if animal else stem.replace("_", " "),
            "palette": {"canvas": animal.canvas, "primary": animal.primary, "secondary": animal.secondary, "tint": animal.tint, "ink": animal.ink} if animal else {},
            "audio": [
                "templates_v2/audio/cozy_focus_loop.wav",
                "templates_v2/audio/soft_chime.wav",
            ],
            "editions": ed_map,
        })
    items.sort(key=lambda x: x["id"])
    return items


def main():
    v1_items = scan_v1_templates()
    v2_items = scan_v2_templates()
    all_items = v1_items + v2_items

    audio_chime = "templates_v2/audio/soft_chime.wav"
    audio_bgm = "templates_v2/audio/cozy_focus_loop.wav"
    assert (ROOT / audio_chime).exists(), f"Missing audio chime: {audio_chime}"
    assert (ROOT / audio_bgm).exists(), f"Missing audio bgm: {audio_bgm}"

    manifest = {
        "name": "Habit & Focus Tracker Collection - by Dyu",
        "version": "v6.0",
        "edition": "Version 1 (#01-#120) + Version 2 Editorial Focus Studio (#121-#130)",
        "default_branch": DEFAULT_BRANCH,
        "repo": REPO_SLUG,
        "author": "Dyu (Thân Trọng Duy)",
        "total_templates": len(all_items),
        "total_files": len(all_items) * 4,
        "versions": {
            "v2": {
                "label": "Bộ Mới - Version 2 (#121-#130): 10 Con Vật Editorial + Đồng Hồ Tập Trung & Nhạc",
                "count": len(v2_items),
                "folder": "templates_v2",
                "audio_bgm": audio_bgm,
                "audio_chime": audio_chime,
                "audio_files": [audio_bgm, audio_chime],
            },
            "v1": {
                "label": "Bộ Đầy Đủ - Version 1 (#01-#120): Chiikawa, Pokémon, Mèo Shota, Lễ Hội, Core",
                "count": len(v1_items),
                "folder": "templates",
            },
        },
        "collections": [
            {"name": "Editorial Focus Studio v2", "version": "v2", "range": "#121-#130", "count": len(v2_items)},
            {"name": "Core Collection", "version": "v1", "range": "#01-#60", "count": sum(1 for x in v1_items if x["id"] <= 60)},
            {"name": "Loopy & Lotso Collection", "version": "v1", "range": "#61-#80", "count": sum(1 for x in v1_items if 61 <= x["id"] <= 80)},
            {"name": "Holiday Special (Christmas & New Year)", "version": "v1", "range": "#81-#95", "count": sum(1 for x in v1_items if 81 <= x["id"] <= 95)},
            {"name": "Chiikawa Vocabulary Trackers", "version": "v1", "range": "#96-#100", "count": sum(1 for x in v1_items if 96 <= x["id"] <= 100)},
            {"name": "Bonus Meme Edition (Shota Sassy Cat)", "version": "v1", "range": "#101", "count": sum(1 for x in v1_items if x["id"] == 101)},
            {"name": "Chiikawa Grand Finale", "version": "v1", "range": "#102-#110", "count": sum(1 for x in v1_items if 102 <= x["id"] <= 110)},
            {"name": "Pokémon Evolution Finale", "version": "v1", "range": "#111-#120", "count": sum(1 for x in v1_items if 111 <= x["id"] <= 120)},
        ],
        "templates": all_items,
    }

    MANIFEST_PATH.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"✓ Generated {MANIFEST_PATH} | branch={DEFAULT_BRANCH} | V1={len(v1_items)} + V2={len(v2_items)} = {len(all_items)} templates ({len(all_items)*4} files)", flush=True)


if __name__ == "__main__":
    main()
