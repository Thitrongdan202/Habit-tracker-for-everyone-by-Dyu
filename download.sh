#!/usr/bin/env bash
# Habit & Focus Tracker Downloader - by Dyu (macOS / Linux)
# Chạy nhanh chỉ với 1 dòng lệnh:
#   curl -fsSL https://raw.githubusercontent.com/Thitrongdan202/Habit-tracker-for-everyone-by-Dyu/version2/download.sh | bash

set -euo pipefail

# Đổi thành "main" sau khi merge nhánh version2 vào main
DEFAULT_BRANCH="version2"
REPO_SLUG="Thitrongdan202/Habit-tracker-for-everyone-by-Dyu"
REPO_RAW="https://raw.githubusercontent.com/${REPO_SLUG}/${DEFAULT_BRANCH}"

if [ -t 1 ]; then
  C_RESET=$'\033[0m'; C_BOLD=$'\033[1m'; C_CYAN=$'\033[36m'
  C_MAG=$'\033[35m'; C_GREEN=$'\033[32m'; C_YELLOW=$'\033[33m'; C_DIM=$'\033[2m'
else
  C_RESET=""; C_BOLD=""; C_CYAN=""; C_MAG=""; C_GREEN=""; C_YELLOW=""; C_DIM=""
fi

show_welcome_box() {
  echo ""
  echo "${C_CYAN}  ┌────────────────────────────────────────────────────────────────────────┐${C_RESET}"
  echo "${C_BOLD}  │  Chào bạn nhé! Cùng chọn một mẫu Habit Tracker thật xinh của Dyu nào ~ │${C_RESET}"
  echo "${C_MAG}  │  Bạn chỉ cần gõ số muốn chọn rồi bấm phím Enter là xong nha!           │${C_RESET}"
  echo "${C_CYAN}  └────────────────────────────────────────────────────────────────────────┘${C_RESET}"
}

if [ "${HABIT_PREVIEW_MENU:-0}" = "1" ]; then
  show_welcome_box
  echo ""
  echo "${C_YELLOW}  Bước 1 — Bạn muốn xem bộ sưu tập nào nè?${C_RESET}"
  echo "    ${C_CYAN}[1] Bộ Mới - Version 2 (#121 - #130): 10 Bé Động Vật Pastel + Đồng Hồ Focus & Nhạc Chill (Khuyên thử!)${C_RESET}"
  echo "    [2] Bộ Đầy Đủ - Version 1 (#01 - #120): Chiikawa, Pokémon, Mèo Shota, Lễ Hội, Cute Core"
  echo "    ${C_DIM}[0] Thoát ra ngoài${C_RESET}"
  echo ""
  exit 0
fi

if ! command -v curl >/dev/null 2>&1; then
  echo "${C_YELLOW}  Ôi, máy chưa có lệnh curl để tải mẫu. Bạn cài thêm curl rồi chạy lại nha ~${C_RESET}"
  exit 1
fi

PY_BIN=""
if command -v python3 >/dev/null 2>&1; then
  PY_BIN="python3"
elif command -v python >/dev/null 2>&1; then
  PY_BIN="python"
else
  echo "${C_YELLOW}  Ôi, máy cần có python3 để đọc danh sách mẫu. Bạn cài python3 rồi thử lại nha ~${C_RESET}"
  exit 1
fi

DL_ROOT="${HABIT_OUT_DIR:-$HOME/Downloads/Habit-Tracker-Dyu}"
TMP_MANIFEST="$(mktemp "${TMPDIR:-/tmp}/habit_manifest.XXXXXX.json")"
trap 'rm -f "$TMP_MANIFEST"' EXIT

echo ""
echo "${C_DIM}  Đang lấy danh sách các bé xinh nhất cho bạn, đợi 1 xíu nhé...${C_RESET}"
if ! curl -fsSL "${REPO_RAW}/manifest.json" -o "$TMP_MANIFEST"; then
  echo "${C_YELLOW}  Ôi, máy chưa kết nối được tới GitHub để lấy danh sách mẫu nè.${C_RESET}"
  echo "${C_DIM}  Bạn kiểm tra lại Wi-Fi / mạng rồi mở chạy lại giúp mình nha ~${C_RESET}"
  exit 1
fi

url_encode_path() {
  "$PY_BIN" -c 'import sys, urllib.parse; parts = sys.argv[1].lstrip("/").split("/"); print("/".join(urllib.parse.quote(p) for p in parts))' "$1"
}

download_one_file() {
  local rel="$1"
  local dest="$2"
  local idx="$3"
  local total="$4"
  local enc
  enc="$(url_encode_path "$rel")"
  local url="${REPO_RAW}/${enc}"
  mkdir -p "$(dirname "$dest")"
  local leaf
  leaf="$(basename "$dest")"
  printf "  ${C_CYAN}[%d/%d] Đang tải %s ... ${C_RESET}" "$idx" "$total" "$leaf"
  if curl -fsSL "$url" -o "$dest"; then
    local kb
    kb="$("$PY_BIN" -c 'import os, sys; print(round(os.path.getsize(sys.argv[1])/1024, 1))' "$dest")"
    printf "${C_GREEN}Xong rồi nè! (%s KB)${C_RESET}\n" "$kb"
    return 0
  else
    printf "${C_YELLOW}Chưa tải được tệp này, bạn thử lại sau nhé ~${C_RESET}\n"
    rm -f "$dest"
    return 1
  fi
}

open_folder() {
  local dir="$1"
  if command -v open >/dev/null 2>&1; then
    open "$dir" >/dev/null 2>&1 || true
  elif command -v xdg-open >/dev/null 2>&1; then
    xdg-open "$dir" >/dev/null 2>&1 || true
  fi
}

read_prompt() {
  local prompt="$1"
  local reply=""
  if [ -r /dev/tty ]; then
    printf "%s" "$prompt" >/dev/tty
    IFS= read -r reply </dev/tty || reply="0"
  else
    printf "%s" "$prompt"
    IFS= read -r reply || reply="0"
  fi
  printf "%s" "$reply"
}

while true; do
  show_welcome_box
  echo ""
  echo "${C_YELLOW}  Bước 1 — Bạn muốn xem bộ sưu tập nào nè?${C_RESET}"
  echo "    ${C_CYAN}[1] Bộ Mới - Version 2 (#121 - #130): 10 Bé Động Vật Pastel + Đồng Hồ Focus & Nhạc Chill (Khuyên thử!)${C_RESET}"
  echo "    [2] Bộ Đầy Đủ - Version 1 (#01 - #120): Chiikawa, Pokémon, Mèo Shota, Lễ Hội, Cute Core"
  echo "    ${C_DIM}[0] Thoát ra ngoài${C_RESET}"
  echo ""
  v_choice="$(read_prompt "  Gõ 1, 2 hoặc 0 rồi bấm Enter: ")"
  v_choice="$(printf "%s" "$v_choice" | tr -d '[:space:]')"

  if [ "$v_choice" = "0" ] || [ "$v_choice" = "q" ] || [ "$v_choice" = "Q" ]; then
    echo ""
    echo "${C_MAG}  Chúc bạn một ngày thật êm ái và giữ nhịp thói quen thật vui nha! Hẹn gặp lại ~${C_RESET}"
    echo ""
    exit 0
  fi
  if [ "$v_choice" != "1" ] && [ "$v_choice" != "2" ]; then
    echo "${C_YELLOW}  Ôi mình chưa nhận ra lựa chọn này, bạn gõ số 1, 2 hoặc 0 giúp mình nha ~${C_RESET}"
    continue
  fi

  if [ "$v_choice" = "1" ]; then
    ver_key="v2"
    ver_folder="Version2_Editorial"
    ver_title="Bộ Mới - Version 2 (10 Bé Động Vật Pastel)"
  else
    ver_key="v1"
    ver_folder="Version1_Collection"
    ver_title="Bộ Đầy Đủ - Version 1 (#01 - #120)"
  fi

  while true; do
    echo ""
    echo "${C_DIM}  ──────────────────────────────────────────────────────────────────────${C_RESET}"
    echo "${C_YELLOW}  Bước 2 — Bạn hay dùng trên máy nào nhất? (${ver_title})${C_RESET}"
    echo "    ${C_CYAN}[1] Excel trên máy tính - Bản Đầy Đủ (Có Đồng hồ đếm ngược, Nhạc & Chuyển động xinh)${C_RESET}"
    echo "    [2] Excel trên máy tính - Bản Nhẹ (Chỉ tick & theo dõi, mở cực nhanh)"
    echo "    [3] Google Sheets trên máy tính (Dùng online trên trình duyệt)"
    echo "    [4] Google Sheets trên điện thoại (Bản dọc tiện tay cầm 1 tay)"
    echo "    ${C_DIM}[B] Quay lại Bước 1${C_RESET}"
    echo ""
    e_choice="$(read_prompt "  Gõ số từ 1 đến 4 (hoặc B để quay lại) rồi bấm Enter: ")"
    e_choice="$(printf "%s" "$e_choice" | tr '[:lower:]' '[:upper:]' | tr -d '[:space:]')"

    if [ "$e_choice" = "B" ]; then
      break
    fi
    if [ "$e_choice" = "0" ] || [ "$e_choice" = "Q" ]; then
      exit 0
    fi

    case "$e_choice" in
      1) ed_key="pro_macro"; ed_label="Excel máy tính - Bản Đầy Đủ" ;;
      2) ed_key="excel_universal_offline"; ed_label="Excel máy tính - Bản Nhẹ" ;;
      3) ed_key="google_sheets_edition"; ed_label="Google Sheets trên máy tính" ;;
      4) ed_key="mobile_portrait_sheets"; ed_label="Google Sheets trên điện thoại" ;;
      *) echo "${C_YELLOW}  Ôi mình chưa nhận ra lựa chọn này, bạn gõ số từ 1 đến 4 giúp mình nha ~${C_RESET}"; continue ;;
    esac

    id_min=1
    id_max=999
    if [ "$ver_key" = "v1" ]; then
      echo ""
      echo "${C_MAG}  Chọn nhóm trong Version 1 cho gọn mắt nè:${C_RESET}"
      echo "    [1] Xem hết 120 mẫu (#01 - #120)"
      echo "    ${C_CYAN}[2] Pokémon (#111 - #120), Chiikawa (#102 - #110) & Mèo Shota (#101)${C_RESET}"
      echo "    [3] Từ Vựng Chiikawa (#96 - #100) & Lễ Hội Giáng Sinh / Năm Mới (#81 - #95)"
      echo "    [4] Hải Ly Loopy & Gấu Dâu Lotso (#61 - #80)"
      echo "    [5] Core: Capybara, Digimon, Thú Cưng & Hoa Lá (#01 - #60)"
      echo ""
      g_choice="$(read_prompt "  Chọn nhóm từ 1 đến 5 (nhấn Enter luôn để xem nhóm 2): ")"
      g_choice="$(printf "%s" "$g_choice" | tr -d '[:space:]')"
      case "$g_choice" in
        ""|2) id_min=101; id_max=120 ;;
        3)    id_min=81;  id_max=100 ;;
        4)    id_min=61;  id_max=80 ;;
        5)    id_min=1;   id_max=60 ;;
        *)    id_min=1;   id_max=120 ;;
      esac
    fi

    echo ""
    echo "${C_DIM}  ──────────────────────────────────────────────────────────────────────${C_RESET}"
    echo "${C_YELLOW}  Bước 3 — Chọn bé bạn thích nhất nha (${ed_label}):${C_RESET}"
    echo ""

    max_num="$("$PY_BIN" - "$TMP_MANIFEST" "$ver_key" "$id_min" "$id_max" <<'PY'
import json, sys
data = json.load(open(sys.argv[1], encoding="utf-8"))
ver, lo, hi = sys.argv[2], int(sys.argv[3]), int(sys.argv[4])
items = [t for t in data["templates"] if t.get("version") == ver and lo <= t["id"] <= hi]
for i, t in enumerate(items, 1):
    print(f"    {i:3d}. {t.get('title_vi', t['stem'])}", file=sys.stderr)
print(len(items))
PY
)"

    if [ "${max_num:-0}" -eq 0 ]; then
      echo "${C_YELLOW}  Ôi chưa thấy mẫu nào trong nhóm này, bạn thử chọn lại nhé ~${C_RESET}"
      continue
    fi

    echo ""
    echo "${C_MAG}  Cách chọn siêu dễ nè:${C_RESET}"
    echo "${C_CYAN}    • Gõ 2 rồi nhấn Enter để tải 1 mẫu.${C_RESET}"
    echo "${C_CYAN}    • Gõ 1,2,5 để tải cùng lúc nhiều mẫu.${C_RESET}"
    echo "${C_CYAN}    • Gõ A để tải trọn bộ ${max_num} mẫu luôn.${C_RESET}"
    echo "${C_DIM}    • Gõ B để quay lại bước trước.${C_RESET}"
    echo ""
    raw_sel="$(read_prompt "  Bạn chọn mẫu nào nè: ")"
    sel_upper="$(printf "%s" "$raw_sel" | tr '[:lower:]' '[:upper:]' | tr -d '[:space:]')"

    if [ "$sel_upper" = "B" ] || [ "$sel_upper" = "BACK" ]; then
      continue
    fi
    if [ "$sel_upper" = "0" ] || [ "$sel_upper" = "Q" ]; then
      exit 0
    fi

    rel_list="$("$PY_BIN" - "$TMP_MANIFEST" "$ver_key" "$id_min" "$id_max" "$ed_key" "$raw_sel" <<'PY'
import json, re, sys
data = json.load(open(sys.argv[1], encoding="utf-8"))
ver, lo, hi, ed_key, raw = sys.argv[2], int(sys.argv[3]), int(sys.argv[4]), sys.argv[5], sys.argv[6].strip().upper()
items = [t for t in data["templates"] if t.get("version") == ver and lo <= t["id"] <= hi]
n = len(items)
idxs = []
if raw in ("A", "ALL"):
    idxs = list(range(1, n + 1))
else:
    for tok in re.split(r"[,\s]+", raw):
        if not tok:
            continue
        m = re.match(r"^(\d+)-(\d+)$", tok)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if a > b:
                a, b = b, a
            for k in range(a, b + 1):
                if 1 <= k <= n and k not in idxs:
                    idxs.append(k)
        elif tok.isdigit():
            k = int(tok)
            if 1 <= k <= n and k not in idxs:
                idxs.append(k)
for k in idxs:
    rel = items[k - 1]["editions"].get(ed_key)
    if rel:
        print(rel)
PY
)"

    if [ -z "$rel_list" ]; then
      echo "${C_YELLOW}  Ôi mình chưa nhận ra lựa chọn này, bạn gõ lại số từ 1 đến ${max_num} giúp mình nha ~${C_RESET}"
      continue
    fi

    target_dir="${DL_ROOT}/${ver_folder}"
    mkdir -p "$target_dir"

    files=()
    while IFS= read -r line; do
      [ -n "$line" ] && files+=("$line")
    done <<< "$rel_list"

    if [ "$ver_key" = "v2" ] && [ "$ed_key" = "pro_macro" ]; then
      files+=("templates_v2/audio/cozy_focus_loop.wav")
      files+=("templates_v2/audio/soft_chime.wav")
    fi
    if [ "$ver_key" = "v2" ] && { [ "$ed_key" = "google_sheets_edition" ] || [ "$ed_key" = "mobile_portrait_sheets" ]; }; then
      files+=("scripts/gs_v2_pomodoro_sidebar.gs")
    fi

    total="${#files[@]}"
    echo ""
    echo "${C_YELLOW}  Đang tải ${total} tệp vào thư mục: ${target_dir}${C_RESET}"
    ok_cnt=0
    idx=0
    for rel in "${files[@]}"; do
      idx=$((idx + 1))
      leaf="$(basename "$rel")"
      if download_one_file "$rel" "${target_dir}/${leaf}" "$idx" "$total"; then
        ok_cnt=$((ok_cnt + 1))
      fi
    done

    echo ""
    echo "${C_GREEN}  ┌──────────────────────────────────────────────────────────────────────┐${C_RESET}"
    echo "${C_BOLD}  │  Tải xong rồi nè! Thành công ${ok_cnt}/${total} tệp cho bạn rồi đó ~              │${C_RESET}"
    echo "${C_GREEN}  └──────────────────────────────────────────────────────────────────────┘${C_RESET}"
    echo "${C_DIM}  Thư mục lưu: ${target_dir}${C_RESET}"
    echo ""
    if [ "$ed_key" = "pro_macro" ]; then
      echo "${C_CYAN}  Tải xong rồi nè! Thư mục vừa tự mở lên cho bạn đó.${C_RESET}"
      echo "  Nếu Excel hiện thanh vàng phía trên, bạn chỉ cần bấm 'Enable Macros' một lần"
      echo "  là đồng hồ và nhạc chạy mượt ngay nha."
    elif [ "$ed_key" = "excel_universal_offline" ]; then
      echo "${C_CYAN}  Tải xong rồi nè! Thư mục vừa tự mở lên cho bạn đó.${C_RESET}"
      echo "  Bạn mở thẳng file bằng Microsoft Excel là tick dùng được ngay, không cần cài thêm gì nha."
    else
      echo "${C_CYAN}  Tải xong rồi nè! Bạn chỉ cần kéo thả file vừa tải lên Google Drive${C_RESET}"
      echo "  rồi mở bằng Google Trang tính là dùng được luôn nha."
    fi
    echo ""

    open_folder "$target_dir"
    again="$(read_prompt "  Bạn có muốn chọn thêm bé khác không nè? (Nhấn Enter để về menu, gõ 0 để thoát): ")"
    again="$(printf "%s" "$again" | tr -d '[:space:]')"
    if [ "$again" = "0" ] || [ "$again" = "q" ] || [ "$again" = "Q" ]; then
      echo ""
      echo "${C_MAG}  Chúc bạn một ngày thật êm ái và giữ nhịp thói quen thật vui nha! ~${C_RESET}"
      exit 0
    fi
    break
  done
done
