#!/usr/bin/env bash
# Habit & Focus Tracker Downloader - by Dyu (macOS / Linux)
# Chạy nhanh trong 1 dòng:
#   curl -fsSL https://raw.githubusercontent.com/Thitrongdan202/Habit-tracker-for-everyone-by-Dyu/v6-editorial-animals/download.sh | bash

set -euo pipefail

# Đổi thành "main" sau khi merge nhánh phụ vào main
DEFAULT_BRANCH="v6-editorial-animals"
REPO_SLUG="Thitrongdan202/Habit-tracker-for-everyone-by-Dyu"
REPO_RAW="https://raw.githubusercontent.com/${REPO_SLUG}/${DEFAULT_BRANCH}"

if [ -t 1 ]; then
  C_RESET=$'\033[0m'; C_BOLD=$'\033[1m'; C_CYAN=$'\033[36m'
  C_GREEN=$'\033[32m'; C_YELLOW=$'\033[33m'; C_RED=$'\033[31m'; C_DIM=$'\033[2m'
else
  C_RESET=""; C_BOLD=""; C_CYAN=""; C_GREEN=""; C_YELLOW=""; C_RED=""; C_DIM=""
fi

if ! command -v curl >/dev/null 2>&1; then
  echo "${C_RED}Thiếu lệnh curl. Vui lòng cài đặt curl rồi thử lại.${C_RESET}"
  exit 1
fi

PY_BIN=""
if command -v python3 >/dev/null 2>&1; then
  PY_BIN="python3"
elif command -v python >/dev/null 2>&1; then
  PY_BIN="python"
else
  echo "${C_RED}Cần có python3 để đọc danh sách mẫu từ manifest.json.${C_RESET}"
  exit 1
fi

DL_ROOT="${HABIT_OUT_DIR:-$HOME/Downloads/Habit-Tracker-Dyu}"
TMP_MANIFEST="$(mktemp "${TMPDIR:-/tmp}/habit_manifest.XXXXXX.json")"
trap 'rm -f "$TMP_MANIFEST"' EXIT

echo ""
echo "${C_DIM}Đang tải danh sách mẫu mới nhất...${C_RESET}"
if ! curl -fsSL "${REPO_RAW}/manifest.json" -o "$TMP_MANIFEST"; then
  echo "${C_RED}Không thể kết nối tới GitHub để tải danh sách mẫu. Hãy kiểm tra kết nối mạng và thử lại.${C_RESET}"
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
    printf "${C_GREEN}Xong! (%s KB)${C_RESET}\n" "$kb"
    return 0
  else
    printf "${C_RED}Lỗi khi tải tệp.${C_RESET}\n"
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
  echo ""
  echo "${C_CYAN}======================================================================${C_RESET}"
  echo "${C_BOLD}   HABIT & FOCUS TRACKER COLLECTION - BY DYU${C_RESET}"
  echo "${C_DIM}   Chọn mẫu dễ dàng trong 3 bước - Tự mở thư mục ngay sau khi tải${C_RESET}"
  echo "${C_CYAN}======================================================================${C_RESET}"
  echo ""
  echo "${C_YELLOW}BƯỚC 1 - CHỌN BỘ SƯU TẬP:${C_RESET}"
  echo "  ${C_GREEN}[1] Bộ Mới - Version 2 (#121–#130): 10 Con Vật Editorial + Đồng Hồ Tập Trung & Nhạc${C_RESET}"
  echo "  ${C_CYAN}[2] Bộ Đầy Đủ - Version 1 (#01–#120): Chiikawa, Pokémon, Mèo Shota, Lễ Hội, Core${C_RESET}"
  echo "  ${C_DIM}[0] Thoát${C_RESET}"
  echo ""
  v_choice="$(read_prompt "Nhập lựa chọn của bạn (1, 2 hoặc 0): ")"
  v_choice="$(printf "%s" "$v_choice" | tr -d '[:space:]')"

  if [ "$v_choice" = "0" ] || [ "$v_choice" = "q" ] || [ "$v_choice" = "Q" ]; then
    echo "Hẹn gặp lại bạn nhé!"
    exit 0
  fi
  if [ "$v_choice" != "1" ] && [ "$v_choice" != "2" ]; then
    echo "${C_RED}Vui lòng chỉ nhập 1, 2 hoặc 0.${C_RESET}"
    continue
  fi

  if [ "$v_choice" = "1" ]; then
    ver_key="v2"
    ver_folder="Version2_Editorial"
    ver_title="Version 2 - 10 Con Vật Editorial (#121–#130)"
  else
    ver_key="v1"
    ver_folder="Version1_Collection"
    ver_title="Version 1 - Bộ Đầy Đủ (#01–#120)"
  fi

  while true; do
    echo ""
    echo "${C_DIM}----------------------------------------------------------------------${C_RESET}"
    echo "${C_YELLOW}BƯỚC 2 - BẠN MUỐN DÙNG TRÊN ĐÂU? (${ver_title})${C_RESET}"
    echo "  ${C_GREEN}[1] Excel máy tính - Có Đồng Hồ & Hiệu Ứng (Khuyên dùng)${C_RESET}"
    echo "  ${C_CYAN}[2] Excel máy tính - Bản nhẹ cơ bản${C_RESET}"
    echo "  [3] Google Sheets trên máy tính"
    echo "  [4] Google Sheets trên điện thoại"
    echo "  ${C_DIM}[B] Quay lại Bước 1${C_RESET}"
    echo ""
    e_choice="$(read_prompt "Nhập lựa chọn của bạn (1-4 hoặc B): ")"
    e_choice="$(printf "%s" "$e_choice" | tr '[:lower:]' '[:upper:]' | tr -d '[:space:]')"

    if [ "$e_choice" = "B" ]; then
      break
    fi
    if [ "$e_choice" = "0" ] || [ "$e_choice" = "Q" ]; then
      exit 0
    fi

    case "$e_choice" in
      1) ed_key="pro_macro"; ed_label="Excel máy tính - Có Đồng Hồ & Hiệu Ứng" ;;
      2) ed_key="excel_universal_offline"; ed_label="Excel máy tính - Bản nhẹ cơ bản" ;;
      3) ed_key="google_sheets_edition"; ed_label="Google Sheets trên máy tính" ;;
      4) ed_key="mobile_portrait_sheets"; ed_label="Google Sheets trên điện thoại" ;;
      *) echo "${C_RED}Vui lòng nhập số từ 1 đến 4 hoặc B để quay lại.${C_RESET}"; continue ;;
    esac

    id_min=1
    id_max=999
    if [ "$ver_key" = "v1" ]; then
      echo ""
      echo "${C_DIM}  Chọn nhóm trong Version 1 để xem gọn hơn:${C_RESET}"
      echo "    [1] Tất cả 120 mẫu (#01–#120)"
      echo "    [2] Pokémon (#111–#120), Chiikawa (#102–#110) & Mèo Shota (#101)"
      echo "    [3] Từ Vựng Chiikawa (#96–#100) & Lễ Hội Noel / Năm Mới (#81–#95)"
      echo "    [4] Loopy & Lotso (#61–#80)"
      echo "    [5] Core: Capybara, Digimon, Thú Cưng & Thiên Nhiên (#01–#60)"
      g_choice="$(read_prompt "  Chọn nhóm (1-5, nhấn Enter để xem nhóm 2): ")"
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
    echo "${C_DIM}----------------------------------------------------------------------${C_RESET}"
    echo "${C_YELLOW}BƯỚC 3 - CHỌN MẪU YÊU THÍCH (${ed_label})${C_RESET}"
    echo ""

    max_num="$("$PY_BIN" - "$TMP_MANIFEST" "$ver_key" "$id_min" "$id_max" <<'PY'
import json, sys
data = json.load(open(sys.argv[1], encoding="utf-8"))
ver, lo, hi = sys.argv[2], int(sys.argv[3]), int(sys.argv[4])
items = [t for t in data["templates"] if t.get("version") == ver and lo <= t["id"] <= hi]
for i, t in enumerate(items, 1):
    print(f"  {i:3d}. {t.get('title_vi', t['stem'])}", file=sys.stderr)
print(len(items))
PY
)"

    if [ "${max_num:-0}" -eq 0 ]; then
      echo "${C_RED}Không tìm thấy mẫu nào trong nhóm này.${C_RESET}"
      continue
    fi

    echo ""
    echo "${C_CYAN}  Nhập số để tải 1 mẫu (vd: 2), nhập nhiều mẫu (vd: 1,2,5),${C_RESET}"
    echo "${C_CYAN}  hoặc gõ A để tải hết bộ này, B để quay lại.${C_RESET}"
    raw_sel="$(read_prompt "Lựa chọn của bạn: ")"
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
      echo "${C_RED}Chưa nhận diện được số mẫu hợp lệ, hãy thử lại nhé.${C_RESET}"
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
    echo "${C_YELLOW}Đang tải ${total} tệp vào thư mục: ${target_dir}${C_RESET}"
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
    echo "${C_GREEN}======================================================================${C_RESET}"
    echo "${C_GREEN}  HOÀN TẤT! Đã tải thành công ${ok_cnt}/${total} tệp.${C_RESET}"
    echo "  Thư mục lưu: ${target_dir}"
    echo "${C_GREEN}======================================================================${C_RESET}"
    if [ "$ed_key" = "pro_macro" ]; then
      echo "${C_CYAN}  Cách mở dùng ngay: Mở tệp bằng Microsoft Excel -> chọn 'Enable Macros' (nếu hỏi)${C_RESET}"
      echo "${C_CYAN}  để dùng Đồng Hồ Tập Trung, Nhạc nền và tự lưu nhiều tháng/năm.${C_RESET}"
    elif [ "$ed_key" = "excel_universal_offline" ]; then
      echo "${C_CYAN}  Cách mở dùng ngay: Mở thẳng tệp bằng Microsoft Excel và tick trực tiếp.${C_RESET}"
    else
      echo "${C_CYAN}  Cách mở dùng ngay: Tải tệp lên Google Drive -> Mở bằng Google Trang tính${C_RESET}"
      echo "${C_CYAN}  -> chọn Tệp > Lưu dưới dạng Google Trang tính để dùng mượt trên mọi thiết bị.${C_RESET}"
    fi
    echo ""

    open_folder "$target_dir"
    again="$(read_prompt "Bạn có muốn tải thêm mẫu khác không? (Enter để quay lại menu, 0 để thoát): ")"
    again="$(printf "%s" "$again" | tr -d '[:space:]')"
    if [ "$again" = "0" ] || [ "$again" = "q" ] || [ "$again" = "Q" ]; then
      exit 0
    fi
    break
  done
done
