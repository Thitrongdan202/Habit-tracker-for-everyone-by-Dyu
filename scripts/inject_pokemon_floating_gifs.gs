/**
 * ============================================================================
 *  POKÉMON EVOLUTION FINALE v5.0 (#111–#120) — FLOATING ANIMATED GIF INJECTOR
 *  Repo: https://github.com/Thitrongdan202/Habit-tracker-for-everyone-by-Dyu
 * ============================================================================
 *
 *  MỤC ĐÍCH:
 *    Sau khi bạn tải 10 file Pokémon Evolution Finale (#111–#120) lên Google Drive
 *    Native và chạy convert / nướng CellImage như bình thường, hãy chạy hàm
 *    `injectPokemonFloatingGifs()` bên dưới.
 *
 *    Script tự động nhận diện cả 2 loại thư mục:
 *      - Desktop Native Google Sheets (`templates/google_sheets_edition/`, #111–#120)
 *      - Mobile Portrait Native Google Sheets (`templates/mobile_portrait_sheets/`, #111–#120)
 *
 *    và gọi `sheet.insertImage(gifUrl, col, row)` để gắn **GIF động Pokémon**
 *    từ `raw.githubusercontent.com/.../assets/previews/pokemon/floating_111..120.gif`
 *    nổi gọn gàng tại góc Banner/Hero (vùng KHÔNG bấm, KHÔNG che ô tick 7 cột T2–CN,
 *    KHÔNG làm lệch tọa độ `onEdit(e)`)!
 *
 *  HƯỚNG DẪN CHẠY (30 GIÂY):
 *    1. Dán Folder ID thư mục chứa các file Google Sheets Native (#111–#120) vào
 *       biến `TARGET_FOLDER_ID` bên dưới (chạy 1 lần cho Desktop, 1 lần cho Mobile).
 *    2. Nhấn Lưu (Ctrl+S) -> chọn hàm `injectPokemonFloatingGifs` -> bấm Run (Chạy).
 *    3. Script tự bỏ qua các file #01–#110 và tự chống chèn trùng khi chạy lại!
 */

// ===================== CONFIGURATION (EDIT BEFORE RUN) =====================
var TARGET_FOLDER_ID = "PASTE_YOUR_NATIVE_SHEETS_FOLDER_ID_HERE";
var GIF_RAW_BASE = "https://raw.githubusercontent.com/Thitrongdan202/Habit-tracker-for-everyone-by-Dyu/main/assets/previews/pokemon/";
var ALT_TAG_PREFIX = "PKM_V50_GIF_";

var POKEMON_GIF_MAP = {
  "111": { file: "floating_111.gif", title: "Pikachu Electric Pokédex Floating GIF" },
  "112": { file: "floating_112.gif", title: "Charmander Volcano Forge Floating GIF" },
  "113": { file: "floating_113.gif", title: "Bulbasaur Botanical Dex Floating GIF" },
  "114": { file: "floating_114.gif", title: "Squirtle Hydro Tide Floating GIF" },
  "115": { file: "floating_115.gif", title: "Gengar Shadow Night (Dark) Floating GIF" },
  "116": { file: "floating_116.gif", title: "Azumarill Bubble Fairy Floating GIF" },
  "117": { file: "floating_117.gif", title: "Blissey Center Wellness Floating GIF" },
  "118": { file: "floating_118.gif", title: "Aggron Steel Blueprint Floating GIF" },
  "119": { file: "floating_119.gif", title: "Swampert Hoenn Lagoon Floating GIF" },
  "120": { file: "floating_120.gif", title: "Serperior Unova Royalty Floating GIF" }
};

/**
 * Main entrypoint: injects crisp floating animated Pokémon GIFs into all
 * #111-#120 Native Google Sheets (both Desktop & Mobile Portrait) in TARGET_FOLDER_ID.
 */
function injectPokemonFloatingGifs() {
  if (!TARGET_FOLDER_ID || TARGET_FOLDER_ID === "PASTE_YOUR_NATIVE_SHEETS_FOLDER_ID_HERE") {
    throw new Error("Vui lòng dán TARGET_FOLDER_ID (ID thư mục Drive chứa Google Sheets #111–#120) trước khi chạy!");
  }

  var folder = DriveApp.getFolderById(TARGET_FOLDER_ID);
  var iter = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
  var files = [];
  while (iter.hasNext()) {
    files.push(iter.next());
  }
  files.sort(function (a, b) {
    return a.getName().localeCompare(b.getName(), "en", { numeric: true });
  });

  var injected = 0;
  var skipped = 0;

  for (var i = 0; i < files.length; i++) {
    var f = files[i];
    var name = f.getName();
    var m = name.match(/^(11[1-9]|120)_/);
    if (!m) {
      skipped++;
      continue;
    }

    var numKey = m[1];
    var meta = POKEMON_GIF_MAP[numKey];
    if (!meta) {
      skipped++;
      continue;
    }

    var gifUrl = GIF_RAW_BASE + meta.file;
    var altTag = ALT_TAG_PREFIX + numKey;

    try {
      var ss = SpreadsheetApp.openById(f.getId());
      var isMobile = isMobileSheet_(ss);
      var countHere = 0;

      if (isMobile) {
        // Mobile Portrait (`📱 Tuần Này` & `📖 Hướng Dẫn`): float compact 74x74 GIF in non-clickable corner!
        var wsWeek = findSheetBySubstr_(ss, "Tuần Này");
        var wsGuideM = findSheetBySubstr_(ss, "Hướng Dẫn");
        if (wsWeek) {
          upsertFloatingGif_(wsWeek, gifUrl, altTag + "_WK", meta.title, 8, 2, 4, 4, 74, 74);
          countHere++;
        }
        if (wsGuideM) {
          upsertFloatingGif_(wsGuideM, gifUrl, altTag + "_GD", meta.title, 8, 2, 4, 4, 74, 74);
          countHere++;
        }
      } else {
        // Desktop 5-Tab (`📖 Hướng Dẫn` Banner corner + Main Tracker top-right Hero margin — 0% checkbox overlap!)
        var wsGuide = findSheetBySubstr_(ss, "Hướng Dẫn");
        var wsTracker = findDesktopTracker_(ss);
        if (wsGuide) {
          // Col G (7), Row 2 banner corner (non-clickable header area)
          upsertFloatingGif_(wsGuide, gifUrl, altTag + "_GD", meta.title, 7, 2, 16, 4, 88, 88);
          countHere++;
        }
        if (wsTracker) {
          // Col AL (38), Row 2 top-right Hero margin (strictly outside B17:AG36 checkbox grid!)
          upsertFloatingGif_(wsTracker, gifUrl, altTag + "_TR", meta.title, 38, 2, 4, 4, 82, 82);
          countHere++;
        }
      }

      SpreadsheetApp.flush();
      injected++;
      Logger.log("[OK] " + name + " (" + (isMobile ? "Mobile" : "Desktop") + ") -> inserted " + countHere + " floating GIF(s): " + meta.file);
    } catch (err) {
      Logger.log("[ERROR] " + name + ": " + err);
    }
  }

  Logger.log("============================================================");
  Logger.log("Pokémon Floating GIF Injection complete: injected=" + injected + ", skipped=" + skipped);
}

/**
 * Utility: remove previously injected Pokémon v5.0 floating GIFs from TARGET_FOLDER_ID.
 */
function removePokemonFloatingGifs() {
  if (!TARGET_FOLDER_ID || TARGET_FOLDER_ID === "PASTE_YOUR_NATIVE_SHEETS_FOLDER_ID_HERE") {
    throw new Error("Vui lòng điền TARGET_FOLDER_ID trước khi chạy!");
  }
  var folder = DriveApp.getFolderById(TARGET_FOLDER_ID);
  var iter = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
  var removed = 0;
  while (iter.hasNext()) {
    var f = iter.next();
    if (!/^(11[1-9]|120)_/.test(f.getName())) continue;
    var ss = SpreadsheetApp.openById(f.getId());
    var sheets = ss.getSheets();
    for (var s = 0; s < sheets.length; s++) {
      var imgs = sheets[s].getImages();
      for (var k = imgs.length - 1; k >= 0; k--) {
        if (String(imgs[k].getAltTextDescription() || "").indexOf(ALT_TAG_PREFIX) === 0) {
          imgs[k].remove();
          removed++;
        }
      }
    }
  }
  Logger.log("Removed " + removed + " Pokémon floating GIF(s).");
}

function upsertFloatingGif_(sheet, url, altDesc, altTitle, col, row, xOff, yOff, w, h) {
  var imgs = sheet.getImages();
  for (var i = imgs.length - 1; i >= 0; i--) {
    if (String(imgs[i].getAltTextDescription() || "") === altDesc) {
      imgs[i].remove();
    }
  }
  var img = sheet.insertImage(url, col, row, xOff, yOff);
  img.setWidth(w);
  img.setHeight(h);
  img.setAltTextTitle(altTitle);
  img.setAltTextDescription(altDesc);
}

function isMobileSheet_(ss) {
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().indexOf("Tuần Này") !== -1) return true;
  }
  return false;
}

function findSheetBySubstr_(ss, substr) {
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().indexOf(substr) !== -1) return sheets[i];
  }
  return null;
}

function findDesktopTracker_(ss) {
  var skip = ["_Calc", "_Database", "_Assets", "Hướng Dẫn", "Nhiệm Vụ Ngày", "Mục Tiêu", "Tổng Kết"];
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var nm = sheets[i].getName();
    var bad = false;
    for (var k = 0; k < skip.length; k++) {
      if (nm.indexOf(skip[k]) !== -1) { bad = true; break; }
    }
    if (!bad) return sheets[i];
  }
  return null;
}
