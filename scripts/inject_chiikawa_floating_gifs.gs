/**
 * ============================================================================
 *  CHIIKAWA GRAND FINALE v5.0 (#102–#110) — FLOATING ANIMATED GIF INJECTOR
 *  Repo: https://github.com/Thitrongdan202/Habit-tracker-for-everyone-by-Dyu
 * ============================================================================
 *
 *  MỤC ĐÍCH:
 *    Sau khi bạn tải 9 file Chiikawa Grand Finale (#102–#110) lên Google Drive
 *    Native và chạy convert / nướng CellImage như bình thường, hãy chạy hàm
 *    `injectChiikawaFloatingGifs()` bên dưới.
 *
 *    Script sẽ tự động nhận diện cả 2 loại thư mục:
 *      - Desktop Native Google Sheets (`templates/google_sheets_edition/`, #102–#110)
 *      - Mobile Portrait Native Google Sheets (`templates/mobile_portrait_sheets/`, #102–#110)
 *
 *    và gọi `sheet.insertImage(gifUrl, col, row)` để gắn **GIF động Chiikawa thật**
 *    từ `raw.githubusercontent.com/.../assets/chiikawa_finale_gifs/` nổi gọn gàng
 *    tại góc Banner/Hero (vùng KHÔNG bấm, KHÔNG che ô tick, KHÔNG che công thức)
 *    giúp người dùng Google Sheets thấy Chiikawa cử động liên tục siêu mượt!
 *
 *  HƯỚNG DẪN CHẠY (30 GIÂY):
 *    1. Dán Folder ID thư mục chứa các file Google Sheets Native (#102–#110) vào
 *       biến `TARGET_FOLDER_ID` bên dưới (chạy 1 lần cho Desktop, 1 lần cho Mobile).
 *    2. Nhấn Lưu (Ctrl+S) -> chọn hàm `injectChiikawaFloatingGifs` -> bấm Run (Chạy).
 *    3. Script tự bỏ qua các file #01–#101 và tự chống chèn trùng khi chạy lại!
 */

// ===================== CONFIGURATION (EDIT BEFORE RUN) =====================
var TARGET_FOLDER_ID = "PASTE_YOUR_NATIVE_SHEETS_FOLDER_ID_HERE";
var GIF_RAW_BASE = "https://raw.githubusercontent.com/Thitrongdan202/Habit-tracker-for-everyone-by-Dyu/main/assets/chiikawa_finale_gifs/";
var ALT_TAG_PREFIX = "CHII_V50_GIF_";

var CHIIKAWA_GIF_MAP = {
  "102": { file: "102_chii_cloud_dreamland.gif",  title: "Chiikawa Cloud Dreamland GIF" },
  "103": { file: "103_hachi_starry_midnight.gif", title: "Hachiware Starry Midnight GIF" },
  "104": { file: "104_usagi_yaha_popart.gif",     title: "Usagi Yaha Pop-Art Arcade GIF" },
  "105": { file: "105_momo_velvet_y2k.gif",       title: "Momonga Velvet Berry Y2K GIF" },
  "106": { file: "106_kuri_golden_sunset.gif",    title: "Kurimanju Golden Sunset GIF" },
  "107": { file: "107_rakko_royal_chronicle.gif", title: "Rakko Royal Chronicle GIF" },
  "108": { file: "108_shisa_okinawa_beach.gif",   title: "Shisa Okinawa Beach GIF" },
  "109": { file: "109_kani_vintage_manga.gif",    title: "Kani Vintage Manga Studio GIF" },
  "110": { file: "110_chii_allstars_finale.gif",  title: "Chiikawa All-Stars Grand Finale GIF" }
};

/**
 * Main entrypoint: injects crisp floating animated Chiikawa GIFs into all
 * #102-#110 Native Google Sheets (both Desktop & Mobile Portrait) in TARGET_FOLDER_ID.
 */
function injectChiikawaFloatingGifs() {
  if (!TARGET_FOLDER_ID || TARGET_FOLDER_ID === "PASTE_YOUR_NATIVE_SHEETS_FOLDER_ID_HERE") {
    throw new Error("Vui lòng dán TARGET_FOLDER_ID (ID thư mục Drive chứa Google Sheets #102–#110) trước khi chạy!");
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
    var m = name.match(/^(10[2-9]|110)_/);
    if (!m) {
      skipped++;
      continue;
    }

    var numKey = m[1];
    var meta = CHIIKAWA_GIF_MAP[numKey];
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
        // Mobile Portrait (`📱 Tuần Này` & `📖 Hướng Dẫn`): float compact 78x78 GIF cleanly in non-clickable corner!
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
        // Desktop 5-Tab (`📖 Hướng Dẫn` Banner corner + Main Tracker top-right Hero corner — ZERO checkbox overlap!)
        var wsGuide = findSheetBySubstr_(ss, "Hướng Dẫn");
        var wsTracker = findDesktopTracker_(ss);
        if (wsGuide) {
          // Col G (7), Row 2 banner corner (non-clickable header area)
          upsertFloatingGif_(wsGuide, gifUrl, altTag + "_GD", meta.title, 7, 2, 16, 4, 88, 88);
          countHere++;
        }
        if (wsTracker) {
          // Col AJ (36) -> Col AK (37), Row 2 top-right Hero margin (strictly outside B17:AG36 checkbox grid!)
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
  Logger.log("Chiikawa Floating GIF Injection complete: injected=" + injected + ", skipped=" + skipped);
}

/**
 * Utility: remove previously injected Chiikawa v5.0 floating GIFs from TARGET_FOLDER_ID.
 */
function removeChiikawaFloatingGifs() {
  if (!TARGET_FOLDER_ID || TARGET_FOLDER_ID === "PASTE_YOUR_NATIVE_SHEETS_FOLDER_ID_HERE") {
    throw new Error("Vui lòng điền TARGET_FOLDER_ID trước khi chạy!");
  }
  var folder = DriveApp.getFolderById(TARGET_FOLDER_ID);
  var iter = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
  var removed = 0;
  while (iter.hasNext()) {
    var f = iter.next();
    if (!/^(10[2-9]|110)_/.test(f.getName())) continue;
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
    SpreadsheetApp.flush();
  }
  Logger.log("Removed " + removed + " floating Chiikawa GIF(s).");
}

function upsertFloatingGif_(sheet, gifUrl, altDesc, altTitle, col, row, offX, offY, wPx, hPx) {
  // Remove existing injected GIF with same tag first (idempotent!)
  var existing = sheet.getImages();
  for (var i = existing.length - 1; i >= 0; i--) {
    if (String(existing[i].getAltTextDescription() || "") === altDesc) {
      existing[i].remove();
    }
  }
  var img = sheet.insertImage(gifUrl, col, row, offX, offY);
  img.setWidth(wPx);
  img.setHeight(hPx);
  img.setAltTextTitle(altTitle);
  img.setAltTextDescription(altDesc);
  return img;
}

function isMobileSheet_(ss) {
  return findSheetBySubstr_(ss, "Tuần Này") !== null;
}

function findSheetBySubstr_(ss, sub) {
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().indexOf(sub) !== -1) return sheets[i];
  }
  return null;
}

function findDesktopTracker_(ss) {
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var nm = sheets[i].getName();
    if (nm === "_Calc" || nm === "_Database" || nm === "_Assets" ||
        nm.indexOf("Hướng Dẫn") !== -1 || nm.indexOf("Nhiệm Vụ Ngày") !== -1 ||
        nm.indexOf("Yearly Goals") !== -1 || nm.indexOf("Tổng Kết") !== -1) {
      continue;
    }
    return sheets[i];
  }
  return null;
}
