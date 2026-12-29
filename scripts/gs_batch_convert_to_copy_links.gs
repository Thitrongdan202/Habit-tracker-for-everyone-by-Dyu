// ===================== CẤU HÌNH NHANH (CHỈ SỬA Ở ĐÂY) =====================
var TARGET_FOLDER_ID = "PASTE_YOUR_XLSX_DRIVE_FOLDER_ID_HERE"; // ID thư mục Drive chứa các file .xlsx cần convert
var OUTPUT_FOLDER_ID = "";                                     // Để trống -> tự tạo thư mục con đầu ra ngay trong TARGET_FOLDER_ID
var GITHUB_BRANCH    = "version2";                             // Nhánh GitHub nguồn ảnh sprite (đổi thành "main" sau khi merge)
var SKIP_EXISTING    = true;                                   // true = chạy lại an toàn, bỏ qua file đã convert/nướng ảnh rồi
var SOFT_LIMIT_MS    = 270000;                                 // 4.5 phút (tự dừng êm trước giới hạn 6 phút của Google Apps Script)
var RATE_SLEEP_MS    = 300;                                    // Giãn nhịp 300ms/file chống lỗi 429 Too Many Requests
// ==========================================================================
//  HABIT & FOCUS TRACKER (v1 #01-#120 + v2 #121-#130) — DRIVE CONVERTER & CELLIMAGE BAKER
//  HƯỚNG DẪN CHẠY (https://script.google.com — Dự án độc lập):
//    1. Dán file này vào script.google.com -> bấm '+' cạnh Dịch vụ (Services) -> thêm 'Drive API' (v3 hoặc v2 đều tự nhận diện!).
//    2. Điền TARGET_FOLDER_ID ở dòng 2 -> Lưu (Ctrl+S).
//    3. Chọn hàm `batchConvertToCopyLinks` (convert mới) hoặc `upgradeExistingSheetsToCellImages` (nướng ảnh tại chỗ) -> bấm Run.
// ==========================================================================

var DRV_OUTPUT_SUBFOLDER = "Habit_Tracker_Native_Google_Sheets";
var DRV_REPO_SLUG        = "Thitrongdan202/Habit-tracker-for-everyone-by-Dyu";
var DRV_FONT_FALLBACK    = "Be Vietnam Pro";
var DRV_HIDDEN_SHEETS    = ["_Calc", "_Database", "_Assets"];
var DRV_V1_WEEK_RANGES   = ["C17:I36", "J17:P36", "Q17:W36", "X17:AD36", "AE17:AG36"];
var DRV_V1_WEEK_SAMPLES  = ["C17", "J17", "Q17", "X17", "AE17"];
var DRV_V2_WEEK_RANGES   = ["C18:I33", "J18:P33", "Q18:W33", "X18:AD33", "AE18:AG33"];
var DRV_V2_WEEK_SAMPLES  = ["C18", "J18", "Q18", "X18", "AE18"];

var DRV_V2_SLUGS = {
  "121": "121_red_panda",
  "122": "122_sea_otter",
  "123": "123_quokka",
  "124": "124_shima_enaga",
  "125": "125_axolotl",
  "126": "126_shiba_inu",
  "127": "127_fennec_fox",
  "128": "128_harp_seal",
  "129": "129_lop_bunny",
  "130": "130_koala"
};

/**
 * Hàm chính 1: Chuyển đổi hàng loạt `.xlsx` (hỗ trợ cả V2 #121-#130 & V1 #01-#120,
 * cả Desktop lẫn Mobile) sang Google Sheets gốc, nướng CellImage sạch lỗi `#ERROR!`,
 * bật Checkbox đúng tọa độ và xuất bảng `COPY_LINKS_TABLE.md`.
 */
function batchConvertToCopyLinks() {
  drvAssertConfig_();
  drvAssertDriveService_();

  var tStart = Date.now();
  var srcFolder = DriveApp.getFolderById(TARGET_FOLDER_ID);
  var outFolder = drvResolveOutputFolder_(srcFolder);
  var outFolderId = outFolder.getId();
  var existingMap = drvIndexExistingSheets_(outFolder);

  var xlsxFiles = [];
  var iter = srcFolder.getFiles();
  while (iter.hasNext()) {
    var f = iter.next();
    if (/\.xlsx$/i.test(f.getName())) {
      xlsxFiles.push(f);
    }
  }
  xlsxFiles.sort(function (a, b) {
    return a.getName().localeCompare(b.getName(), "en", { numeric: true });
  });

  Logger.log("Tìm thấy " + xlsxFiles.length + " tệp .xlsx trong '" + srcFolder.getName() + "' (branch=" + GITHUB_BRANCH + ").");
  var imageCache = {};
  var convertedNow = 0;
  var skipped = 0;
  var failed = 0;
  var pausedForTime = false;

  for (var i = 0; i < xlsxFiles.length; i++) {
    if (Date.now() - tStart > SOFT_LIMIT_MS) {
      pausedForTime = true;
      Logger.log("Đã chạm mốc an toàn 4.5 phút (" + i + "/" + xlsxFiles.length + "). Bấm Run lại lần nữa để chạy tiếp phần còn lại!");
      break;
    }

    var file = xlsxFiles[i];
    var baseName = file.getName().replace(/\.xlsx$/i, "");

    if (SKIP_EXISTING && existingMap[baseName]) {
      skipped++;
      continue;
    }

    try {
      var newId = drvConvertXlsxToNativeSheet_(file.getId(), baseName, outFolderId);
      drvPolishConvertedSheet_(newId, baseName, imageCache);
      DriveApp.getFileById(newId).setSharing(
        DriveApp.Access.ANYONE_WITH_LINK,
        DriveApp.Permission.VIEW
      );
      existingMap[baseName] = newId;
      convertedNow++;
      Logger.log("[" + (i + 1) + "/" + xlsxFiles.length + "] OK: " + baseName + " -> ID=" + newId);
    } catch (err) {
      failed++;
      Logger.log("[" + (i + 1) + "/" + xlsxFiles.length + "] LỖI trên " + baseName + ": " + err);
    }

    Utilities.sleep(RATE_SLEEP_MS);
  }

  var md = drvBuildMarkdownTable_(existingMap);
  drvSaveMarkdownToFolder_(outFolder, "COPY_LINKS_TABLE.md", md);

  Logger.log("============================================================");
  Logger.log("Hoàn tất lượt chạy: converted=" + convertedNow + ", skipped=" + skipped + ", failed=" + failed + ", totalReady=" + Object.keys(existingMap).length);
  if (pausedForTime) {
    Logger.log("LƯU Ý: Hãy bấm Run `batchConvertToCopyLinks` thêm 1 lần nữa để xử lý nốt các tệp còn lại.");
  }
}

/**
 * Hàm chính 2: Nướng `CellImage` tại chỗ vào `_Assets` cho các Google Sheets đã convert sẵn
 * trong OUTPUT_FOLDER_ID (hoặc thư mục con trong TARGET_FOLDER_ID) — giữ nguyên 100% link `/copy` cũ!
 */
function upgradeExistingSheetsToCellImages() {
  if (!OUTPUT_FOLDER_ID) {
    drvAssertConfig_();
  }
  var tStart = Date.now();
  var outFolder = OUTPUT_FOLDER_ID
    ? DriveApp.getFolderById(OUTPUT_FOLDER_ID)
    : drvResolveOutputFolder_(DriveApp.getFolderById(TARGET_FOLDER_ID));

  var sheetFiles = [];
  var iter = outFolder.getFilesByType(MimeType.GOOGLE_SHEETS);
  while (iter.hasNext()) {
    sheetFiles.push(iter.next());
  }
  sheetFiles.sort(function (a, b) {
    return a.getName().localeCompare(b.getName(), "en", { numeric: true });
  });

  Logger.log("Đang quét " + sheetFiles.length + " Google Sheets trong '" + outFolder.getName() + "' (branch=" + GITHUB_BRANCH + ")...");
  var imageCache = {};
  var upgraded = 0;
  var skipped = 0;
  var pausedForTime = false;

  for (var i = 0; i < sheetFiles.length; i++) {
    if (Date.now() - tStart > SOFT_LIMIT_MS) {
      pausedForTime = true;
      Logger.log("Đã chạm mốc an toàn 4.5 phút (" + i + "/" + sheetFiles.length + "). Bấm Run lại để nướng tiếp!");
      break;
    }

    var file = sheetFiles[i];
    var name = file.getName();
    try {
      var ss = SpreadsheetApp.openById(file.getId());
      var baked = drvBakeAssetsAsCellImages_(ss, name, imageCache);
      if (baked === 0) {
        skipped++;
        Logger.log("[" + (i + 1) + "/" + sheetFiles.length + "] BỎ QUA (đã nướng sẵn): " + name);
      } else {
        SpreadsheetApp.flush();
        upgraded++;
        Logger.log("[" + (i + 1) + "/" + sheetFiles.length + "] Đã nướng " + baked + " CellImage: " + name);
      }
    } catch (err) {
      Logger.log("[" + (i + 1) + "/" + sheetFiles.length + "] LỖI trên " + name + ": " + err);
    }

    Utilities.sleep(RATE_SLEEP_MS);
  }

  Logger.log("============================================================");
  Logger.log("Hoàn tất nướng CellImage: upgraded=" + upgraded + ", skipped=" + skipped + ", total=" + sheetFiles.length);
  if (pausedForTime) {
    Logger.log("LƯU Ý: Hãy bấm Run `upgradeExistingSheetsToCellImages` thêm 1 lần nữa để hoàn tất.");
  }
}

/**
 * Hàm phụ 3: Xuất lại bảng `COPY_LINKS_TABLE.md` từ các Google Sheets đã có sẵn trên Drive.
 */
function exportCopyLinksMarkdown() {
  if (!OUTPUT_FOLDER_ID) {
    drvAssertConfig_();
  }
  var outFolder = OUTPUT_FOLDER_ID
    ? DriveApp.getFolderById(OUTPUT_FOLDER_ID)
    : drvResolveOutputFolder_(DriveApp.getFolderById(TARGET_FOLDER_ID));
  var existingMap = drvIndexExistingSheets_(outFolder);
  var md = drvBuildMarkdownTable_(existingMap);
  drvSaveMarkdownToFolder_(outFolder, "COPY_LINKS_TABLE.md", md);
  Logger.log("Đã xuất " + Object.keys(existingMap).length + " link /copy vào COPY_LINKS_TABLE.md:\n\n" + md);
}

// ============================================================================
//  KIỂM TRA DỊCH VỤ & CHUYỂN ĐỔI DRIVE API v3 / v2 TỰ ĐỘNG
// ============================================================================
function drvAssertConfig_() {
  if (!TARGET_FOLDER_ID || TARGET_FOLDER_ID === "PASTE_YOUR_XLSX_DRIVE_FOLDER_ID_HERE") {
    throw new Error("Vui lòng dán ID thư mục Google Drive vào biến TARGET_FOLDER_ID ở dòng 2 trước khi chạy.");
  }
}

function drvAssertDriveService_() {
  if (typeof Drive === "undefined" || !Drive || !Drive.Files) {
    throw new Error(
      "Chưa bật dịch vụ nâng cao Drive API! Hãy vào menu bên trái Apps Script -> Dịch vụ (Services) -> bấm dấu '+' -> chọn 'Drive API' -> Thêm (Add), rồi bấm Run lại."
    );
  }
}

function drvConvertXlsxToNativeSheet_(fileId, baseName, parentFolderId) {
  drvAssertDriveService_();
  var fileBlob = DriveApp.getFileById(fileId).getBlob();

  // 1) Ưu tiên Drive API v3 (`Drive.Files.create`)
  if (typeof Drive.Files.create === "function") {
    try {
      var resV3 = Drive.Files.create(
        {
          name: baseName,
          parents: [parentFolderId],
          mimeType: MimeType.GOOGLE_SHEETS
        },
        fileBlob
      );
      if (resV3 && resV3.id) return resV3.id;
    } catch (errCreateV3) {
      if (typeof Drive.Files.copy === "function") {
        var copyV3 = Drive.Files.copy(
          {
            name: baseName,
            parents: [parentFolderId],
            mimeType: MimeType.GOOGLE_SHEETS
          },
          fileId
        );
        if (copyV3 && copyV3.id) return copyV3.id;
      }
      throw errCreateV3;
    }
  }

  // 2) Tương thích Drive API v2 (`Drive.Files.insert`)
  if (typeof Drive.Files.insert === "function") {
    try {
      var resV2 = Drive.Files.insert(
        {
          title: baseName,
          parents: [{ id: parentFolderId }],
          mimeType: MimeType.GOOGLE_SHEETS
        },
        fileBlob,
        { convert: true }
      );
      if (resV2 && resV2.id) return resV2.id;
    } catch (errInsertV2) {
      if (typeof Drive.Files.copy === "function") {
        var copyV2 = Drive.Files.copy(
          {
            title: baseName,
            parents: [{ id: parentFolderId }]
          },
          fileId,
          { convert: true }
        );
        if (copyV2 && copyV2.id) return copyV2.id;
      }
      throw errInsertV2;
    }
  }

  throw new Error(
    "Dịch vụ Drive API hiện tại không có `Drive.Files.create` hay `Drive.Files.insert`. Hãy gỡ và thêm lại Dịch vụ (Services) -> Drive API."
  );
}

// ============================================================================
//  NƯỚNG ẢNH `CellImage` SẠCH LỖI `#ERROR!` (CÓ KIỂM TRA HTTP 200 + RETRY 2 LẦN)
// ============================================================================
function drvNormalizeGithubUrl_(url) {
  if (!url) return "";
  var prefix = "https://raw.githubusercontent.com/" + DRV_REPO_SLUG + "/";
  if (url.indexOf(prefix) === 0) {
    var rest = url.substring(prefix.length);
    var slash = rest.indexOf("/");
    if (slash > 0) {
      return prefix + GITHUB_BRANCH + rest.substring(slash);
    }
  }
  return url;
}

function drvResolveV2FallbackUrl_(fileName, rowNum) {
  var m = String(fileName || "").match(/^(12[1-9]|130)_/);
  if (!m) return "";
  var slug = DRV_V2_SLUGS[m[1]];
  if (!slug) return "";
  var base = "https://raw.githubusercontent.com/" + DRV_REPO_SLUG + "/" + GITHUB_BRANCH +
             "/assets/editorial_animals_121_130/" + slug + "/";
  if (rowNum >= 2 && rowNum <= 7) {
    return base + "sprites/stage_" + (rowNum - 2) + ".png";
  }
  if (rowNum === 9) {
    return base + "hero_card_banner.png";
  }
  return "";
}

function drvFetchImageWithRetry_(url, maxRetries) {
  var attempts = (maxRetries || 2) + 1;
  for (var a = 0; a < attempts; a++) {
    try {
      var res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
      var code = res.getResponseCode();
      if (code === 200) {
        var blob = res.getBlob();
        var bytes = blob.getBytes();
        if (bytes && bytes.length > 100) {
          return { ok: true, code: 200, blob: blob, bytes: bytes };
        }
      }
      Logger.log("  Thử lần " + (a + 1) + "/" + attempts + " nhận HTTP " + code + " cho: " + url);
    } catch (err) {
      Logger.log("  Thử lần " + (a + 1) + "/" + attempts + " lỗi mạng cho " + url + ": " + err);
    }
    if (a < attempts - 1) {
      Utilities.sleep(400);
    }
  }
  return { ok: false, code: 0, blob: null, bytes: null };
}

function drvBuildSafeCellImage_(rawUrl, altTitle, imageCache) {
  var url = drvNormalizeGithubUrl_(rawUrl);
  if (!url) return null;

  if (!imageCache[url]) {
    var fetched = drvFetchImageWithRetry_(url, 2);
    if (fetched.ok) {
      // Nhúng data URI base64 cho sprite nhẹ (< 1.5MB), dùng URL đã xác thực HTTP 200 nếu ảnh lớn
      if (fetched.bytes.length <= 1500000) {
        var ct = fetched.blob.getContentType() || "image/png";
        imageCache[url] = {
          verified: true,
          src: "data:" + ct + ";base64," + Utilities.base64Encode(fetched.bytes),
          fallbackUrl: url
        };
      } else {
        imageCache[url] = { verified: true, src: url, fallbackUrl: url };
      }
    } else {
      imageCache[url] = { verified: false, src: "", fallbackUrl: url };
    }
  }

  var cached = imageCache[url];
  if (!cached.verified) {
    Logger.log("  CẢNH BÁO: Bỏ qua nhúng vì URL không trả HTTP 200: " + url);
    return null;
  }

  try {
    return SpreadsheetApp.newCellImage()
      .setSourceUrl(cached.src)
      .setAltTextTitle(altTitle || "Habit Sprite")
      .build();
  } catch (errDataUri) {
    try {
      return SpreadsheetApp.newCellImage()
        .setSourceUrl(cached.fallbackUrl)
        .setAltTextTitle(altTitle || "Habit Sprite")
        .build();
    } catch (errUrl) {
      Logger.log("  CẢNH BÁO: Không dựng được CellImage cho " + url + ": " + errUrl);
      return null;
    }
  }
}

function drvBakeAssetsAsCellImages_(ss, fileName, imageCache) {
  imageCache = imageCache || {};
  var imgRe = /^=\s*(?:_xlfn\.|_xludf\.)?IMAGE\(\s*"([^"]+)"/i;
  var bakedCount = 0;
  var urlToAssetRef = {};

  var wsAssets = ss.getSheetByName("_Assets");
  if (wsAssets) {
    var maxAssetRow = Math.min(20, Math.max(9, wsAssets.getLastRow()));
    var labels = wsAssets.getRange(2, 1, maxAssetRow - 1, 1).getValues();
    var formulas = wsAssets.getRange(2, 2, maxAssetRow - 1, 1).getFormulas();
    var values = wsAssets.getRange(2, 2, maxAssetRow - 1, 1).getValues();
    var urlNotes = wsAssets.getRange(2, 3, maxAssetRow - 1, 1).getValues();

    for (var i = 0; i < formulas.length; i++) {
      var rowNum = 2 + i;
      var stageLabel = String(labels[i][0] || "").trim();
      // Tuyệt đối giữ trống dòng `(Blank)` dùng để ẩn ngày ngoài tháng!
      if (stageLabel.toLowerCase().indexOf("blank") !== -1) continue;

      var f = formulas[i][0];
      var val = values[i][0];
      var rawUrl = "";

      if (f) {
        var m = f.match(imgRe);
        if (m) rawUrl = m[1];
      }

      // Tự phục hồi nếu ô công thức bị lỗi `#ERROR!` / `#NAME?` / `#REF!`
      var isErrVal = (typeof val === "string" && val.charAt(0) === "#");
      if (!rawUrl && isErrVal) {
        var colC = String(urlNotes[i][0] || "").trim();
        if (colC.indexOf("https://") === 0) {
          rawUrl = colC;
        } else {
          rawUrl = drvResolveV2FallbackUrl_(fileName, rowNum);
        }
      }

      if (!rawUrl) continue;

      var cellImg = drvBuildSafeCellImage_(rawUrl, stageLabel || ("Sprite " + i), imageCache);
      if (cellImg) {
        wsAssets.getRange(rowNum, 2).setValue(cellImg);
        urlToAssetRef[rawUrl] = "_Assets!$B$" + rowNum;
        urlToAssetRef[drvNormalizeGithubUrl_(rawUrl)] = "_Assets!$B$" + rowNum;
        bakedCount++;
      }
    }
  }

  // Quét thêm tab `Hướng Dẫn` nếu còn ô `=IMAGE("https://...")` rời rạc
  var sheets = ss.getSheets();
  for (var s = 0; s < sheets.length; s++) {
    var sh = sheets[s];
    if (sh.getName().indexOf("Hướng Dẫn") === -1) continue;
    var dr = sh.getDataRange();
    if (dr.getNumRows() === 0 || dr.getNumColumns() === 0) continue;
    var gFormulas = dr.getFormulas();
    var r0 = dr.getRow();
    var c0 = dr.getColumn();
    for (var r = 0; r < gFormulas.length; r++) {
      for (var c = 0; c < gFormulas[r].length; c++) {
        var gf = gFormulas[r][c];
        if (!gf) continue;
        var gm = gf.match(imgRe);
        if (!gm) continue;
        var gUrl = gm[1];
        var refA1 = urlToAssetRef[gUrl] || urlToAssetRef[drvNormalizeGithubUrl_(gUrl)];
        if (refA1) {
          sh.getRange(r0 + r, c0 + c).setFormula("=" + refA1);
          bakedCount++;
        } else {
          var gImg = drvBuildSafeCellImage_(gUrl, "Guide Banner", imageCache);
          if (gImg) {
            sh.getRange(r0 + r, c0 + c).setValue(gImg);
            bakedCount++;
          }
        }
      }
    }
  }

  return bakedCount;
}

// ============================================================================
//  HOÀN THIỆN SHEET SAU CONVERT (HỖ TRỢ ĐỦ V2 DESKTOP, V2/V1 MOBILE, V1 DESKTOP & VOCAB)
// ============================================================================
function drvPolishConvertedSheet_(spreadsheetId, fileName, imageCache) {
  var ss = SpreadsheetApp.openById(spreadsheetId);
  var isV2Desk = !!ss.getSheetByName("Monthly Studio");
  var sheets = ss.getSheets();

  var wsV2Studio = null;
  var wsV2Tasks = null;
  var wsV2Goals = null;
  var wsMobWk = null;
  var wsMobDt = null;
  var wsMobGo = null;
  var wsVocab = null;
  var wsVocabMob = null;
  var wsVocabPrac = null;
  var wsV1Tracker = null;
  var wsV1Dt = null;
  var wsV1Yg = null;

  for (var i = 0; i < sheets.length; i++) {
    var sh = sheets[i];
    var nm = sh.getName();

    if (DRV_HIDDEN_SHEETS.indexOf(nm) !== -1) {
      if (!sh.isSheetHidden()) sh.hideSheet();
      continue;
    }

    sh.setHiddenGridlines(true);
    // Giữ nguyên cặp font `Lora` + `Be Vietnam Pro` trên toàn bộ Version 2 (cả Desktop lẫn Mobile #121-#130)
    var isV2File = isV2Desk || /^(12[1-9]|130)_/.test(fileName || "");
    if (!isV2File && nm.indexOf("Tuần Này") === -1) {
      var dr = sh.getDataRange();
      if (dr.getNumRows() > 0 && dr.getNumColumns() > 0) {
        dr.setFontFamily(DRV_FONT_FALLBACK);
      }
    }

    if (nm === "Monthly Studio") {
      wsV2Studio = sh;
    } else if (nm === "Focus & Tasks") {
      wsV2Tasks = sh;
    } else if (nm === "Yearly Goals") {
      wsV2Goals = sh;
    } else if (nm.indexOf("Tuần Này") !== -1) {
      wsMobWk = sh;
    } else if (nm.indexOf("Việc Hôm Nay") !== -1) {
      wsMobDt = sh;
    } else if (nm.indexOf("Mục Tiêu") !== -1 && nm.indexOf("Thành Tựu") !== -1) {
      wsMobGo = sh;
    } else if (nm.indexOf("Học Từ Hôm Nay") !== -1) {
      wsVocabMob = sh;
    } else if (nm.indexOf("Kho Từ Vựng") !== -1) {
      wsVocab = sh;
    } else if (nm.indexOf("Luyện Tập") !== -1) {
      wsVocabPrac = sh;
    } else if (nm.indexOf("Nhiệm Vụ Ngày") !== -1) {
      wsV1Dt = sh;
    } else if (nm.indexOf("Yearly Goals") !== -1) {
      wsV1Yg = sh;
    } else if (nm.indexOf("Hướng Dẫn") === -1 && nm.indexOf("Tổng Kết") === -1 &&
               nm.indexOf("Yearly Heatmap") === -1 && nm.indexOf("Thống Kê") === -1) {
      if (!wsV1Tracker) wsV1Tracker = sh;
    }
  }

  // Nhánh 1: Version 2 Editorial Focus Studio Desktop (#121-#130)
  if (wsV2Studio) {
    drvApplyWeeklyCheckboxes_(wsV2Studio, "C18:AG33", DRV_V2_WEEK_RANGES, DRV_V2_WEEK_SAMPLES, "#5B7B94", 11);
    if (wsV2Tasks) {
      drvApplyCheckboxes_(wsV2Tasks.getRange("B8:B23"), wsV2Tasks.getRange("B8").getFontColor() || "#5B7B94", 11);
    }
    if (wsV2Goals) {
      drvApplyCheckboxes_(wsV2Goals.getRange("B7:B21"), wsV2Goals.getRange("B7").getFontColor() || "#5B7B94", 11);
    }
    drvBakeAssetsAsCellImages_(ss, fileName, imageCache);
    SpreadsheetApp.flush();
    return;
  }

  // Nhánh 2: Mobile Portrait (cả V2 #121-#130 lẫn V1 #01-#120)
  if (wsMobWk) {
    drvApplyCheckboxes_(wsMobWk.getRange("C21:I35"), wsMobWk.getRange("C21").getFontColor() || "#5B7B94", 13);
    if (wsMobDt) {
      drvApplyCheckboxes_(wsMobDt.getRange("B16:B30"), wsMobDt.getRange("B16").getFontColor() || "#5B7B94", 13);
    }
    if (wsMobGo) {
      drvApplyCheckboxes_(wsMobGo.getRange("B11:B22"), wsMobGo.getRange("B11").getFontColor() || "#5B7B94", 13);
    }
    drvBakeAssetsAsCellImages_(ss, fileName, imageCache);
    SpreadsheetApp.flush();
    return;
  }

  // Nhánh 3: Chiikawa Vocabulary Mobile / Desktop (#96-#100)
  if (wsVocabMob) {
    var vmAcc = wsVocabMob.getRange("B2").getBackground() || "#E27192";
    drvConvertBoolRange_(wsVocabMob, "B11:E11", vmAcc);
    drvConvertBoolRange_(wsVocabMob, "B15:B64", vmAcc);
    if (wsVocabPrac) drvConvertBoolRange_(wsVocabPrac, "B6:B10", wsVocabPrac.getRange("B2").getBackground() || vmAcc);
    drvBakeAssetsAsCellImages_(ss, fileName, imageCache);
    SpreadsheetApp.flush();
    return;
  }
  if (wsVocab) {
    var vAcc = wsVocab.getRange("B2").getBackground() || "#E27192";
    drvConvertBoolRange_(wsVocab, "B11:E11", vAcc);
    drvConvertBoolRange_(wsVocab, "H15:L114", vAcc);
    if (wsVocabPrac) drvConvertBoolRange_(wsVocabPrac, "B10:B14", wsVocabPrac.getRange("B2").getBackground() || vAcc);
    drvBakeAssetsAsCellImages_(ss, fileName, imageCache);
    SpreadsheetApp.flush();
    return;
  }

  // Nhánh 4: Version 1 Desktop Habit Tracker (#01-#120)
  if (wsV1Tracker) {
    var fbAcc = wsV1Tracker.getRange("B14").getBackground() || "#C88E8E";
    drvApplyWeeklyCheckboxes_(wsV1Tracker, "C17:AG36", DRV_V1_WEEK_RANGES, DRV_V1_WEEK_SAMPLES, fbAcc, 10);
    var maxR = wsV1Tracker.getMaxRows();
    if (maxR >= 54 && String(wsV1Tracker.getRange("B47").getValue() || "").toUpperCase().indexOf("WEEKLY") !== -1) {
      drvConvertBoolRange_(wsV1Tracker, "C48:AG54", fbAcc);
    }
    if (maxR >= 46 && String(wsV1Tracker.getRange("B39").getValue() || "").toUpperCase().indexOf("WEEKLY") !== -1) {
      drvConvertBoolRange_(wsV1Tracker, "G41:AC46", fbAcc);
    }
  }
  if (wsV1Dt) {
    drvApplyCheckboxes_(wsV1Dt.getRange("B9:B28"), wsV1Dt.getRange("B2").getBackground() || "#B57A7A", 10);
  }
  if (wsV1Yg) {
    drvApplyCheckboxes_(wsV1Yg.getRange("B6:B25"), wsV1Yg.getRange("B2").getBackground() || "#B57A7A", 10);
  }

  drvBakeAssetsAsCellImages_(ss, fileName, imageCache);
  SpreadsheetApp.flush();
}

function drvApplyCheckboxes_(rng, accent, fontSize) {
  var vals = rng.getValues();
  rng.insertCheckboxes()
    .setValues(vals)
    .setFontColor(accent)
    .setFontSize(fontSize || 10)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");
}

function drvApplyWeeklyCheckboxes_(sheet, fullA1, weekRanges, sampleCells, fallbackAccent, fontSize) {
  var gridRng = sheet.getRange(fullA1);
  var gridVals = gridRng.getValues();
  gridRng.insertCheckboxes()
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle")
    .setFontSize(fontSize || 10);

  for (var w = 0; w < weekRanges.length; w++) {
    var col = sheet.getRange(sampleCells[w]).getFontColor();
    if (!col || col === "#000000" || col.toLowerCase() === "#ffffff") {
      col = fallbackAccent;
    }
    sheet.getRange(weekRanges[w]).setFontColor(col);
  }
  gridRng.setValues(gridVals);
}

function drvConvertBoolRange_(sheet, a1Range, accent) {
  var rng = sheet.getRange(a1Range);
  var vals = rng.getValues();
  var r0 = rng.getRow();
  var c0 = rng.getColumn();
  var a1s = [];
  for (var r = 0; r < vals.length; r++) {
    for (var c = 0; c < vals[r].length; c++) {
      if (typeof vals[r][c] === "boolean") {
        a1s.push(drvColToLetter_(c0 + c) + (r0 + r));
      }
    }
  }
  if (a1s.length === 0) return;
  sheet.getRangeList(a1s)
    .insertCheckboxes()
    .setFontColor(accent)
    .setFontSize(10)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");
  rng.setValues(vals);
}

// ============================================================================
//  TIỆN ÍCH THƯ MỤC & XUẤT MARKDOWN `/copy`
// ============================================================================
function drvResolveOutputFolder_(srcFolder) {
  if (OUTPUT_FOLDER_ID) {
    return DriveApp.getFolderById(OUTPUT_FOLDER_ID);
  }
  var subs = srcFolder.getFoldersByName(DRV_OUTPUT_SUBFOLDER);
  if (subs.hasNext()) return subs.next();
  return srcFolder.createFolder(DRV_OUTPUT_SUBFOLDER);
}

function drvIndexExistingSheets_(folder) {
  var map = {};
  var files = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
  while (files.hasNext()) {
    var f = files.next();
    map[f.getName()] = f.getId();
  }
  return map;
}

function drvBuildMarkdownTable_(sheetMap) {
  var names = Object.keys(sheetMap).sort(function (a, b) {
    return a.localeCompare(b, "en", { numeric: true });
  });
  var lines = [
    "| # | Template Name | 1-Click Google Sheets Copy Link |",
    "|---|---|---|"
  ];
  for (var i = 0; i < names.length; i++) {
    var nm = names[i];
    var id = sheetMap[nm];
    var m = nm.match(/^(\d+)_(.+)$/);
    var num = m ? "**" + m[1] + "**" : String(i + 1);
    var pretty = m ? m[2].replace(/_/g, " ") : nm;
    var url = "https://docs.google.com/spreadsheets/d/" + id + "/copy";
    lines.push("| " + num + " | **" + pretty + "** | [Make a Copy](" + url + ") |");
  }
  return lines.join("\n") + "\n";
}

function drvSaveMarkdownToFolder_(folder, fileName, content) {
  var existing = folder.getFilesByName(fileName);
  if (existing.hasNext()) {
    existing.next().setContent(content);
  } else {
    folder.createFile(fileName, content, MimeType.PLAIN_TEXT);
  }
}

function drvColToLetter_(col) {
  var s = "";
  while (col > 0) {
    var rem = (col - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    col = Math.floor((col - 1) / 26);
  }
  return s;
}
