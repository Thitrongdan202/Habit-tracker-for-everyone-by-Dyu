// ===================== CẤU HÌNH NHANH (CHỈ SỬA Ở ĐÂY) =====================
var HT_GITHUB_BRANCH = "main";           // Nhánh GitHub nguồn ảnh chính thức
var HT_LOCK_WAIT_MS  = 3000;             // Chờ khóa tài liệu tối đa 3000ms khi tick nhiều ô liên tiếp
var HT_FONT_FAMILY   = "Be Vietnam Pro"; // Font tiếng Việt cho các mẫu Version 1
// ==========================================================================
//  HABIT & FOCUS TRACKER — 1-CLICK SETUP & SAFE MULTI-PERIOD AUTO-SAVE (V1 & V2)
//  Tự động nhận diện 100% cả 5 bố cục Google Sheets (130 templates):
//    - Version 2 Desktop (`Monthly Studio`, `Focus & Tasks`, `Yearly Goals`, `Yearly Heatmap`, #121-#130)
//    - Version 2 & 1 Mobile (`📱 Tuần Này`, `📝 Việc Hôm Nay`, `🎯 Mục Tiêu & Thành Tựu`, #01-#130)
//    - Version 1 Desktop Habit Tracker (`#01-#120`) & Chiikawa Vocabulary (`#96-#100`)
//  HƯỚNG DẪN CÀI ĐẶT:
//    1. Mở Google Sheets -> Tiện ích mở rộng (Extensions) -> Apps Script.
//    2. Dán toàn bộ code này -> Lưu (Ctrl+S) -> chọn hàm `setupHabitTracker` -> bấm Run (Chạy).
//    3. (Tùy chọn cho V2) Thêm tệp `gs_v2_pomodoro_sidebar.gs` vào cùng dự án để có menu `Habit Studio` & Đồng hồ Focus.
// ==========================================================================

var HT_CALC_SHEET   = "_Calc";
var HT_DB_SHEET     = "_Database";
var HT_ASSETS_SHEET = "_Assets";

// Tọa độ khóa lưu trạng thái trong `_Calc`
var HT_V1_KEY_MONTH_CELL = "AN2";  // V1 Desktop: YYYY-MM
var HT_V1_KEY_YEAR_CELL  = "AN3";  // V1 Desktop: YYYY
var HT_V1_KEY_DAILY_CELL = "AN12"; // V1 Desktop: YYYY-MM-DD

var HT_V2_KEY_MONTH_CELL = "C16";  // V2 Desktop: YYYY-MM (ô giá trị sạch, không đụng công thức C15)
var HT_V2_KEY_DAILY_CELL = "BA17"; // V2 Desktop: YYYY-MM-DD (ô trống an toàn ngoài vùng công thức B18:AF33)
var HT_V2_KEY_YEAR_CELL  = "BA18"; // V2 Desktop: YYYY (ô trống an toàn)

var HT_N_HABITS_V2_DESK = 16;
var HT_N_TASKS_V2_DESK  = 16;
var HT_N_GOALS_V2_DESK  = 15;

var HT_N_HABITS_V1_DESK = 20;
var HT_N_GOALS_V1_DESK  = 20;
var HT_N_TASKS_V1_DESK  = 20;

var HT_N_HABITS_MOB = 15;
var HT_N_GOALS_MOB  = 12;
var HT_N_TASKS_MOB  = 15;

var HT_MONTHS = {
  january: 1, february: 2, march: 3, april: 4, may: 5, june: 6,
  july: 7, august: 8, september: 9, october: 10, november: 11, december: 12
};

var HT_V1_WEEK_RANGES  = ["C17:I36", "J17:P36", "Q17:W36", "X17:AD36", "AE17:AG36"];
var HT_V1_WEEK_SAMPLES = ["C17", "J17", "Q17", "X17", "AE17"];
var HT_V2_WEEK_RANGES  = ["C18:I33", "J18:P33", "Q18:W33", "X18:AD33", "AE18:AG33"];
var HT_V2_WEEK_SAMPLES = ["C18", "J18", "Q18", "X18", "AE18"];

function htIsV2DesktopWorkbook_(ss) {
  return !!ss.getSheetByName("Monthly Studio");
}

function htIsMobilePortraitWorkbook_(ss) {
  return !!htFindSheetContaining_(ss, "Tuần Này");
}

function htIsVocabDesktopWorkbook_(ss) {
  return !!htFindSheetContaining_(ss, "Kho Từ Vựng");
}

function htIsVocabMobileWorkbook_(ss) {
  return !!htFindSheetContaining_(ss, "Học Từ Hôm Nay");
}

/**
 * Hàm chính 1-Click Setup (tự nhận diện V2 Desktop, V2/V1 Mobile, V1 Desktop, Vocab).
 */
function setupHabitTracker() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return;

  htWithDocLock_(function () {
    if (htIsV2DesktopWorkbook_(ss)) {
      htSetupV2Desktop_(ss);
    } else if (htIsVocabMobileWorkbook_(ss)) {
      htSetupVocabMobile_(ss);
    } else if (htIsVocabDesktopWorkbook_(ss)) {
      htSetupVocabDesktop_(ss);
    } else if (htIsMobilePortraitWorkbook_(ss)) {
      htSetupMobilePortrait_(ss);
    } else {
      htSetupV1Desktop_(ss);
    }
  });
}

/**
 * Lưu thủ công toàn bộ dữ liệu Tháng / Tuần / Ngày / Năm hiện đang mở vào `_Database`
 * (có thể gọi trực tiếp hoặc từ menu `Habit Studio` trong `gs_v2_pomodoro_sidebar.gs`).
 */
function saveHabitSnapshotNow() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return false;

  var savedLabel = "";
  htWithDocLock_(function () {
    var wsCalc = ss.getSheetByName(HT_CALC_SHEET);
    var wsDb = ss.getSheetByName(HT_DB_SHEET);
    if (!wsCalc || !wsDb) return;

    if (htIsV2DesktopWorkbook_(ss)) {
      var wsSt = ss.getSheetByName("Monthly Studio");
      var wsTk = ss.getSheetByName("Focus & Tasks");
      var wsGl = ss.getSheetByName("Yearly Goals");
      htInitV2DesktopSnapshot_(ss, wsSt, wsTk, wsGl, true);
      savedLabel = "Version 2 Studio (Tháng, Ngày & Năm)";
    } else if (htIsMobilePortraitWorkbook_(ss)) {
      var wsWk = htFindSheetContaining_(ss, "Tuần Này");
      var wsDt = htFindSheetContaining_(ss, "Việc Hôm Nay");
      var wsGo = htFindSheetContaining_(ss, "Mục Tiêu");
      if (wsWk) {
        var wkSel = wsWk.getRange("B5:F5").getValues()[0];
        var mo = HT_MONTHS[String(wkSel[0] || "").trim().toLowerCase()] || 0;
        var yr = parseInt(wkSel[1], 10) || 0;
        var wk = htParseWeekNum_(wkSel[4]);
        if (mo >= 1 && yr >= 2000 && wk >= 1) {
          var wkKey = htPad4_(yr) + "-" + htPad2_(mo) + "-W" + wk;
          var wkIdx = htBuildColIndex_(wsDb, 1, HT_N_HABITS_MOB);
          htSaveMobileWeekToDb_(ss, wsDb, wkIdx, wkKey, wsWk.getRange("B21:I35").getValues());
          htSafeSetValue_(wsCalc.getRange("E14"), wkKey, true);
        }
      }
      if (wsDt) {
        var dSel = wsDt.getRange("B5:G5").getValues()[0];
        var dd = parseInt(dSel[0], 10) || 0;
        var dm = HT_MONTHS[String(dSel[1] || "").trim().toLowerCase()] || 0;
        var dy = parseInt(dSel[5], 10) || 0;
        if (dd >= 1 && dm >= 1 && dy >= 2000) {
          var dKey = htPad4_(dy) + "-" + htPad2_(dm) + "-" + htPad2_(dd);
          var dtIdx = htBuildColIndex_(wsDb, 32, HT_N_TASKS_MOB);
          htSaveMobileDailyToDb_(wsDb, dtIdx, dKey, wsDt.getRange("B16:G30").getValues(), wsDt.getRange("B33").getValue());
          htSafeSetValue_(wsCalc.getRange("E29"), dKey, true);
        }
      }
      if (wsGo) {
        var gy = parseInt(wsGo.getRange("E3").getValue(), 10) || 0;
        if (gy >= 2000) {
          var gIdx = htBuildColIndex_(wsDb, 23, HT_N_GOALS_MOB);
          htSaveMobileGoalsToDb_(wsDb, gIdx, gy, wsGo.getRange("B11:C22").getValues());
          htSafeSetValue_(wsCalc.getRange("E15"), gy, false);
        }
      }
      savedLabel = "Mobile Portrait (Tuần, Ngày & Năm)";
    } else if (!htIsVocabDesktopWorkbook_(ss) && !htIsVocabMobileWorkbook_(ss)) {
      var v1Tr = htFindV1DesktopTrackerSheet_(ss);
      var v1Dt = htFindSheetContaining_(ss, "Nhiệm Vụ Ngày");
      var v1Yg = htFindSheetContaining_(ss, "Yearly Goals");
      htInitV1DesktopSnapshot_(ss, v1Tr, v1Dt, v1Yg, true);
      savedLabel = "Version 1 Desktop (Tháng, Ngày & Năm)";
    }
    SpreadsheetApp.flush();
  });

  if (savedLabel) {
    ss.toast("Đã lưu an toàn dữ liệu hiện tại vào _Database (" + savedLabel + ").", "Habit Studio", 4);
    return true;
  }
  return false;
}

// ============================================================================
//  SIMPLE TRIGGER `onEdit(e)` — AN TOÀN TUYỆT ĐỐI (V1 & V2, 0 UrlFetchApp/DriveApp/Sidebar)
// ============================================================================
function onEdit(e) {
  if (!e || !e.range || !e.source) return;

  try {
    var row = e.range.getRow();
    var col = e.range.getColumn();

    // Thoát nhanh 0ms: mọi dropdown đổi Tháng / Năm / Ngày / Tuần đều chỉ nằm ở hàng 2..5!
    // Mọi thao tác tick Checkbox thông thường (hàng >= 6) không gọi thêm bất kỳ API nào.
    if (row < 2 || row > 5) return;

    var isCandidate =
      (row === 4 && (col === 19 || col === 22)) ||          // V2 Desktop Monthly Studio: S4 (Tháng), V4 (Năm)
      (row === 4 && col >= 4 && col <= 6) ||                // V2 Desktop Focus & Tasks: D4:F4 (Ngày/Tháng/Năm)
      (row === 3 && col === 8) ||                           // V2 Desktop Yearly Goals: H3 (Năm)
      (col === 2 && (row === 3 || row === 5)) ||            // V1 Desktop Monthly (B3, B5) / Mobile (B5)
      (row === 5 && col >= 3 && col <= 7) ||                // V1 Desktop Daily (D5:F5) / Mobile (C5, F5, G5)
      (row === 2 && col === 9) ||                           // V1 Desktop Yearly Goals (I2)
      (row === 3 && col === 5);                             // Mobile Yearly Goals (E3)
    if (!isCandidate) return;

    var sh = e.range.getSheet();
    var name = sh.getName();
    if (name === HT_CALC_SHEET || name === HT_DB_SHEET || name === HT_ASSETS_SHEET ||
        name.indexOf("Hướng Dẫn") !== -1 || name.indexOf("Tổng Kết") !== -1 ||
        name.indexOf("Yearly Heatmap") !== -1 || name.indexOf("Kho Từ Vựng") !== -1 ||
        name.indexOf("Học Từ Hôm Nay") !== -1 || name.indexOf("Luyện Tập") !== -1 ||
        name.indexOf("Thống Kê") !== -1) {
      return;
    }

    var ss = e.source;

    // --- 1. Version 2 Desktop (`Monthly Studio`, `Focus & Tasks`, `Yearly Goals`) ---
    if (name === "Monthly Studio") {
      if (row === 4 && (col === 19 || col === 22)) {
        htWithDocLock_(function () { htHandleV2MonthlySwitch_(ss, sh); });
      }
      return;
    }
    if (name === "Focus & Tasks") {
      if (row === 4 && col >= 4 && col <= 6) {
        htWithDocLock_(function () { htHandleV2DailyTasksSwitch_(ss, sh); });
      }
      return;
    }
    if (name === "Yearly Goals" && htIsV2DesktopWorkbook_(ss)) {
      if (row === 3 && col === 8) {
        htWithDocLock_(function () { htHandleV2YearlyGoalsSwitch_(ss, sh); });
      }
      return;
    }

    // --- 2. Mobile Portrait (cả Version 2 lẫn Version 1) ---
    if (name.indexOf("Tuần Này") !== -1) {
      if (row === 5 && (col === 2 || col === 3 || col === 6)) {
        htWithDocLock_(function () { htHandleMobileWeekSwitch_(ss, sh); });
      }
      return;
    }
    if (name.indexOf("Việc Hôm Nay") !== -1) {
      if (row === 5 && (col === 2 || col === 3 || col === 7)) {
        htWithDocLock_(function () { htHandleMobileDailyTasksSwitch_(ss, sh); });
      }
      return;
    }
    if (name.indexOf("Mục Tiêu") !== -1) {
      if (row === 3 && col === 5) {
        htWithDocLock_(function () { htHandleMobileGoalsSwitch_(ss, sh); });
      }
      return;
    }

    // --- 3. Version 1 Desktop (`#01-#120`) ---
    if (name.indexOf("Nhiệm Vụ Ngày") !== -1) {
      if (row === 5 && col >= 4 && col <= 6) {
        htWithDocLock_(function () { htHandleV1DailyTasksSwitch_(ss, sh); });
      }
      return;
    }
    if (name.indexOf("Yearly Goals") !== -1) {
      if (row === 2 && col === 9) {
        htWithDocLock_(function () { htHandleV1YearlyGoalsSwitch_(ss, sh); });
      }
      return;
    }
    if (col === 2 && (row === 3 || row === 5)) {
      htWithDocLock_(function () { htHandleV1MonthlySwitch_(ss, sh); });
    }
  } catch (err) {
    // Simple trigger không bao giờ được để crash làm gián đoạn trải nghiệm người dùng
    try {
      Logger.log("onEdit safe catch: " + err);
    } catch (eLog) {}
  }
}

// ============================================================================
//  SETUP HANDLERS CHO TỪNG PHIÊN BẢN
// ============================================================================
function htSetupV2Desktop_(ss) {
  htPolishVisibleSheets_(ss, true);
  var wsSt = ss.getSheetByName("Monthly Studio");
  var wsTk = ss.getSheetByName("Focus & Tasks");
  var wsGl = ss.getSheetByName("Yearly Goals");
  var converted = 0;

  if (wsSt) {
    htApplyWeeklyCheckboxes_(wsSt, "C18:AG33", HT_V2_WEEK_RANGES, HT_V2_WEEK_SAMPLES, "#5B7B94", 11);
    converted++;
  }
  if (wsTk) {
    htApplyPastelCheckboxes_(wsTk.getRange("B8:B23"), wsTk.getRange("B8").getFontColor() || "#5B7B94", 11);
    converted++;
  }
  if (wsGl) {
    htApplyPastelCheckboxes_(wsGl.getRange("B7:B21"), wsGl.getRange("B7").getFontColor() || "#5B7B94", 11);
    converted++;
  }

  htInitV2DesktopSnapshot_(ss, wsSt, wsTk, wsGl, false);
  var baked = htBakeAssetsAsCellImages_(ss);
  var decorBaked = htBakeV2DecorImages_(ss);
  htCleanDuplicateOnEditTriggers_();
  SpreadsheetApp.flush();
  ss.toast(
    "Đã bật Checkbox pastel (" + converted + " bảng), nướng " + (baked + decorBaked) + " ảnh CellImage (gồm Góc Cảm Hứng) & bật lưu tự động!",
    "Habit Studio V2 — Sẵn sàng",
    6
  );
}

function htSetupMobilePortrait_(ss) {
  htPolishVisibleSheets_(ss, true);
  var wsWk = htFindSheetContaining_(ss, "Tuần Này");
  var wsDt = htFindSheetContaining_(ss, "Việc Hôm Nay");
  var wsGo = htFindSheetContaining_(ss, "Mục Tiêu");
  var converted = 0;

  if (wsWk) {
    htApplyPastelCheckboxes_(wsWk.getRange("C21:I35"), wsWk.getRange("C21").getFontColor() || "#5B7B94", 13);
    converted++;
  }
  if (wsDt) {
    htApplyPastelCheckboxes_(wsDt.getRange("B16:B30"), wsDt.getRange("B16").getFontColor() || "#5B7B94", 13);
    converted++;
  }
  if (wsGo) {
    htApplyPastelCheckboxes_(wsGo.getRange("B11:B22"), wsGo.getRange("B11").getFontColor() || "#5B7B94", 13);
    converted++;
  }

  var baked = htBakeAssetsAsCellImages_(ss);
  htCleanDuplicateOnEditTriggers_();
  SpreadsheetApp.flush();
  ss.toast(
    "Đã bật Checkbox pastel (" + converted + " bảng), nướng " + baked + " ảnh CellImage & ẩn lưới cho bản Mobile!",
    "Habit Tracker Mobile — Sẵn sàng",
    6
  );
}

function htSetupVocabDesktop_(ss) {
  htPolishVisibleSheets_(ss, false);
  var wsVocab = htFindSheetContaining_(ss, "Kho Từ Vựng");
  var wsPrac = htFindSheetContaining_(ss, "Luyện Tập");
  var converted = 0;

  if (wsVocab) {
    var acc = wsVocab.getRange("B2").getBackground() || "#E27192";
    htConvertBoolCellsInRange_(wsVocab, "B11:E11", acc);
    htConvertBoolCellsInRange_(wsVocab, "H15:L114", acc);
    converted++;
  }
  if (wsPrac) {
    htConvertBoolCellsInRange_(wsPrac, "B10:B14", wsPrac.getRange("B2").getBackground() || "#E27192");
    converted++;
  }

  htCleanDuplicateOnEditTriggers_();
  SpreadsheetApp.flush();
  ss.toast("Đã bật Checkbox (" + converted + " bảng) & ẩn lưới cho Chiikawa Vocabulary!", "Chiikawa Vocab — Sẵn sàng", 6);
}

function htSetupVocabMobile_(ss) {
  htPolishVisibleSheets_(ss, false);
  var wsMain = htFindSheetContaining_(ss, "Học Từ Hôm Nay");
  var wsPrac = htFindSheetContaining_(ss, "Luyện Tập");
  var converted = 0;

  if (wsMain) {
    var acc = wsMain.getRange("B2").getBackground() || "#E27192";
    htConvertBoolCellsInRange_(wsMain, "B11:E11", acc);
    htConvertBoolCellsInRange_(wsMain, "B15:B64", acc);
    converted++;
  }
  if (wsPrac) {
    htConvertBoolCellsInRange_(wsPrac, "B6:B10", wsPrac.getRange("B2").getBackground() || "#E27192");
    converted++;
  }

  htCleanDuplicateOnEditTriggers_();
  SpreadsheetApp.flush();
  ss.toast("Đã bật Checkbox (" + converted + " bảng) & ẩn lưới cho Chiikawa Mobile Vocab!", "Chiikawa Mobile — Sẵn sàng", 6);
}

function htSetupV1Desktop_(ss) {
  htPolishVisibleSheets_(ss, false);
  var tracker = htFindV1DesktopTrackerSheet_(ss);
  var dt = htFindSheetContaining_(ss, "Nhiệm Vụ Ngày");
  var yg = htFindSheetContaining_(ss, "Yearly Goals");
  var converted = 0;

  if (tracker) {
    var acc = tracker.getRange("B14").getBackground() || "#C88E8E";
    htApplyWeeklyCheckboxes_(tracker, "C17:AG36", HT_V1_WEEK_RANGES, HT_V1_WEEK_SAMPLES, acc, 10);
    converted++;
    var maxR = tracker.getMaxRows();
    if (maxR >= 54 && String(tracker.getRange("B47").getValue() || "").toUpperCase().indexOf("WEEKLY") !== -1) {
      htConvertBoolCellsInRange_(tracker, "C48:AG54", acc);
    }
    if (maxR >= 46 && String(tracker.getRange("B39").getValue() || "").toUpperCase().indexOf("WEEKLY") !== -1) {
      htConvertBoolCellsInRange_(tracker, "G41:AC46", acc);
    }
  }
  if (dt) {
    htApplyPastelCheckboxes_(dt.getRange("B9:B28"), dt.getRange("B2").getBackground() || "#B57A7A", 10);
    converted++;
  }
  if (yg) {
    htApplyPastelCheckboxes_(yg.getRange("B6:B25"), yg.getRange("B2").getBackground() || "#B57A7A", 10);
    converted++;
  }

  htInitV1DesktopSnapshot_(ss, tracker, dt, yg, false);
  var bakedV1 = htBakeAssetsAsCellImages_(ss);
  htCleanDuplicateOnEditTriggers_();
  SpreadsheetApp.flush();
  ss.toast("Đã bật Checkbox Pastel (" + converted + " bảng), nướng " + bakedV1 + " ảnh CellImage & lưu tự động _Database!", "Habit Tracker — Sẵn sàng", 6);
}

// ============================================================================
//  VERSION 2 DESKTOP PERSISTENCE ENGINE (`Monthly Studio`, `Focus & Tasks`, `Yearly Goals`)
// ============================================================================
function htInitV2DesktopSnapshot_(ss, wsSt, wsTk, wsGl, forceOverwrite) {
  var wsCalc = ss.getSheetByName(HT_CALC_SHEET);
  var wsDb = ss.getSheetByName(HT_DB_SHEET);
  if (!wsCalc || !wsDb) return;

  if (wsSt) {
    var mo = HT_MONTHS[String(wsSt.getRange("S4").getValue() || "").trim().toLowerCase()] || 0;
    var yr = parseInt(wsSt.getRange("V4").getValue(), 10) || 0;
    if (mo >= 1 && mo <= 12 && yr >= 2000 && yr <= 2100) {
      var mKey = htPad4_(yr) + "-" + htPad2_(mo);
      htSafeSetValue_(wsCalc.getRange(HT_V2_KEY_MONTH_CELL), mKey, true);
      var mIdx = htBuildColIndex_(wsDb, 1, HT_N_HABITS_V2_DESK);
      if (forceOverwrite || !mIdx.map[mKey]) {
        htSaveV2MonthToDb_(ss, wsDb, mIdx, mKey, wsSt.getRange("B18:AH33").getValues());
      }
    }
  }

  if (wsTk) {
    var dSel = wsTk.getRange("D4:F4").getValues()[0];
    var dd = parseInt(dSel[0], 10) || 0;
    var dm = HT_MONTHS[String(dSel[1] || "").trim().toLowerCase()] || 0;
    var dy = parseInt(dSel[2], 10) || 0;
    if (dd >= 1 && dm >= 1 && dm <= 12 && dy >= 2000 && dy <= 2100) {
      var dKey = htPad4_(dy) + "-" + htPad2_(dm) + "-" + htPad2_(dd);
      htSafeSetValue_(wsCalc.getRange(HT_V2_KEY_DAILY_CELL), dKey, true);
      var dtIdx = htBuildColIndex_(wsDb, 59, HT_N_TASKS_V2_DESK);
      if (forceOverwrite || !dtIdx.map[dKey]) {
        htSaveV2DailyToDb_(wsDb, dtIdx, dKey, wsTk.getRange("B8:F23").getValues(), wsTk.getRange("H21").getValue());
      }
    }
  }

  if (wsGl) {
    var gy = parseInt(wsGl.getRange("H3").getValue(), 10) || 0;
    if (gy >= 2000 && gy <= 2100) {
      htSafeSetValue_(wsCalc.getRange(HT_V2_KEY_YEAR_CELL), gy, false);
      var gIdx = htBuildColIndex_(wsDb, 47, HT_N_GOALS_V2_DESK);
      if (forceOverwrite || !gIdx.map[String(gy)]) {
        htSaveV2GoalsToDb_(wsDb, gIdx, gy, wsGl.getRange("B7:F21").getValues());
      }
    }
  }
}

function htHandleV2MonthlySwitch_(ss, ws) {
  var wsCalc = ss.getSheetByName(HT_CALC_SHEET);
  var wsDb = ss.getSheetByName(HT_DB_SHEET);
  if (!wsCalc || !wsDb) return;

  var oldKey = htKeyStr_(wsCalc.getRange(HT_V2_KEY_MONTH_CELL).getValue());
  var newMo = HT_MONTHS[String(ws.getRange("S4").getValue() || "").trim().toLowerCase()] || 0;
  var newYr = parseInt(ws.getRange("V4").getValue(), 10) || 0;
  if (newMo < 1 || newMo > 12 || newYr < 2000 || newYr > 2100) return;

  var newKey = htPad4_(newYr) + "-" + htPad2_(newMo);
  if (oldKey === newKey) return;

  // Đọc trọn khối B18:AH33 (B=0 Tên, C..AG=1..31 Checkboxes, AH=32 Mục tiêu — không đụng cột công thức AI:AJ)
  var curAll = ws.getRange("B18:AH33").getValues();
  var mIdx = htBuildColIndex_(wsDb, 1, HT_N_HABITS_V2_DESK);

  if (oldKey.length === 7 && oldKey.charAt(4) === "-") {
    htSaveV2MonthToDb_(ss, wsDb, mIdx, oldKey, curAll);
  }

  var srcRow = mIdx.map[newKey] || 0;
  var loadGrid = [];
  var loadedFromDb = false;

  if (srcRow > 0) {
    loadedFromDb = true;
    var srcBlock = wsDb.getRange(srcRow, 1, HT_N_HABITS_V2_DESK, 35).getValues();
    var loadNames = [];
    var loadGoals = [];
    var hasAnyName = false;
    for (var r = 0; r < HT_N_HABITS_V2_DESK; r++) {
      var nm = srcBlock[r][2];
      var gl = srcBlock[r][3];
      if (String(nm || "").trim() !== "") hasAnyName = true;
      loadNames.push([nm]);
      loadGoals.push([gl]);
      var rowOut = [];
      for (var d = 0; d < 31; d++) rowOut.push(htIsChecked_(srcBlock[r][4 + d]));
      loadGrid.push(rowOut);
    }
    if (hasAnyName) {
      htSafeSetValues_(ws.getRange("B18:B33"), loadNames);
      htSafeSetValues_(ws.getRange("AH18:AH33"), loadGoals);
    }
    htSafeSetValues_(ws.getRange("C18:AG33"), loadGrid);
  } else {
    for (var r2 = 0; r2 < HT_N_HABITS_V2_DESK; r2++) {
      var blankRow = [];
      for (var d2 = 0; d2 < 31; d2++) blankRow.push(false);
      loadGrid.push(blankRow);
    }
    htSafeSetValues_(ws.getRange("C18:AG33"), loadGrid);
  }

  htSafeSetValue_(wsCalc.getRange(HT_V2_KEY_MONTH_CELL), newKey, true);
  ss.toast(
    "Đã lưu " + (oldKey || "tháng cũ") + " -> " +
    (loadedFromDb ? "mở dữ liệu tháng " + newKey : "tạo tháng mới " + newKey),
    "Monthly Studio",
    3
  );
}

function htSaveV2MonthToDb_(ss, wsDb, mIdx, saveKey, curAll) {
  var rawBlock = [];
  for (var r = 0; r < HT_N_HABITS_V2_DESK; r++) {
    var row = [saveKey, r + 1, curAll[r][0], curAll[r][32]];
    for (var d = 0; d < 31; d++) row.push(htIsChecked_(curAll[r][1 + d]));
    rawBlock.push(row);
  }
  var dstRow = mIdx.map[saveKey] || 0;
  if (dstRow === 0) {
    dstRow = mIdx.nextRow;
    mIdx.map[saveKey] = dstRow;
    mIdx.nextRow += HT_N_HABITS_V2_DESK;
  }
  wsDb.getRange(dstRow, 1, HT_N_HABITS_V2_DESK, 1).setNumberFormat("@");
  wsDb.getRange(dstRow, 1, HT_N_HABITS_V2_DESK, 35).setValues(rawBlock);

  var yr = parseInt(saveKey.substring(0, 4), 10);
  var mo = parseInt(saveKey.substring(5, 7), 10);
  var dimDays = new Date(yr, mo, 0).getDate();

  var activeRows = [];
  var totalDone = 0;
  var totalGoal = 0;
  var bestStreak = 0;
  for (var i = 0; i < HT_N_HABITS_V2_DESK; i++) {
    if (String(curAll[i][0] || "").trim() !== "") {
      activeRows.push(i);
      var gVal = Number(curAll[i][32]);
      totalGoal += (gVal > 0) ? Math.min(gVal, dimDays) : dimDays;
      var run = 0;
      for (var k = 0; k < dimDays; k++) {
        if (htIsChecked_(curAll[i][1 + k])) {
          totalDone++;
          run++;
          if (run > bestStreak) bestStreak = run;
        } else {
          run = 0;
        }
      }
    }
  }

  var grownDays = 0;
  var perfectDays = 0;
  var thr3 = htGetGrownThreshold_(ss);
  if (activeRows.length > 0) {
    for (var dayIdx = 0; dayIdx < dimDays; dayIdx++) {
      var doneDay = 0;
      for (var a = 0; a < activeRows.length; a++) {
        if (htIsChecked_(curAll[activeRows[a]][1 + dayIdx])) doneDay++;
      }
      var pct = doneDay / activeRows.length;
      if (pct >= thr3 - 1e-6) grownDays++;
      if (pct >= 0.999) perfectDays++;
    }
  }

  var overall = totalGoal > 0 ? Math.min(1, totalDone / totalGoal) : 0;
  var sumIdx = htBuildColIndex_(wsDb, 37, 1);
  var sRow = sumIdx.map[saveKey] || sumIdx.nextRow;
  wsDb.getRange(sRow, 37).setNumberFormat("@");
  wsDb.getRange(sRow, 37, 1, 9).setValues([[saveKey, yr, mo, totalDone, totalGoal, overall, grownDays, perfectDays, bestStreak]]);
}

function htSaveV2DailyToDb_(wsDb, dtIdx, saveKey, curTasks, curNote) {
  var block = [];
  for (var r = 0; r < HT_N_TASKS_V2_DESK; r++) {
    block.push([
      saveKey, r + 1, htIsChecked_(curTasks[r][0]), curTasks[r][1], curTasks[r][2],
      curTasks[r][3], curTasks[r][4], (r === 0 ? curNote : "")
    ]);
  }
  var dstR = dtIdx.map[saveKey] || dtIdx.nextRow;
  if (!dtIdx.map[saveKey]) {
    dtIdx.map[saveKey] = dstR;
    dtIdx.nextRow += HT_N_TASKS_V2_DESK;
  }
  wsDb.getRange(dstR, 59, HT_N_TASKS_V2_DESK, 1).setNumberFormat("@");
  wsDb.getRange(dstR, 59, HT_N_TASKS_V2_DESK, 8).setValues(block);
}

function htHandleV2DailyTasksSwitch_(ss, ws) {
  var wsCalc = ss.getSheetByName(HT_CALC_SHEET);
  var wsDb = ss.getSheetByName(HT_DB_SHEET);
  if (!wsCalc || !wsDb) return;

  var sel = ws.getRange("D4:F4").getValues()[0];
  var oldKey = htKeyStr_(wsCalc.getRange(HT_V2_KEY_DAILY_CELL).getValue());
  var newDay = parseInt(sel[0], 10) || 0;
  var newMo = HT_MONTHS[String(sel[1] || "").trim().toLowerCase()] || 0;
  var newYr = parseInt(sel[2], 10) || 0;
  if (newDay < 1 || newMo < 1 || newMo > 12 || newYr < 2000 || newYr > 2100) return;

  var maxDay = new Date(newYr, newMo, 0).getDate();
  if (newDay > maxDay) {
    newDay = maxDay;
    htSafeSetValue_(ws.getRange("D4"), newDay, false);
  }
  var newKey = htPad4_(newYr) + "-" + htPad2_(newMo) + "-" + htPad2_(newDay);
  if (oldKey === newKey) return;

  var dtIdx = htBuildColIndex_(wsDb, 59, HT_N_TASKS_V2_DESK);
  if (oldKey.length === 10) {
    htSaveV2DailyToDb_(wsDb, dtIdx, oldKey, ws.getRange("B8:F23").getValues(), ws.getRange("H21").getValue());
  }

  var srcR = dtIdx.map[newKey] || 0;
  var loadTasks = [];
  var loadNote = "";
  if (srcR > 0) {
    var srcArr = wsDb.getRange(srcR, 59, HT_N_TASKS_V2_DESK, 8).getValues();
    for (var i = 0; i < HT_N_TASKS_V2_DESK; i++) {
      loadTasks.push([htIsChecked_(srcArr[i][2]), srcArr[i][3], srcArr[i][4], srcArr[i][5], srcArr[i][6]]);
    }
    loadNote = srcArr[0][7];
  } else {
    for (var j = 0; j < HT_N_TASKS_V2_DESK; j++) loadTasks.push([false, "", "", "", ""]);
  }

  htSafeSetValues_(ws.getRange("B8:F23"), loadTasks);
  htSafeSetValue_(ws.getRange("H21"), loadNote, false);
  htSafeSetValue_(wsCalc.getRange(HT_V2_KEY_DAILY_CELL), newKey, true);
  ss.toast(
    "Đã lưu ngày " + (oldKey || "cũ") + " -> " + (srcR > 0 ? "mở ngày " + newKey : "tạo ngày mới " + newKey),
    "Focus & Tasks",
    3
  );
}

function htSaveV2GoalsToDb_(wsDb, gIdx, saveYr, curYG) {
  var ygBlock = [];
  var gDone = 0;
  var gTot = 0;
  for (var r = 0; r < HT_N_GOALS_V2_DESK; r++) {
    var chk = htIsChecked_(curYG[r][0]);
    var gTxt = curYG[r][1];
    if (String(gTxt || "").trim() !== "") {
      gTot++;
      if (chk) gDone++;
    }
    ygBlock.push([saveYr, r + 1, chk, gTxt, curYG[r][2], curYG[r][3], curYG[r][4]]);
  }
  var key = String(saveYr);
  var dstR = gIdx.map[key] || gIdx.nextRow;
  if (!gIdx.map[key]) {
    gIdx.map[key] = dstR;
    gIdx.nextRow += HT_N_GOALS_V2_DESK;
  }
  wsDb.getRange(dstR, 47, HT_N_GOALS_V2_DESK, 7).setValues(ygBlock);

  var sIdx = htBuildColIndex_(wsDb, 55, 1);
  var sR = sIdx.map[key] || sIdx.nextRow;
  wsDb.getRange(sR, 55, 1, 3).setValues([[saveYr, gDone, gTot]]);
}

function htHandleV2YearlyGoalsSwitch_(ss, ws) {
  var wsCalc = ss.getSheetByName(HT_CALC_SHEET);
  var wsDb = ss.getSheetByName(HT_DB_SHEET);
  if (!wsCalc || !wsDb) return;

  var oldYr = parseInt(wsCalc.getRange(HT_V2_KEY_YEAR_CELL).getValue(), 10) || 0;
  var newYr = parseInt(ws.getRange("H3").getValue(), 10) || 0;
  if (newYr < 2000 || newYr > 2100 || oldYr === newYr) return;

  var gIdx = htBuildColIndex_(wsDb, 47, HT_N_GOALS_V2_DESK);
  if (oldYr >= 2000) {
    htSaveV2GoalsToDb_(wsDb, gIdx, oldYr, ws.getRange("B7:F21").getValues());
  }

  var srcR = gIdx.map[String(newYr)] || 0;
  var loadYG = [];
  if (srcR > 0) {
    var srcBlock = wsDb.getRange(srcR, 47, HT_N_GOALS_V2_DESK, 7).getValues();
    for (var i = 0; i < HT_N_GOALS_V2_DESK; i++) {
      loadYG.push([htIsChecked_(srcBlock[i][2]), srcBlock[i][3], srcBlock[i][4], srcBlock[i][5], srcBlock[i][6]]);
    }
  } else {
    for (var j = 0; j < HT_N_GOALS_V2_DESK; j++) loadYG.push([false, "", "", "", ""]);
  }

  htSafeSetValues_(ws.getRange("B7:F21"), loadYG);
  htSafeSetValue_(wsCalc.getRange(HT_V2_KEY_YEAR_CELL), newYr, false);
  ss.toast(
    "Đã lưu Mục tiêu năm " + (oldYr || "cũ") + " -> " + (srcR > 0 ? "mở năm " + newYr : "tạo năm mới " + newYr),
    "Yearly Goals",
    3
  );
}

// ============================================================================
//  VERSION 1 DESKTOP PERSISTENCE ENGINE (`#01-#120`, TƯƠNG THÍCH NGƯỢC 100%)
// ============================================================================
function htInitV1DesktopSnapshot_(ss, tracker, dt, yg, forceOverwrite) {
  var wsCalc = ss.getSheetByName(HT_CALC_SHEET);
  var wsDb = ss.getSheetByName(HT_DB_SHEET);
  if (!wsCalc || !wsDb) return;

  if (tracker) {
    var sel = tracker.getRange("B3:B5").getValues();
    var mo = HT_MONTHS[String(sel[0][0] || "").trim().toLowerCase()] || 0;
    var yr = parseInt(sel[2][0], 10) || 0;
    if (mo >= 1 && mo <= 12 && yr >= 2000 && yr <= 2100) {
      var mKey = htPad4_(yr) + "-" + htPad2_(mo);
      htSafeSetValue_(wsCalc.getRange(HT_V1_KEY_MONTH_CELL), mKey, true);
      var mIdx = htBuildColIndex_(wsDb, 1, HT_N_HABITS_V1_DESK);
      if (forceOverwrite || !mIdx.map[mKey]) {
        htSaveV1MonthToDb_(ss, wsDb, mIdx, mKey, tracker.getRange("B17:AI36").getValues());
      }
    }
  }

  if (dt) {
    var dSel = dt.getRange("D5:F5").getValues()[0];
    var dd = parseInt(dSel[0], 10) || 0;
    var dm = HT_MONTHS[String(dSel[1] || "").trim().toLowerCase()] || 0;
    var dy = parseInt(dSel[2], 10) || 0;
    if (dd >= 1 && dm >= 1 && dm <= 12 && dy >= 2000 && dy <= 2100) {
      var dKey = htPad4_(dy) + "-" + htPad2_(dm) + "-" + htPad2_(dd);
      htSafeSetValue_(wsCalc.getRange(HT_V1_KEY_DAILY_CELL), dKey, true);
      var dtIdx = htBuildColIndex_(wsDb, 59, HT_N_TASKS_V1_DESK);
      if (forceOverwrite || !dtIdx.map[dKey]) {
        htSaveV1DailyToDb_(wsDb, dtIdx, dKey, dt.getRange("B9:F28").getValues(), dt.getRange("B31").getValue());
      }
    }
  }

  if (yg) {
    var yYr = parseInt(yg.getRange("I2").getValue(), 10) || 0;
    if (yYr >= 2000 && yYr <= 2100) {
      htSafeSetValue_(wsCalc.getRange(HT_V1_KEY_YEAR_CELL), yYr, false);
      var gIdx = htBuildColIndex_(wsDb, 47, HT_N_GOALS_V1_DESK);
      if (forceOverwrite || !gIdx.map[String(yYr)]) {
        htSaveV1GoalsToDb_(wsDb, gIdx, yYr, yg.getRange("B6:F25").getValues());
      }
    }
  }
}

function htHandleV1MonthlySwitch_(ss, ws) {
  var wsCalc = ss.getSheetByName(HT_CALC_SHEET);
  var wsDb = ss.getSheetByName(HT_DB_SHEET);
  if (!wsCalc || !wsDb) return;

  var sel = ws.getRange("B3:B5").getValues();
  var oldKey = htKeyStr_(wsCalc.getRange(HT_V1_KEY_MONTH_CELL).getValue());
  var newMo = HT_MONTHS[String(sel[0][0] || "").trim().toLowerCase()] || 0;
  var newYr = parseInt(sel[2][0], 10) || 0;
  if (newMo < 1 || newMo > 12 || newYr < 2000 || newYr > 2100) return;

  var newKey = htPad4_(newYr) + "-" + htPad2_(newMo);
  if (oldKey === newKey) return;

  var curAll = ws.getRange("B17:AI36").getValues();
  var mIdx = htBuildColIndex_(wsDb, 1, HT_N_HABITS_V1_DESK);
  if (oldKey.length === 7 && oldKey.charAt(4) === "-") {
    htSaveV1MonthToDb_(ss, wsDb, mIdx, oldKey, curAll);
  }

  var srcRow = mIdx.map[newKey] || 0;
  var loadGrid = [];
  var loadedFromDb = false;

  if (srcRow > 0) {
    loadedFromDb = true;
    var srcBlock = wsDb.getRange(srcRow, 1, HT_N_HABITS_V1_DESK, 35).getValues();
    var loadNames = [];
    var loadGoals = [];
    var hasAnyName = false;
    for (var r = 0; r < HT_N_HABITS_V1_DESK; r++) {
      var nm = srcBlock[r][2];
      var gl = srcBlock[r][3];
      if (String(nm || "").trim() !== "") hasAnyName = true;
      loadNames.push([nm]);
      loadGoals.push([gl]);
      var rowOut = [];
      for (var d = 0; d < 31; d++) rowOut.push(htIsChecked_(srcBlock[r][4 + d]));
      loadGrid.push(rowOut);
    }
    if (hasAnyName) {
      htSafeSetValues_(ws.getRange("B17:B36"), loadNames);
      htSafeSetValues_(ws.getRange("AI17:AI36"), loadGoals);
    }
    htSafeSetValues_(ws.getRange("C17:AG36"), loadGrid);
  } else {
    for (var r2 = 0; r2 < HT_N_HABITS_V1_DESK; r2++) {
      var blankRow = [];
      for (var d2 = 0; d2 < 31; d2++) blankRow.push(false);
      loadGrid.push(blankRow);
    }
    htSafeSetValues_(ws.getRange("C17:AG36"), loadGrid);
  }

  htSafeSetValue_(wsCalc.getRange(HT_V1_KEY_MONTH_CELL), newKey, true);
  ss.toast("Đã lưu " + (oldKey || "tháng cũ") + " -> " + (loadedFromDb ? "mở tháng " + newKey : "tạo tháng mới " + newKey), "Đồng bộ Tháng", 3);
}

function htSaveV1MonthToDb_(ss, wsDb, mIdx, saveKey, curAll) {
  var rawBlock = [];
  for (var r = 0; r < HT_N_HABITS_V1_DESK; r++) {
    var row = [saveKey, r + 1, curAll[r][0], curAll[r][33]];
    for (var d = 0; d < 31; d++) row.push(htIsChecked_(curAll[r][1 + d]));
    rawBlock.push(row);
  }
  var dstRow = mIdx.map[saveKey] || 0;
  if (dstRow === 0) {
    dstRow = mIdx.nextRow;
    mIdx.map[saveKey] = dstRow;
    mIdx.nextRow += HT_N_HABITS_V1_DESK;
  }
  wsDb.getRange(dstRow, 1, HT_N_HABITS_V1_DESK, 1).setNumberFormat("@");
  wsDb.getRange(dstRow, 1, HT_N_HABITS_V1_DESK, 35).setValues(rawBlock);

  var yr = parseInt(saveKey.substring(0, 4), 10);
  var mo = parseInt(saveKey.substring(5, 7), 10);
  var dimDays = new Date(yr, mo, 0).getDate();
  var activeRows = [];
  var totalDone = 0;
  var totalGoal = 0;
  var bestStreak = 0;
  for (var i = 0; i < HT_N_HABITS_V1_DESK; i++) {
    if (String(curAll[i][0] || "").trim() !== "") {
      activeRows.push(i);
      var gVal = Number(curAll[i][33]);
      totalGoal += (gVal > 0) ? Math.min(gVal, dimDays) : dimDays;
      var run = 0;
      for (var k = 0; k < dimDays; k++) {
        if (htIsChecked_(curAll[i][1 + k])) {
          totalDone++;
          run++;
          if (run > bestStreak) bestStreak = run;
        } else {
          run = 0;
        }
      }
    }
  }
  var grownDays = 0;
  var perfectDays = 0;
  var thr3 = htGetGrownThreshold_(ss);
  if (activeRows.length > 0) {
    for (var dayIdx = 0; dayIdx < dimDays; dayIdx++) {
      var doneDay = 0;
      for (var a = 0; a < activeRows.length; a++) {
        if (htIsChecked_(curAll[activeRows[a]][1 + dayIdx])) doneDay++;
      }
      var pct = doneDay / activeRows.length;
      if (pct >= thr3 - 1e-6) grownDays++;
      if (pct >= 0.999) perfectDays++;
    }
  }
  var overall = totalGoal > 0 ? Math.min(1, totalDone / totalGoal) : 0;
  var sumIdx = htBuildColIndex_(wsDb, 37, 1);
  var sRow = sumIdx.map[saveKey] || sumIdx.nextRow;
  wsDb.getRange(sRow, 37).setNumberFormat("@");
  wsDb.getRange(sRow, 37, 1, 9).setValues([[saveKey, yr, mo, totalDone, totalGoal, overall, grownDays, perfectDays, bestStreak]]);
}

function htSaveV1GoalsToDb_(wsDb, gIdx, saveYr, curYG) {
  var ygBlock = [];
  var gDone = 0;
  var gTot = 0;
  for (var r = 0; r < HT_N_GOALS_V1_DESK; r++) {
    var chk = htIsChecked_(curYG[r][0]);
    var gTxt = curYG[r][1];
    if (String(gTxt || "").trim() !== "") {
      gTot++;
      if (chk) gDone++;
    }
    ygBlock.push([saveYr, r + 1, chk, gTxt, curYG[r][2], curYG[r][3], curYG[r][4]]);
  }
  var key = String(saveYr);
  var dstR = gIdx.map[key] || gIdx.nextRow;
  if (!gIdx.map[key]) {
    gIdx.map[key] = dstR;
    gIdx.nextRow += HT_N_GOALS_V1_DESK;
  }
  wsDb.getRange(dstR, 47, HT_N_GOALS_V1_DESK, 7).setValues(ygBlock);
  var sIdx = htBuildColIndex_(wsDb, 55, 1);
  var sR = sIdx.map[key] || sIdx.nextRow;
  wsDb.getRange(sR, 55, 1, 3).setValues([[saveYr, gDone, gTot]]);
}

function htHandleV1YearlyGoalsSwitch_(ss, ws) {
  var wsCalc = ss.getSheetByName(HT_CALC_SHEET);
  var wsDb = ss.getSheetByName(HT_DB_SHEET);
  if (!wsCalc || !wsDb) return;

  var oldYr = parseInt(wsCalc.getRange(HT_V1_KEY_YEAR_CELL).getValue(), 10) || 0;
  var newYr = parseInt(ws.getRange("I2").getValue(), 10) || 0;
  if (newYr < 2000 || newYr > 2100 || oldYr === newYr) return;

  var gIdx = htBuildColIndex_(wsDb, 47, HT_N_GOALS_V1_DESK);
  if (oldYr >= 2000) {
    htSaveV1GoalsToDb_(wsDb, gIdx, oldYr, ws.getRange("B6:F25").getValues());
  }
  var srcR = gIdx.map[String(newYr)] || 0;
  var loadYG = [];
  if (srcR > 0) {
    var srcBlock = wsDb.getRange(srcR, 47, HT_N_GOALS_V1_DESK, 7).getValues();
    for (var i = 0; i < HT_N_GOALS_V1_DESK; i++) {
      loadYG.push([htIsChecked_(srcBlock[i][2]), srcBlock[i][3], srcBlock[i][4], srcBlock[i][5], srcBlock[i][6]]);
    }
  } else {
    for (var j = 0; j < HT_N_GOALS_V1_DESK; j++) loadYG.push([false, "", "", "", ""]);
  }
  htSafeSetValues_(ws.getRange("B6:F25"), loadYG);
  htSafeSetValue_(wsCalc.getRange(HT_V1_KEY_YEAR_CELL), newYr, false);
  ss.toast("Đã lưu Mục tiêu năm " + oldYr + " -> " + (srcR > 0 ? "mở năm " + newYr : "tạo năm mới " + newYr), "Đồng bộ Năm", 3);
}

function htSaveV1DailyToDb_(wsDb, dtIdx, saveKey, curTasks, curNote) {
  var block = [];
  for (var r = 0; r < HT_N_TASKS_V1_DESK; r++) {
    block.push([saveKey, r + 1, htIsChecked_(curTasks[r][0]), curTasks[r][1], curTasks[r][2], curTasks[r][3], curTasks[r][4], (r === 0 ? curNote : "")]);
  }
  var dstR = dtIdx.map[saveKey] || dtIdx.nextRow;
  if (!dtIdx.map[saveKey]) {
    dtIdx.map[saveKey] = dstR;
    dtIdx.nextRow += HT_N_TASKS_V1_DESK;
  }
  wsDb.getRange(dstR, 59, HT_N_TASKS_V1_DESK, 1).setNumberFormat("@");
  wsDb.getRange(dstR, 59, HT_N_TASKS_V1_DESK, 8).setValues(block);
}

function htHandleV1DailyTasksSwitch_(ss, ws) {
  var wsCalc = ss.getSheetByName(HT_CALC_SHEET);
  var wsDb = ss.getSheetByName(HT_DB_SHEET);
  if (!wsCalc || !wsDb) return;

  var sel = ws.getRange("D5:F5").getValues()[0];
  var oldKey = htKeyStr_(wsCalc.getRange(HT_V1_KEY_DAILY_CELL).getValue());
  var newDay = parseInt(sel[0], 10) || 0;
  var newMo = HT_MONTHS[String(sel[1] || "").trim().toLowerCase()] || 0;
  var newYr = parseInt(sel[2], 10) || 0;
  if (newDay < 1 || newMo < 1 || newMo > 12 || newYr < 2000 || newYr > 2100) return;

  var maxDay = new Date(newYr, newMo, 0).getDate();
  if (newDay > maxDay) {
    newDay = maxDay;
    htSafeSetValue_(ws.getRange("D5"), newDay, false);
  }
  var newKey = htPad4_(newYr) + "-" + htPad2_(newMo) + "-" + htPad2_(newDay);
  if (oldKey === newKey) return;

  var dtIdx = htBuildColIndex_(wsDb, 59, HT_N_TASKS_V1_DESK);
  if (oldKey.length === 10) {
    htSaveV1DailyToDb_(wsDb, dtIdx, oldKey, ws.getRange("B9:F28").getValues(), ws.getRange("B31").getValue());
  }
  var srcR = dtIdx.map[newKey] || 0;
  var loadTasks = [];
  var loadNote = "";
  if (srcR > 0) {
    var srcArr = wsDb.getRange(srcR, 59, HT_N_TASKS_V1_DESK, 8).getValues();
    for (var i = 0; i < HT_N_TASKS_V1_DESK; i++) {
      loadTasks.push([htIsChecked_(srcArr[i][2]), srcArr[i][3], srcArr[i][4], srcArr[i][5], srcArr[i][6]]);
    }
    loadNote = srcArr[0][7];
  } else {
    for (var j = 0; j < HT_N_TASKS_V1_DESK; j++) loadTasks.push([false, "", "", "", ""]);
  }
  htSafeSetValues_(ws.getRange("B9:F28"), loadTasks);
  htSafeSetValue_(ws.getRange("B31"), loadNote, false);
  htSafeSetValue_(wsCalc.getRange(HT_V1_KEY_DAILY_CELL), newKey, true);
  ss.toast("Đã lưu ngày " + (oldKey || "cũ") + " -> " + (srcR > 0 ? "mở ngày " + newKey : "tạo ngày mới " + newKey), "Nhiệm Vụ Ngày", 3);
}

// ============================================================================
//  MOBILE PORTRAIT PERSISTENCE ENGINE (CẢ V2 #121-#130 & V1 #01-#120)
// ============================================================================
function htParseWeekNum_(raw) {
  var m = String(raw || "").match(/(\d+)/);
  return m ? parseInt(m[1], 10) : 0;
}

function htHandleMobileWeekSwitch_(ss, ws) {
  var wsCalc = ss.getSheetByName(HT_CALC_SHEET);
  var wsDb = ss.getSheetByName(HT_DB_SHEET);
  if (!wsCalc || !wsDb) return;

  var sel = ws.getRange("B5:F5").getValues()[0];
  var oldKey = htKeyStr_(wsCalc.getRange("E14").getValue());
  var newMo = HT_MONTHS[String(sel[0] || "").trim().toLowerCase()] || 0;
  var newYr = parseInt(sel[1], 10) || 0;
  var newWk = htParseWeekNum_(sel[4]);
  if (newMo < 1 || newMo > 12 || newYr < 2000 || newYr > 2100 || newWk < 1 || newWk > 5) return;

  var newKey = htPad4_(newYr) + "-" + htPad2_(newMo) + "-W" + newWk;
  if (oldKey === newKey) return;

  var wkIdx = htBuildColIndex_(wsDb, 1, HT_N_HABITS_MOB);
  var curAll = ws.getRange("B21:I35").getValues();
  if (oldKey.indexOf("-W") !== -1) {
    htSaveMobileWeekToDb_(ss, wsDb, wkIdx, oldKey, curAll);
  }

  var srcRow = wkIdx.map[newKey] || 0;
  var loadGrid = [];
  if (srcRow > 0) {
    var srcBlock = wsDb.getRange(srcRow, 1, HT_N_HABITS_MOB, 10).getValues();
    var loadNames = [];
    var hasAny = false;
    for (var r = 0; r < HT_N_HABITS_MOB; r++) {
      var nm = srcBlock[r][2];
      if (String(nm || "").trim() !== "") hasAny = true;
      loadNames.push([nm]);
      var rowOut = [];
      for (var d = 0; d < 7; d++) rowOut.push(htIsChecked_(srcBlock[r][3 + d]));
      loadGrid.push(rowOut);
    }
    if (hasAny) htSafeSetValues_(ws.getRange("B21:B35"), loadNames);
    htSafeSetValues_(ws.getRange("C21:I35"), loadGrid);
  } else {
    for (var r2 = 0; r2 < HT_N_HABITS_MOB; r2++) loadGrid.push([false, false, false, false, false, false, false]);
    htSafeSetValues_(ws.getRange("C21:I35"), loadGrid);
  }

  htSafeSetValue_(wsCalc.getRange("E14"), newKey, true);
  ss.toast("Đã lưu " + oldKey + " -> mở " + newKey, "Tuần Này", 3);
}

function htSaveMobileWeekToDb_(ss, wsDb, wkIdx, saveKey, curAll) {
  var rawBlock = [];
  for (var r = 0; r < HT_N_HABITS_MOB; r++) {
    var row = [saveKey, r + 1, curAll[r][0]];
    for (var d = 0; d < 7; d++) row.push(htIsChecked_(curAll[r][1 + d]));
    rawBlock.push(row);
  }
  var dstRow = wkIdx.map[saveKey] || 0;
  if (dstRow === 0) {
    dstRow = wkIdx.nextRow;
    wkIdx.map[saveKey] = dstRow;
    wkIdx.nextRow += HT_N_HABITS_MOB;
  }
  wsDb.getRange(dstRow, 1, HT_N_HABITS_MOB, 10).setValues(rawBlock);

  var parts = saveKey.split("-");
  var yr = parseInt(parts[0], 10);
  var mo = parseInt(parts[1], 10);
  var wk = parseInt(parts[2].replace("W", ""), 10);

  var first = new Date(yr, mo - 1, 1);
  var firstWd = (first.getDay() + 6) % 7;
  var activeCols = [];
  for (var dow = 0; dow < 7; dow++) {
    var dt = new Date(yr, mo - 1, 1 - firstWd + (wk - 1) * 7 + dow);
    if (dt.getMonth() === (mo - 1)) activeCols.push(dow);
  }

  var activeRows = [];
  var completed = 0;
  var bestStreak = 0;
  for (var i = 0; i < HT_N_HABITS_MOB; i++) {
    if (String(curAll[i][0] || "").trim() !== "") {
      activeRows.push(i);
      var run = 0;
      for (var k = 0; k < activeCols.length; k++) {
        if (htIsChecked_(curAll[i][1 + activeCols[k]])) {
          completed++;
          run++;
          if (run > bestStreak) bestStreak = run;
        } else {
          run = 0;
        }
      }
    }
  }

  var target = activeRows.length * activeCols.length;
  var grown = 0;
  var perfect = 0;
  var thr3 = htGetGrownThreshold_(ss);
  if (activeRows.length > 0) {
    for (var cIdx = 0; cIdx < activeCols.length; cIdx++) {
      var colD = activeCols[cIdx];
      var dCnt = 0;
      for (var a = 0; a < activeRows.length; a++) {
        if (htIsChecked_(curAll[activeRows[a]][1 + colD])) dCnt++;
      }
      var pct = dCnt / activeRows.length;
      if (pct >= thr3 - 1e-6) grown++;
      if (pct >= 0.999) perfect++;
    }
  }

  var sumIdx = htBuildColIndex_(wsDb, 13, 1);
  var sRow = sumIdx.map[saveKey] || sumIdx.nextRow;
  wsDb.getRange(sRow, 13, 1, 9).setValues([[saveKey, yr, mo, wk, completed, target, grown, perfect, bestStreak]]);
}

function htSaveMobileGoalsToDb_(wsDb, gIdx, saveYr, curBC) {
  var block = [];
  var gDone = 0;
  var gTot = 0;
  for (var r = 0; r < HT_N_GOALS_MOB; r++) {
    var cVal = htIsChecked_(curBC[r][0]);
    var tVal = curBC[r][1];
    if (String(tVal || "").trim() !== "") {
      gTot++;
      if (cVal) gDone++;
    }
    block.push([saveYr, r + 1, cVal, tVal]);
  }
  var key = String(saveYr);
  var dstR = gIdx.map[key] || gIdx.nextRow;
  if (!gIdx.map[key]) {
    gIdx.map[key] = dstR;
    gIdx.nextRow += HT_N_GOALS_MOB;
  }
  wsDb.getRange(dstR, 23, HT_N_GOALS_MOB, 4).setValues(block);
  var sIdx = htBuildColIndex_(wsDb, 28, 1);
  var sR = sIdx.map[key] || sIdx.nextRow;
  wsDb.getRange(sR, 28, 1, 3).setValues([[saveYr, gDone, gTot]]);
}

function htHandleMobileGoalsSwitch_(ss, ws) {
  var wsCalc = ss.getSheetByName(HT_CALC_SHEET);
  var wsDb = ss.getSheetByName(HT_DB_SHEET);
  if (!wsCalc || !wsDb) return;

  var oldYr = parseInt(wsCalc.getRange("E15").getValue(), 10) || 0;
  var newYr = parseInt(ws.getRange("E3").getValue(), 10) || 0;
  if (newYr < 2000 || newYr > 2100 || oldYr === newYr) return;

  var gIdx = htBuildColIndex_(wsDb, 23, HT_N_GOALS_MOB);
  if (oldYr >= 2000) {
    htSaveMobileGoalsToDb_(wsDb, gIdx, oldYr, ws.getRange("B11:C22").getValues());
  }

  var srcR = gIdx.map[String(newYr)] || 0;
  var loadBC = [];
  if (srcR > 0) {
    var srcBlock = wsDb.getRange(srcR, 23, HT_N_GOALS_MOB, 4).getValues();
    for (var i = 0; i < HT_N_GOALS_MOB; i++) loadBC.push([htIsChecked_(srcBlock[i][2]), srcBlock[i][3]]);
  } else {
    for (var j = 0; j < HT_N_GOALS_MOB; j++) loadBC.push([false, ""]);
  }
  htSafeSetValues_(ws.getRange("B11:C22"), loadBC);
  htSafeSetValue_(wsCalc.getRange("E15"), newYr, false);
  ss.toast("Đã lưu Mục tiêu " + oldYr + " -> mở " + newYr, "Mục Tiêu Năm", 3);
}

function htSaveMobileDailyToDb_(wsDb, dtIdx, saveKey, curAll, curNote) {
  var block = [];
  for (var r = 0; r < HT_N_TASKS_MOB; r++) {
    block.push([saveKey, r + 1, htIsChecked_(curAll[r][0]), curAll[r][1], curAll[r][5], (r === 0 ? curNote : "")]);
  }
  var dstR = dtIdx.map[saveKey] || dtIdx.nextRow;
  if (!dtIdx.map[saveKey]) {
    dtIdx.map[saveKey] = dstR;
    dtIdx.nextRow += HT_N_TASKS_MOB;
  }
  wsDb.getRange(dstR, 32, HT_N_TASKS_MOB, 1).setNumberFormat("@");
  wsDb.getRange(dstR, 32, HT_N_TASKS_MOB, 6).setValues(block);
}

function htHandleMobileDailyTasksSwitch_(ss, ws) {
  var wsCalc = ss.getSheetByName(HT_CALC_SHEET);
  var wsDb = ss.getSheetByName(HT_DB_SHEET);
  if (!wsCalc || !wsDb) return;

  var sel = ws.getRange("B5:G5").getValues()[0];
  var oldKey = htKeyStr_(wsCalc.getRange("E29").getValue());
  var newDay = parseInt(sel[0], 10) || 0;
  var newMo = HT_MONTHS[String(sel[1] || "").trim().toLowerCase()] || 0;
  var newYr = parseInt(sel[5], 10) || 0;
  if (newDay < 1 || newMo < 1 || newMo > 12 || newYr < 2000 || newYr > 2100) return;

  var maxDay = new Date(newYr, newMo, 0).getDate();
  if (newDay > maxDay) {
    newDay = maxDay;
    htSafeSetValue_(ws.getRange("B5"), newDay, false);
  }
  var newKey = htPad4_(newYr) + "-" + htPad2_(newMo) + "-" + htPad2_(newDay);
  if (oldKey === newKey) return;

  var dtIdx = htBuildColIndex_(wsDb, 32, HT_N_TASKS_MOB);
  if (oldKey.length === 10) {
    htSaveMobileDailyToDb_(wsDb, dtIdx, oldKey, ws.getRange("B16:G30").getValues(), ws.getRange("B33").getValue());
  }

  var srcR = dtIdx.map[newKey] || 0;
  var loadBC = [];
  var loadPr = [];
  var loadNote = "";
  if (srcR > 0) {
    var srcArr = wsDb.getRange(srcR, 32, HT_N_TASKS_MOB, 6).getValues();
    for (var i = 0; i < HT_N_TASKS_MOB; i++) {
      loadBC.push([htIsChecked_(srcArr[i][2]), srcArr[i][3]]);
      loadPr.push([srcArr[i][4]]);
    }
    loadNote = srcArr[0][5];
  } else {
    for (var j = 0; j < HT_N_TASKS_MOB; j++) {
      loadBC.push([false, ""]);
      loadPr.push([""]);
    }
  }
  htSafeSetValues_(ws.getRange("B16:C30"), loadBC);
  htSafeSetValues_(ws.getRange("G16:G30"), loadPr);
  htSafeSetValue_(ws.getRange("B33"), loadNote, false);
  htSafeSetValue_(wsCalc.getRange("E29"), newKey, true);
  ss.toast("Đã lưu ngày " + oldKey + " -> mở " + newKey, "Việc Hôm Nay", 3);
}

// ============================================================================
//  TIỆN ÍCH AN TOÀN (CHỐNG ĐỤNG CÔNG THỨC, LOCKSERVICE 3000ms, INDEX O(1))
// ============================================================================
function htWithDocLock_(fn) {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(HT_LOCK_WAIT_MS)) return;
  try {
    fn();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Chỉ ghi vào ô KHÔNG có công thức — bảo vệ 100% ô công thức không bao giờ bị ghi đè!
 */
function htSafeSetValue_(cellRange, val, asText) {
  var f = cellRange.getFormula();
  if (f && f.charAt(0) === "=") return;
  if (asText) cellRange.setNumberFormat("@");
  cellRange.setValue(val);
}

function htSafeSetValues_(range, values2d) {
  var formulas = range.getFormulas();
  var out = [];
  for (var r = 0; r < values2d.length; r++) {
    var row = [];
    for (var c = 0; c < values2d[r].length; c++) {
      var f = (formulas[r] && formulas[r][c]) ? formulas[r][c] : "";
      row.push((f && f.charAt(0) === "=") ? f : values2d[r][c]);
    }
    out.push(row);
  }
  range.setValues(out);
}

function htPolishVisibleSheets_(ss, preserveEditorialFonts) {
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var sh = sheets[i];
    var nm = sh.getName();
    if (nm === HT_CALC_SHEET || nm === HT_DB_SHEET || nm === HT_ASSETS_SHEET) {
      if (!sh.isSheetHidden()) sh.hideSheet();
      continue;
    }
    sh.setHiddenGridlines(true);
    if (!preserveEditorialFonts) {
      var dr = sh.getDataRange();
      if (dr.getNumRows() > 0 && dr.getNumColumns() > 0) {
        dr.setFontFamily(HT_FONT_FAMILY);
      }
    }
  }
}

function htApplyPastelCheckboxes_(rng, accent, fontSize) {
  var vals = rng.getValues();
  rng.insertCheckboxes()
    .setValues(vals)
    .setFontColor(accent)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");
  if (fontSize) rng.setFontSize(fontSize);
}

function htApplyWeeklyCheckboxes_(sheet, fullA1, weekRanges, sampleCells, fallbackAccent, fontSize) {
  var gridRng = sheet.getRange(fullA1);
  var allVals = gridRng.getValues();
  gridRng.insertCheckboxes()
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle")
    .setFontSize(fontSize || 10);

  for (var w = 0; w < weekRanges.length; w++) {
    var wkColor = sheet.getRange(sampleCells[w]).getFontColor();
    if (!wkColor || wkColor === "#000000" || wkColor.toLowerCase() === "#ffffff") {
      wkColor = fallbackAccent;
    }
    sheet.getRange(weekRanges[w]).setFontColor(wkColor);
  }
  gridRng.setValues(allVals);
}

function htCleanDuplicateOnEditTriggers_() {
  try {
    var triggers = ScriptApp.getProjectTriggers();
    for (var i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === "onEdit") {
        ScriptApp.deleteTrigger(triggers[i]);
      }
    }
  } catch (err) {}
}

function htBuildColIndex_(wsDb, keyCol, blockSize) {
  var maxR = wsDb.getLastRow();
  var map = Object.create(null);
  if (maxR < 2) return { map: map, nextRow: 2 };

  var vals = wsDb.getRange(2, keyCol, maxR - 1, 1).getValues();
  var lastNonEmpty = 1;
  for (var i = 0; i < vals.length; i++) {
    var k = htKeyStr_(vals[i][0]);
    if (k !== "") {
      lastNonEmpty = i + 2;
      if (i % blockSize === 0 && map[k] === undefined) {
        map[k] = i + 2;
      }
    }
  }
  return { map: map, nextRow: lastNonEmpty + 1 };
}

function htFindSheetContaining_(ss, substr) {
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().indexOf(substr) !== -1) return sheets[i];
  }
  return null;
}

function htFindV1DesktopTrackerSheet_(ss) {
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var n = sheets[i].getName();
    if (n !== HT_CALC_SHEET && n !== HT_DB_SHEET && n !== HT_ASSETS_SHEET &&
        n.indexOf("Hướng Dẫn") === -1 &&
        n.indexOf("Nhiệm Vụ Ngày") === -1 &&
        n.indexOf("Yearly Goals") === -1 &&
        n.indexOf("Yearly Heatmap") === -1 &&
        n.indexOf("Tổng Kết") === -1) {
      return sheets[i];
    }
  }
  return null;
}

function htGetGrownThreshold_(ss) {
  try {
    var nr = ss.getRangeByName("CFG_THR_3");
    if (nr) {
      var tv = Number(nr.getValue());
      if (tv > 0 && tv <= 1) return tv;
    }
  } catch (err) {}
  return 0.75;
}

function htIsChecked_(v) {
  return v === true || String(v).toUpperCase() === "TRUE" || String(v).trim() === "✓";
}

function htKeyStr_(v) {
  if (v instanceof Date) {
    return htPad4_(v.getFullYear()) + "-" + htPad2_(v.getMonth() + 1) + "-" + htPad2_(v.getDate());
  }
  return String(v || "").trim();
}

function htPad2_(n) { return (n < 10 ? "0" : "") + n; }
function htPad4_(n) { return String(n); }

function htColToLetter_(col) {
  var s = "";
  while (col > 0) {
    var rem = (col - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    col = Math.floor((col - 1) / 26);
  }
  return s;
}

function htConvertBoolCellsInRange_(sheet, a1Range, accent) {
  var rng = sheet.getRange(a1Range);
  var vals = rng.getValues();
  var r0 = rng.getRow();
  var c0 = rng.getColumn();
  var a1List = [];
  for (var r = 0; r < vals.length; r++) {
    for (var c = 0; c < vals[r].length; c++) {
      if (typeof vals[r][c] === "boolean") {
        a1List.push(htColToLetter_(c0 + c) + (r0 + r));
      }
    }
  }
  if (a1List.length === 0) return;
  sheet.getRangeList(a1List)
    .insertCheckboxes()
    .setFontColor(accent)
    .setFontSize(10)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");
  rng.setValues(vals);
}

/**
 * Nướng ảnh `_Assets!B2:B9` từ `=IMAGE("https://...", 1)` thành `CellImage` gốc của Google Sheets
 * (CHỈ được gọi từ hàm chạy tay `setupHabitTracker()`, TUYỆT ĐỐI KHÔNG gọi trong `onEdit(e)`!).
 * Khử hoàn toàn cảnh báo quyền truy cập URL ngoài / `#REF!` của Google Sheets.
 */
function htBakeAssetsAsCellImages_(ss) {
  var wsAssets = ss.getSheetByName(HT_ASSETS_SHEET);
  if (!wsAssets) return 0;

  var imgRe = /^=\s*(?:_xlfn\.|_xludf\.)?IMAGE\(\s*"([^"]+)"/i;
  var repoPrefix = "https://raw.githubusercontent.com/Thitrongdan202/Habit-tracker-for-everyone-by-Dyu/";
  var maxRow = Math.min(20, Math.max(9, wsAssets.getLastRow()));
  var labels = wsAssets.getRange(2, 1, maxRow - 1, 1).getValues();
  var formulas = wsAssets.getRange(2, 2, maxRow - 1, 1).getFormulas();
  var urlNotes = wsAssets.getRange(2, 3, maxRow - 1, 1).getValues();
  var baked = 0;

  for (var i = 0; i < formulas.length; i++) {
    var rowNum = 2 + i;
    var lbl = String(labels[i][0] || "").trim();
    if (lbl.toLowerCase().indexOf("blank") !== -1) continue;

    var f = formulas[i][0];
    var rawUrl = "";
    if (f) {
      var m = f.match(imgRe);
      if (m) rawUrl = m[1];
    }
    if (!rawUrl) {
      var cTxt = String(urlNotes[i][0] || "").trim();
      var valNow = wsAssets.getRange(rowNum, 2).getValue();
      if (cTxt.indexOf("https://") === 0 && typeof valNow === "string" && valNow.charAt(0) === "#") {
        rawUrl = cTxt;
      }
    }
    if (!rawUrl) continue;

    // Chuẩn hóa nhánh GitHub theo `HT_GITHUB_BRANCH`
    var url = rawUrl;
    if (url.indexOf(repoPrefix) === 0) {
      var rest = url.substring(repoPrefix.length);
      var sl = rest.indexOf("/");
      if (sl > 0) url = repoPrefix + HT_GITHUB_BRANCH + rest.substring(sl);
    }

    var built = null;
    for (var attempt = 0; attempt < 3; attempt++) {
      try {
        var resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
        if (resp.getResponseCode() === 200) {
          var blob = resp.getBlob();
          var bytes = blob.getBytes();
          if (bytes && bytes.length > 100) {
            var src = (bytes.length <= 1500000)
              ? ("data:" + (blob.getContentType() || "image/png") + ";base64," + Utilities.base64Encode(bytes))
              : url;
            try {
              built = SpreadsheetApp.newCellImage().setSourceUrl(src).setAltTextTitle(lbl || ("Sprite " + i)).build();
            } catch (eData) {
              built = SpreadsheetApp.newCellImage().setSourceUrl(url).setAltTextTitle(lbl || ("Sprite " + i)).build();
            }
            break;
          }
        }
      } catch (eFetch) {}
      if (attempt < 2) Utilities.sleep(350);
    }

    if (built) {
      wsAssets.getRange(rowNum, 2).setValue(built);
      baked++;
    }
  }
  return baked;
}

/**
 * Nướng ảnh trang trí `CellImage` cho Version 2 Desktop (`Góc Cảm Hứng` AB4:AJ10, `Ghi chú` AB37:AJ40,
 * `Focus & Tasks` H13:H18, `Yearly Goals` H12:H17, ô bìa B3:B7 bản cũ và Banner `Hướng Dẫn` B6:G6).
 * CHỈ được gọi từ hàm chạy tay `setupHabitTracker()`, TUYỆT ĐỐI KHÔNG gọi trong `onEdit(e)`!
 */
function htBakeV2DecorImages_(ss) {
  var slug = htDetectV2Slug_(ss);
  if (!slug) return 0;

  var base = "https://raw.githubusercontent.com/Thitrongdan202/Habit-tracker-for-everyone-by-Dyu/" +
             HT_GITHUB_BRANCH + "/assets/editorial_animals_121_130/" + slug + "/";
  var urlVig1 = base + "mood_vignette_1.png";
  var urlVig2 = base + "mood_vignette_2.png";
  var urlBanner = base + "hero_card_banner.png";
  var cache = {};
  var count = 0;

  function fetchCellImg_(url, title) {
    if (cache[url] !== undefined) return cache[url];
    var built = null;
    for (var attempt = 0; attempt < 3; attempt++) {
      try {
        var resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
        if (resp.getResponseCode() === 200) {
          var blob = resp.getBlob();
          var bytes = blob.getBytes();
          if (bytes && bytes.length > 100) {
            var src = (bytes.length <= 1500000)
              ? ("data:" + (blob.getContentType() || "image/png") + ";base64," + Utilities.base64Encode(bytes))
              : url;
            try {
              built = SpreadsheetApp.newCellImage().setSourceUrl(src).setAltTextTitle(title).build();
            } catch (eData) {
              built = SpreadsheetApp.newCellImage().setSourceUrl(url).setAltTextTitle(title).build();
            }
            break;
          }
        }
      } catch (eFetch) {}
      if (attempt < 2) Utilities.sleep(350);
    }
    cache[url] = built;
    return built;
  }

  function isCellImg_(v) {
    return !!v && typeof v === "object" && !(v instanceof Date);
  }

  function needsCell_(rng) {
    if (String(rng.getFormula() || "").trim()) return false;
    var v = rng.getValue();
    if (isCellImg_(v)) return false;
    if (v === null || v === undefined || v === "") return true;
    return typeof v === "string" && (v.trim() === "" || v.trim().charAt(0) === "#");
  }

  function putIfEmpty_(sh, a1, url, title) {
    if (!sh) return;
    var cell = sh.getRange(a1);
    if (!needsCell_(cell)) return;
    var img = fetchCellImg_(url, title);
    if (!img) return;
    cell.setValue(img).setHorizontalAlignment("center").setVerticalAlignment("middle");
    count++;
  }

  var wsSt = ss.getSheetByName("Monthly Studio");
  if (wsSt) {
    putIfEmpty_(wsSt, "AB4", urlVig2, "Góc Cảm Hứng");
    putIfEmpty_(wsSt, "AB37", urlVig1, "Ghi Chú & Suy Ngẫm");
    var b3 = wsSt.getRange("B3");
    if (needsCell_(b3)) {
      var mrs = b3.getMergedRanges();
      for (var mi = 0; mi < mrs.length; mi++) {
        if (mrs[mi].getColumn() === 2 && mrs[mi].getLastColumn() === 2 && mrs[mi].getNumRows() >= 3) {
          putIfEmpty_(wsSt, "B3", urlVig1, "Ảnh Bìa Nhạc Tập Trung");
          break;
        }
      }
    }
  }
  putIfEmpty_(ss.getSheetByName("Focus & Tasks"), "H13", urlVig2, "Minh Họa Focus & Tasks");
  putIfEmpty_(ss.getSheetByName("Yearly Goals"), "H12", urlVig1, "Minh Họa Yearly Goals");

  var wsGd = ss.getSheetByName("Hướng Dẫn");
  if (wsGd) {
    var b6 = wsGd.getRange("B6");
    if (!isCellImg_(b6.getValue()) && needsCell_(b6)) {
      putIfEmpty_(wsGd, "B6", urlBanner, "Banner Hướng Dẫn");
    }
  }
  return count;
}

function htDetectV2Slug_(ss) {
  var slugs = {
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
  var m = String(ss.getName() || "").match(/^(12[1-9]|130)_/);
  if (m && slugs[m[1]]) return slugs[m[1]];

  var wsAssets = ss.getSheetByName(HT_ASSETS_SHEET);
  if (wsAssets) {
    var src = String(wsAssets.getRange("C2").getValue() || "") + " " + String(wsAssets.getRange("B2").getFormula() || "");
    var sm = src.match(/editorial_animals_121_130\/(12[1-9]_[a-z_]+|130_[a-z_]+)\//i);
    if (sm) return sm[1].toLowerCase();
  }
  return "";
}
