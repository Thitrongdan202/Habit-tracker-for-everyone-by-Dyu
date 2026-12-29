// ===================== CẤU HÌNH NHANH (CHỈ SỬA Ở ĐÂY) =====================
var V2_MENU_TITLE        = "Habit Studio"; // Tên menu hiển thị trên thanh công cụ Google Sheets
var V2_DEFAULT_FOCUS_MIN = 25;             // Thời lượng mặc định đồng hồ Focus (15 / 25 / 50 phút)
var V2_LOCK_WAIT_MS      = 3000;           // Chờ khóa tài liệu tối đa 3000ms khi ghi số phiên Focus
// ==========================================================================
//  HABIT STUDIO — THANH BÊN ĐỒNG HỒ FOCUS & NHẠC CHILL WEB AUDIO API (V2 & V1)
//  - Không cần tệp MP3 ngoài, 0% lỗi CORS / 404: tự tổng hợp nhạc Ambient Rhodes
//    & Music-Box dịu (Cmaj7 -> Am7 -> Fmaj7 -> G6) + chuông báo dịu bằng Web Audio API thuần.
//  - Tự cộng +1 phiên Focus an toàn (không bao giờ ghi đè lên ô công thức chuỗi `_Calc!C20:C21`).
//  - 0 trùng tên hàm / biến với `google_sheets_1click_setup.gs` & `gs_batch_convert_to_copy_links.gs`.
//  HƯỚNG DẪN CÀI ĐẶT:
//    1. Mở Google Sheets -> Tiện ích mở rộng (Extensions) -> Apps Script.
//    2. Dán mã này (riêng lẻ hoặc cùng tệp `google_sheets_1click_setup.gs`) -> Lưu -> Tải lại trang.
//    3. Mở menu `Habit Studio` -> chọn `Mở Đồng Hồ Focus & Nhạc`.
// ==========================================================================

var V2_SAFE_SESSION_CELL = "BA20"; // Ô lưu số phiên Focus an toàn trên `_Calc` (không đụng công thức C20)
var V2_SAFE_MINUTES_CELL = "BA21"; // Ô lưu tổng phút Focus an toàn trên `_Calc` (không đụng công thức C21)

/**
 * Simple Trigger `onOpen(e)`: tạo menu `Habit Studio` gọn nhẹ, an toàn 100%.
 */
function onOpen(e) {
  try {
    var ui = SpreadsheetApp.getUi();
    ui.createMenu(V2_MENU_TITLE)
      .addItem("Mở Đồng Hồ Focus & Nhạc", "v2ShowFocusSidebar")
      .addItem("Lưu dữ liệu tháng/ngày hiện tại", "v2SaveCurrentPeriod")
      .addSeparator()
      .addItem("Bật Checkbox & Định dạng (1-Click)", "v2RunQuickSetup")
      .addToUi();
  } catch (err) {
    // Không làm gián đoạn khi mở file trong ngữ cảnh không có UI
  }
}

/**
 * Menu item 2: Lưu dữ liệu tháng/ngày hiện tại (dùng chung `saveHabitSnapshotNow` nếu có,
 * hoặc tự chạy luồng lưu độc lập an toàn nếu chỉ dán riêng file này).
 */
function v2SaveCurrentPeriod() {
  try {
    if (typeof saveHabitSnapshotNow === "function") {
      saveHabitSnapshotNow();
      return;
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return;
    var lock = LockService.getDocumentLock();
    if (!lock.tryLock(V2_LOCK_WAIT_MS)) return;
    try {
      v2FallbackSaveActiveMonth_(ss);
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
    ss.toast("Đã lưu dữ liệu hiện tại vào _Database.", V2_MENU_TITLE, 4);
  } catch (err) {
    SpreadsheetApp.getActiveSpreadsheet().toast("Chưa lưu được lúc này: " + err, V2_MENU_TITLE, 5);
  }
}

/**
 * Menu item 3: Bật Checkbox nhanh (gọi `setupHabitTracker` nếu có, hoặc tự bật cho V2/V1).
 */
function v2RunQuickSetup() {
  try {
    if (typeof setupHabitTracker === "function") {
      setupHabitTracker();
      return;
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return;
    var targets = [
      { sheet: "Monthly Studio", range: "C18:AG33" },
      { sheet: "Focus & Tasks",  range: "B8:B23" },
      { sheet: "Yearly Goals",   range: "B7:B21" }
    ];
    var count = 0;
    for (var i = 0; i < targets.length; i++) {
      var sh = ss.getSheetByName(targets[i].sheet);
      if (sh) {
        var r = sh.getRange(targets[i].range);
        var vals = r.getValues();
        r.insertCheckboxes().setValues(vals);
        count++;
      }
    }
    SpreadsheetApp.flush();
    ss.toast("Đã bật Checkbox cho " + count + " bảng dữ liệu.", V2_MENU_TITLE, 5);
  } catch (err) {
    SpreadsheetApp.getActiveSpreadsheet().toast("Lỗi bật Checkbox: " + err, V2_MENU_TITLE, 5);
  }
}

/**
 * Đọc bảng màu pastel & thống kê phiên Focus của sheet hiện tại (an toàn tuyệt đối với ô công thức).
 */
function v2GetFocusState() {
  var def = {
    sessions: 0,
    minutes: 0,
    primary: "#7BAFD4",
    tint: "#E9F0F6",
    paper: "#F8FAFC",
    ink: "#2E3A46",
    defaultMin: V2_DEFAULT_FOCUS_MIN
  };
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return def;
    var calc = ss.getSheetByName("_Calc");
    if (!calc) return def;

    var cells = v2ResolveFocusCounterCells_(calc);
    def.sessions = Number(calc.getRange(cells.sessA1).getValue() || 0);
    def.minutes  = Number(calc.getRange(cells.minA1).getValue() || 0);

    var p = String(calc.getRange("E3").getValue() || "").trim();
    var t = String(calc.getRange("E4").getValue() || "").trim();
    var k = String(calc.getRange("E5").getValue() || "").trim();
    if (/^#[0-9a-fA-F]{6}$/.test(p)) def.primary = p;
    if (/^#[0-9a-fA-F]{6}$/.test(t)) def.tint = t;
    if (/^#[0-9a-fA-F]{6}$/.test(k)) def.ink = k;
  } catch (err) {}
  return def;
}

/**
 * Cộng +1 phiên Focus & tổng số phút khi đồng hồ về `00 : 00`.
 * Bảo vệ tuyệt đối không ghi đè công thức chuỗi `_Calc!C20:C21`; tự liên kết `Focus & Tasks!H4` sang ô an toàn `BA20:BA21`.
 */
function v2RecordFocusSession(minutes) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return { sessions: 0, minutes: 0 };

    var lock = LockService.getDocumentLock();
    if (!lock.tryLock(V2_LOCK_WAIT_MS)) {
      return v2GetFocusState();
    }
    try {
      var calc = ss.getSheetByName("_Calc");
      if (!calc) return { sessions: 0, minutes: 0 };

      var cells = v2ResolveFocusCounterCells_(calc);
      var sCell = calc.getRange(cells.sessA1);
      var mCell = calc.getRange(cells.minA1);

      var addMin = Math.max(1, Math.min(180, Number(minutes || V2_DEFAULT_FOCUS_MIN)));
      var sVal = Number(sCell.getValue() || 0) + 1;
      var mVal = Number(mCell.getValue() || 0) + addMin;

      sCell.setValue(sVal);
      mCell.setValue(mVal);

      // Nếu dùng ô an toàn BA20:BA21, tự cập nhật công thức hiển thị ở `Focus & Tasks!H4` nếu đang trỏ nhầm vào C20
      if (cells.sessA1 === V2_SAFE_SESSION_CELL) {
        var wsTasks = ss.getSheetByName("Focus & Tasks");
        if (wsTasks) {
          var h4 = wsTasks.getRange("H4");
          var h4f = h4.getFormula();
          if (h4f && h4f.indexOf("$C$20") !== -1) {
            h4.setFormula('="Phiên Focus hôm nay: "&\'_Calc\'!$BA$20&" phiên ("&\'_Calc\'!$BA$21&"p)"');
          }
        }
      }

      SpreadsheetApp.flush();
      return { sessions: sVal, minutes: mVal };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    Logger.log("v2RecordFocusSession error: " + err);
    return { sessions: 0, minutes: 0 };
  }
}

function v2ResolveFocusCounterCells_(calc) {
  var f20 = calc.getRange("C20").getFormula();
  var f21 = calc.getRange("C21").getFormula();
  // Nếu C20/C21 đang chứa công thức chuỗi (V2 Desktop), dùng ô trống chuyên biệt BA20/BA21 để không bao giờ ghi đè công thức!
  if ((f20 && f20.charAt(0) === "=") || (f21 && f21.charAt(0) === "=")) {
    return { sessA1: V2_SAFE_SESSION_CELL, minA1: V2_SAFE_MINUTES_CELL };
  }
  return { sessA1: "C20", minA1: "C21" };
}

function v2FallbackSaveActiveMonth_(ss) {
  var ws = ss.getSheetByName("Monthly Studio");
  var calc = ss.getSheetByName("_Calc");
  var db = ss.getSheetByName("_Database");
  if (!ws || !calc || !db) return;

  var months = {
    january: 1, february: 2, march: 3, april: 4, may: 5, june: 6,
    july: 7, august: 8, september: 9, october: 10, november: 11, december: 12
  };
  var mo = months[String(ws.getRange("S4").getValue() || "").trim().toLowerCase()] || 0;
  var yr = parseInt(ws.getRange("V4").getValue(), 10) || 0;
  if (mo < 1 || yr < 2000) return;

  var mKey = String(yr) + "-" + (mo < 10 ? "0" : "") + mo;
  var curAll = ws.getRange("B18:AH33").getValues();
  var maxR = db.getLastRow();
  var targetRow = maxR >= 2 ? maxR + 1 : 2;

  if (maxR >= 2) {
    var keys = db.getRange(2, 1, maxR - 1, 1).getValues();
    for (var i = 0; i < keys.length; i += 16) {
      if (String(keys[i][0] || "").trim() === mKey) {
        targetRow = i + 2;
        break;
      }
    }
  }

  var block = [];
  for (var r = 0; r < 16; r++) {
    var row = [mKey, r + 1, curAll[r][0], curAll[r][32]];
    for (var d = 0; d < 31; d++) {
      var v = curAll[r][1 + d];
      row.push(v === true || String(v).toUpperCase() === "TRUE");
    }
    block.push(row);
  }
  db.getRange(targetRow, 1, 16, 1).setNumberFormat("@");
  db.getRange(targetRow, 1, 16, 35).setValues(block);
  if (!calc.getRange("C16").getFormula()) {
    calc.getRange("C16").setNumberFormat("@").setValue(mKey);
  }
}

/**
 * Menu item 1: Mở HTML5 Sidebar Đồng Hồ Focus & Nhạc Chill tổng hợp thuần Web Audio API.
 */
function v2ShowFocusSidebar() {
  var st = v2GetFocusState();
  var htmlStr =
    '<!DOCTYPE html><html><head><meta charset="utf-8"><style>' +
    '*{box-sizing:border-box;}' +
    'body{margin:0;padding:16px;font-family:"Segoe UI",system-ui,-apple-system,sans-serif;background:' + st.tint + ';color:' + st.ink + ';}' +
    '.card{background:' + st.paper + ';border:1px solid ' + st.primary + '55;border-radius:16px;padding:18px 16px;text-align:center;margin-bottom:14px;}' +
    '.kicker{font-size:10px;letter-spacing:1.6px;text-transform:uppercase;opacity:.68;margin-bottom:6px;}' +
    '.time{font-family:"Segoe UI",system-ui,sans-serif;font-size:44px;font-weight:400;letter-spacing:2px;color:' + st.ink + ';margin:8px 0 4px;}' +
    '.status{font-family:Georgia,"Palatino Linotype",serif;font-style:italic;font-size:12.5px;opacity:.82;margin-bottom:14px;min-height:18px;}' +
    '.row{display:flex;gap:8px;justify-content:center;margin-bottom:10px;}' +
    'button{border:1px solid ' + st.primary + '66;background:#FFFFFF;color:' + st.ink + ';padding:7px 12px;border-radius:999px;font-size:12px;font-weight:400;cursor:pointer;transition:opacity .15s;}' +
    'button.pri{background:' + st.primary + ';color:#FFFFFF;border-color:' + st.primary + ';}' +
    'button.active-pill{background:' + st.primary + '22;border-color:' + st.primary + ';color:' + st.ink + ';}' +
    'button:hover{opacity:.86;}' +
    '.stats{margin-top:14px;padding-top:12px;border-top:1px solid ' + st.primary + '30;font-size:12px;display:flex;justify-content:space-between;opacity:.9;}' +
    '.audio-card{background:' + st.paper + ';border:1px solid ' + st.primary + '44;border-radius:16px;padding:15px 16px;}' +
    '.audio-title{font-family:Georgia,"Palatino Linotype",serif;font-size:15px;font-weight:400;margin-bottom:2px;}' +
    '.audio-sub{font-family:Georgia,"Palatino Linotype",serif;font-style:italic;font-size:11.5px;opacity:.75;margin-bottom:12px;}' +
    '.vol-row{display:flex;align-items:center;gap:8px;margin-top:10px;font-size:11px;opacity:.78;}' +
    '.vol-row input{flex:1;accent-color:' + st.primary + ';}' +
    '</style></head><body>' +
    '<div class="card">' +
      '<div class="kicker">Habit Studio · Editorial Focus</div>' +
      '<div id="disp" class="time">' + (st.defaultMin < 10 ? "0" : "") + st.defaultMin + ' : 00</div>' +
      '<div id="st" class="status">Sẵn sàng bắt đầu phiên tập trung</div>' +
      '<div class="row">' +
        '<button id="p15" onclick="setMin(15)">15p</button>' +
        '<button id="p25" class="active-pill" onclick="setMin(25)">25p</button>' +
        '<button id="p50" onclick="setMin(50)">50p</button>' +
      '</div>' +
      '<div class="row">' +
        '<button class="pri" onclick="startT()">Bắt đầu</button>' +
        '<button onclick="pauseT()">Tạm dừng</button>' +
        '<button onclick="resetT()">Đặt lại</button>' +
      '</div>' +
      '<div class="stats"><span>Phiên hôm nay: <span id="sc">' + st.sessions + '</span></span><span>Tổng: <span id="sm">' + st.minutes + '</span> phút</span></div>' +
    '</div>' +
    '<div class="audio-card">' +
      '<div class="audio-title">Cozy Focus Loop</div>' +
      '<div id="ast" class="audio-sub">Nhạc Ambient Rhodes dịu (Web Audio — 0 lỗi mạng)</div>' +
      '<div class="row" style="margin-bottom:0;">' +
        '<button id="btnMusic" class="pri" style="flex:1;" onclick="toggleMusic()">Bật nhạc chill</button>' +
        '<button onclick="playSoftChime()">Thử chuông</button>' +
      '</div>' +
      '<div class="vol-row"><span>Âm lượng</span><input id="vol" type="range" min="0.05" max="0.65" step="0.05" value="0.30" oninput="setVol(this.value)"></div>' +
    '</div>' +
    '<script>' +
    'var totalSec=' + (st.defaultMin * 60) + ', remSec=' + (st.defaultMin * 60) + ', iv=null;' +
    'var audioCtx=null, masterGain=null, musicTimer=null, musicOn=false, chordStep=0;' +
    'var CHORDS=[' +
      '{b:130.81,t:[261.63,329.63,392.00,493.88],a:[523.25,659.25,783.99,987.77]},' +
      '{b:110.00,t:[220.00,329.63,392.00,523.25],a:[659.25,523.25,783.99,587.33]},' +
      '{b:87.31, t:[261.63,329.63,440.00,523.25],a:[523.25,659.25,880.00,659.25]},' +
      '{b:98.00, t:[246.94,293.66,329.63,493.88],a:[587.33,659.25,783.99,587.33]}' +
    '];' +
    'function ensureAudio(){' +
      'if(!audioCtx){' +
        'var AC=window.AudioContext||window.webkitAudioContext;' +
        'audioCtx=new AC();' +
        'var lp=audioCtx.createBiquadFilter(); lp.type="lowpass"; lp.frequency.value=2200;' +
        'masterGain=audioCtx.createGain(); masterGain.gain.value=parseFloat(document.getElementById("vol").value||"0.30");' +
        'masterGain.connect(lp); lp.connect(audioCtx.destination);' +
      '}' +
      'if(audioCtx.state==="suspended"){audioCtx.resume();}' +
    '}' +
    'function setVol(v){ if(masterGain&&audioCtx){ masterGain.gain.setTargetAtTime(parseFloat(v),audioCtx.currentTime,0.06); } }' +
    'function playTone(freq,startOff,dur,amp,type){' +
      'var t0=audioCtx.currentTime+startOff;' +
      'var osc=audioCtx.createOscillator(), g=audioCtx.createGain();' +
      'osc.type=type||"sine"; osc.frequency.setValueAtTime(freq,t0);' +
      'g.gain.setValueAtTime(0.0001,t0);' +
      'g.gain.linearRampToValueAtTime(amp,t0+0.04);' +
      'g.gain.exponentialRampToValueAtTime(0.0001,t0+dur);' +
      'osc.connect(g); g.connect(masterGain);' +
      'osc.start(t0); osc.stop(t0+dur+0.05);' +
    '}' +
    'function scheduleChordBar(){' +
      'if(!musicOn) return;' +
      'ensureAudio();' +
      'var ch=CHORDS[chordStep%CHORDS.length]; chordStep++;' +
      'playTone(ch.b,0.0,3.1,0.22,"sine");' +
      'for(var i=0;i<ch.t.length;i++){' +
        'playTone(ch.t[i],i*0.045,2.7,0.12,"triangle");' +
        'playTone(ch.t[i]*2,i*0.045,1.2,0.025,"sine");' +
      '}' +
      'for(var j=0;j<ch.a.length;j++){' +
        'playTone(ch.a[j],0.45+j*0.62,1.15,0.055,"sine");' +
      '}' +
    '}' +
    'function toggleMusic(){' +
      'var btn=document.getElementById("btnMusic"), ast=document.getElementById("ast");' +
      'if(musicOn){' +
        'musicOn=false; if(musicTimer){clearInterval(musicTimer);musicTimer=null;}' +
        'btn.textContent="Bật nhạc chill"; ast.textContent="Đã tạm dừng nhạc nền";' +
      '}else{' +
        'ensureAudio(); musicOn=true; chordStep=0; scheduleChordBar();' +
        'musicTimer=setInterval(scheduleChordBar,2850);' +
        'btn.textContent="Tắt nhạc chill"; ast.textContent="Đang phát: Cozy Focus Loop (Cmaj7 · Am7 · Fmaj7 · G6)";' +
      '}' +
    '}' +
    'function playSoftChime(){' +
      'try{ ensureAudio(); var ns=[523.25,659.25,783.99,1046.50];' +
        'for(var i=0;i<ns.length;i++){ playTone(ns[i],i*0.10,1.25,0.24,"sine"); }' +
      '}catch(e){}' +
    '}' +
    'function fmt(s){var m=Math.floor(s/60),r=s%60;return (m<10?"0":"")+m+" : "+(r<10?"0":"")+r;}' +
    'function draw(){document.getElementById("disp").textContent=fmt(remSec);}' +
    'function setMin(m){' +
      'pauseT(); totalSec=m*60; remSec=totalSec; draw();' +
      '["p15","p25","p50"].forEach(function(id){document.getElementById(id).className=(id==="p"+m)?"active-pill":"";});' +
      'document.getElementById("st").textContent="Đã chọn phiên "+m+" phút";' +
    '}' +
    'function startT(){' +
      'if(iv) return; if(remSec<=0) remSec=totalSec;' +
      'document.getElementById("st").textContent="Đang tập trung nhẹ nhàng...";' +
      'iv=setInterval(function(){' +
        'remSec--; draw();' +
        'if(remSec<=0){' +
          'clearInterval(iv); iv=null;' +
          'document.getElementById("st").textContent="Hoàn thành phiên Focus!";' +
          'playSoftChime();' +
          'google.script.run.withSuccessHandler(function(r){' +
            'if(r){document.getElementById("sc").textContent=r.sessions; document.getElementById("sm").textContent=r.minutes;}' +
          '}).v2RecordFocusSession(Math.round(totalSec/60));' +
        '}' +
      '},1000);' +
    '}' +
    'function pauseT(){if(iv){clearInterval(iv);iv=null;document.getElementById("st").textContent="Đã tạm dừng đồng hồ";}}' +
    'function resetT(){pauseT();remSec=totalSec;draw();document.getElementById("st").textContent="Sẵn sàng bắt đầu phiên tập trung";}' +
    '</script></body></html>';

  var out = HtmlService.createHtmlOutput(htmlStr).setTitle(V2_MENU_TITLE).setWidth(300);
  SpreadsheetApp.getUi().showSidebar(out);
}
