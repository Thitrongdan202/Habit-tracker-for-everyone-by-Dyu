/**
 * gs_v2_pomodoro_sidebar.gs — Editorial Habit & Focus Studio (Version 2, #121-#130)
 * Optional Google Sheets Sidebar: HTML5 Focus Countdown Timer (15p / 25p / 50p) +
 * Gentle WebAudio Soft Chime + Ambient Lo-Fi Link + 1-Click Checkbox Setup!
 *
 * Cách cài đặt (30 giây):
 *   1. Mở file Google Sheets -> Tiện ích mở rộng (Extensions) -> Apps Script.
 *   2. Dán toàn bộ nội dung file này -> Lưu -> Tải lại trang Google Sheets.
 *   3. Dùng menu "Focus Studio" trên thanh công cụ để mở Đồng hồ Tập trung hoặc bật Checkbox!
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Focus Studio")
    .addItem("Mở Đồng Hồ Tập Trung (Pomodoro)", "showFocusTimerSidebar")
    .addItem("Bật toàn bộ ô Checkbox (1-Click)", "enableV2Checkboxes")
    .addToUi();
}

function enableV2Checkboxes() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var targets = [
    { sheet: "Monthly Studio", range: "C18:AG33" },
    { sheet: "Focus & Tasks",  range: "B8:B23" },
    { sheet: "Yearly Goals",   range: "B7:B21" }
  ];
  targets.forEach(function(item) {
    var sh = ss.getSheetByName(item.sheet);
    if (sh) {
      sh.getRange(item.range).insertCheckboxes();
    }
  });
  SpreadsheetApp.getUi().alert("Đã bật toàn bộ ô Checkbox cho bảng thói quen, công việc ngày và mục tiêu năm.");
}

function recordFocusSession(minutes) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var calc = ss.getSheetByName("_Calc");
  if (!calc) return { sessions: 0, minutes: 0 };
  var sCell = calc.getRange("C20");
  var mCell = calc.getRange("C21");
  var sVal = Number(sCell.getValue() || 0) + 1;
  var mVal = Number(mCell.getValue() || 0) + Number(minutes || 25);
  sCell.setValue(sVal);
  mCell.setValue(mVal);
  return { sessions: sVal, minutes: mVal };
}

function getFocusStats() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var calc = ss.getSheetByName("_Calc");
  if (!calc) return { sessions: 0, minutes: 0, primary: "#7A9B76", tint: "#F3F7F2", ink: "#2E402C" };
  return {
    sessions: Number(calc.getRange("C20").getValue() || 0),
    minutes: Number(calc.getRange("C21").getValue() || 0),
    primary: String(calc.getRange("E3").getValue() || "#7A9B76"),
    tint: String(calc.getRange("E4").getValue() || "#F3F7F2"),
    ink: String(calc.getRange("E5").getValue() || "#2E402C")
  };
}

function showFocusTimerSidebar() {
  var stats = getFocusStats();
  var html = HtmlService.createHtmlOutput(
    '<!DOCTYPE html><html><head><meta charset="utf-8"><style>' +
    'body{margin:0;padding:18px;font-family:"Segoe UI",system-ui,sans-serif;background:#FFFFFF;color:' + stats.ink + ';}' +
    '.card{background:' + stats.tint + ';border:1px solid ' + stats.primary + '55;border-radius:12px;padding:18px;text-align:center;}' +
    '.kicker{font-size:11px;letter-spacing:1.4px;text-transform:uppercase;opacity:.7;margin-bottom:8px;}' +
    '.time{font-family:Georgia,serif;font-size:48px;font-weight:700;color:' + stats.ink + ';margin:8px 0 4px;}' +
    '.status{font-size:12px;opacity:.78;margin-bottom:14px;}' +
    '.row{display:flex;gap:8px;justify-content:center;margin-bottom:10px;}' +
    'button{border:1px solid ' + stats.primary + '77;background:#FFFFFF;color:' + stats.ink + ';padding:7px 12px;border-radius:8px;font-size:12px;font-weight:600;cursor:pointer;}' +
    'button.pri{background:' + stats.primary + ';color:#FFFFFF;border-color:' + stats.primary + ';}' +
    'button:hover{opacity:.88;}' +
    '.stats{margin-top:14px;padding-top:12px;border-top:1px solid ' + stats.primary + '33;font-size:12px;display:flex;justify-content:space-between;}' +
    '.audio{margin-top:14px;text-align:left;background:#FFFFFF;border:1px solid ' + stats.primary + '44;border-radius:10px;padding:12px;font-size:12px;}' +
    '.audio a{color:' + stats.primary + ';font-weight:600;text-decoration:none;}' +
    '</style></head><body>' +
    '<div class="card">' +
      '<div class="kicker">Editorial Focus Studio</div>' +
      '<div id="disp" class="time">25:00</div>' +
      '<div id="st" class="status">Sẵn sàng bắt đầu phiên tập trung</div>' +
      '<div class="row">' +
        '<button onclick="setMin(15)">15 phút</button>' +
        '<button onclick="setMin(25)">25 phút</button>' +
        '<button onclick="setMin(50)">50 phút</button>' +
      '</div>' +
      '<div class="row">' +
        '<button class="pri" onclick="startT()">Bắt đầu</button>' +
        '<button onclick="pauseT()">Tạm dừng</button>' +
        '<button onclick="resetT()">Đặt lại</button>' +
      '</div>' +
      '<div class="stats"><span>Phiên hôm nay: <b id="sc">' + stats.sessions + '</b></span><span>Tổng: <b id="sm">' + stats.minutes + '</b> phút</span></div>' +
    '</div>' +
    '<div class="audio">' +
      '<div style="font-weight:600;margin-bottom:6px;">Nhạc tập trung & Chuông báo</div>' +
      '<div style="margin-bottom:8px;opacity:.8;">Hết giờ đồng hồ sẽ tự ngân tiếng chuông dịu nhẹ.</div>' +
      '<button onclick="playChime()" style="width:100%;margin-bottom:8px;">Nghe thử chuông báo dịu</button>' +
      '<a href="https://www.youtube.com/results?search_query=lofi+study+music+no+lyrics" target="_blank">Mở danh sách nhạc Lo-Fi không lời &rarr;</a>' +
    '</div>' +
    '<script>' +
    'var totalSec=1500, remSec=1500, iv=null;' +
    'function fmt(s){var m=Math.floor(s/60),r=s%60;return String(m).padStart(2,"0")+":"+String(r).padStart(2,"0");}' +
    'function draw(){document.getElementById("disp").textContent=fmt(remSec);}' +
    'function setMin(m){pauseT();totalSec=m*60;remSec=totalSec;draw();document.getElementById("st").textContent="Đã chọn "+m+" phút";}' +
    'function playChime(){try{var c=new (window.AudioContext||window.webkitAudioContext)();var ns=[523.25,659.25,783.99,1046.5];ns.forEach(function(f,i){var o=c.createOscillator(),g=c.createGain();o.type="sine";o.frequency.value=f;g.gain.setValueAtTime(0.001,c.currentTime+i*0.08);g.gain.exponentialRampToValueAtTime(0.18,c.currentTime+i*0.08+0.02);g.gain.exponentialRampToValueAtTime(0.0001,c.currentTime+i*0.08+0.9);o.connect(g);g.connect(c.destination);o.start(c.currentTime+i*0.08);o.stop(c.currentTime+i*0.08+0.95);});}catch(e){}}' +
    'function startT(){if(iv)return;if(remSec<=0)remSec=totalSec;document.getElementById("st").textContent="Đang tập trung...";iv=setInterval(function(){remSec--;draw();if(remSec<=0){clearInterval(iv);iv=null;document.getElementById("st").textContent="Hoàn thành phiên tập trung";playChime();google.script.run.withSuccessHandler(function(r){document.getElementById("sc").textContent=r.sessions;document.getElementById("sm").textContent=r.minutes;}).recordFocusSession(Math.round(totalSec/60));}},1000);}' +
    'function pauseT(){if(iv){clearInterval(iv);iv=null;document.getElementById("st").textContent="Đang tạm dừng";}}' +
    'function resetT(){pauseT();remSec=totalSec;draw();document.getElementById("st").textContent="Sẵn sàng bắt đầu phiên tập trung";}' +
    '</script></body></html>'
  ).setTitle("Focus Studio").setWidth(300);
  SpreadsheetApp.getUi().showSidebar(html);
}
