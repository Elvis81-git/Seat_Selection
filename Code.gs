/**
 * 年底聚餐選位 — Apps Script 後端
 *
 * 使用方式：
 * 1. 開一個新的 Google 試算表
 * 2. 擴充功能 → Apps Script，貼上這份程式碼
 * 3. 執行一次 setup() 建立「選位紀錄」工作表
 * 4. 部署 → 新增部署作業 → 網頁應用程式
 *    執行身分：我；存取權：所有人
 * 5. 把部署網址給 Leo 填進網站
 */

var SHEET_NAME = "選位紀錄";
var SEAT_MIN = 9;
var SEAT_MAX = 42;

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["編號", "姓名", "選取時間"]);
    sheet.getRange(1, 1, 1, 3).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  return "setup 完成";
}

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    setup();
    sheet = ss.getSheetByName(SHEET_NAME);
  }
  return sheet;
}

function readSeats_() {
  var sheet = getSheet_();
  var last = sheet.getLastRow();
  var seats = {};
  if (last < 2) return seats;
  var values = sheet.getRange(2, 1, last - 1, 2).getValues();
  for (var i = 0; i < values.length; i++) {
    var seat = Number(values[i][0]);
    var name = String(values[i][1] || "").trim();
    if (seat && name) seats[seat] = name;
  }
  return seats;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/** 查詢目前所有已選位置：{ ok:true, seats:{ "17":"潘誼", ... } } */
function doGet() {
  return jsonOut_({ ok: true, seats: readSeats_() });
}

/**
 * 選位：POST JSON { seat: 17, name: "潘誼" }
 * 用 LockService 排隊處理，先搶先贏：
 * - 位置已被選 → { ok:false, error:"taken" }
 * - 姓名已選過 → { ok:false, error:"duplicate", seat: 已選編號 }
 * - 成功 → { ok:true }
 */
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);

    var data;
    try {
      data = JSON.parse(e.postData.contents);
    } catch (err) {
      return jsonOut_({ ok: false, error: "bad_request" });
    }

    var seat = Number(data.seat);
    var name = String(data.name || "").trim().slice(0, 20);

    if (!Number.isInteger(seat) || seat < SEAT_MIN || seat > SEAT_MAX || !name) {
      return jsonOut_({ ok: false, error: "invalid" });
    }

    var seats = readSeats_();

    if (seats[seat]) {
      return jsonOut_({ ok: false, error: "taken" });
    }
    for (var key in seats) {
      if (seats[key] === name) {
        return jsonOut_({ ok: false, error: "duplicate", seat: Number(key) });
      }
    }

    getSheet_().appendRow([seat, name, new Date()]);
    return jsonOut_({ ok: true, seat: seat, name: name });
  } catch (err) {
    return jsonOut_({ ok: false, error: "server_error" });
  } finally {
    lock.releaseLock();
  }
}
