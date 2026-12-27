/**
 * Google スプレッドシートの側の処理（メニュー・表の用意・請求書の PDF づくり）。
 * 計算と確認は gas/logic.js（InvoiceLogic）、セルの配置は gas/layout.js（InvoiceLayout）にあります。
 *
 * - メールは送りません。PDF を Google ドライブのフォルダに置くところまでです。
 * - 1回の実行は5分で区切ります（Apps Script は6分で止まるため）。残りは、もう一度押すと続きから作ります。
 * - 作った請求書は「作成済み」の表に書き、同じ番号は二度作りません。
 */

var SHEETS = {
  data: "請求データ",
  customers: "取引先",
  settings: "設定",
  done: "作成済み",
  check: "確認の結果",
  print: "印刷用"
};
var DONE_HEADERS = ["請求書番号", "取引先名", "合計（税込）", "ファイル名", "ファイルの場所", "作った日時"];
var FOLDER_KEY = "PDFの保存先フォルダID";
var TIME_BUDGET_MS = 5 * 60 * 1000;
var PAUSE_MS = 1500; // PDF の書き出しを続けて呼ぶと断られることがあるので、間をあける

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("請求書")
    .addItem("表を用意する（はじめに1回）", "setupSheets")
    .addItem("確かめる（作らない）", "checkInvoices")
    .addItem("請求書の PDF を作る", "createInvoices")
    .addToUi();
}

function ss_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function sheet_(name, headers) {
  var ss = ss_();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers) {
      sh.appendRow(headers);
      sh.setFrozenRows(1);
    }
  }
  return sh;
}

// 表に書く文字が、数（001 → 1）・日付（2026-12）・式（= で始まる品目）に変わらないように、先頭に ' を付ける。
// ' は「文字として入れる」というしるしで、セルの値には入らない
function asText_(v) {
  return typeof v === "string" && v !== "" ? "'" + v : v;
}

function rowsAsText_(rows) {
  return rows.map(function (row) { return row.map(asText_); });
}

// 番号とコードの列を「書式なしテキスト」にする（人が打った 001 や 2026-12 が変わらないように）
function textColumns_(name, headers, columns) {
  var isNew = !ss_().getSheetByName(name);
  var sh = sheet_(name, headers);
  if (!isNew) return;
  columns.forEach(function (h) {
    sh.getRange(2, headers.indexOf(h) + 1, sh.getMaxRows() - 1, 1).setNumberFormat("@");
  });
}

function setupSheets() {
  textColumns_(SHEETS.data, InvoiceLogic.DATA_HEADERS, ["請求書番号", "取引先コード"]);
  textColumns_(SHEETS.customers, InvoiceLogic.CUSTOMER_HEADERS, ["取引先コード"]);
  var st = ss_().getSheetByName(SHEETS.settings);
  if (!st) {
    st = sheet_(SHEETS.settings, ["項目", "値"]);
    Object.keys(InvoiceLogic.DEFAULT_SETTINGS).forEach(function (k) {
      st.appendRow([k, InvoiceLogic.DEFAULT_SETTINGS[k]]);
    });
    st.appendRow([FOLDER_KEY, ""]);
  }
  sheet_(SHEETS.done, DONE_HEADERS);
  notify_("表を用意しました。「設定」に自社名・登録番号・振込先を入れてから、「確かめる」を押してください。");
}

// 見出しの行をキーにして、行をオブジェクトにする
function readObjects_(name) {
  var sh = ss_().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  var values = sh.getDataRange().getValues();
  var head = values[0].map(function (h) { return String(h).trim(); });
  return values.slice(1).map(function (row) {
    var o = {};
    head.forEach(function (h, i) { if (h) o[h] = row[i]; });
    return o;
  });
}

function readSettings_() {
  var s = {};
  readObjects_(SHEETS.settings).forEach(function (r) {
    var k = String(r["項目"] || "").trim();
    if (k) s[k] = r["値"];
  });
  return s;
}

function readDone_() {
  return readObjects_(SHEETS.done).map(function (r) { return { number: String(r["請求書番号"]), total: r["合計（税込）"] }; });
}

function planNow_() {
  return InvoiceLogic.plan(
    readObjects_(SHEETS.data),
    readObjects_(SHEETS.customers),
    readSettings_(),
    readDone_()
  );
}

// 「確認の結果」に、作るもの・作らないものと理由を書く
function writeCheck_(result) {
  var sh = sheet_(SHEETS.check);
  sh.clear();
  var rows = [["請求書番号", "どうなるか", "取引先", "合計（税込）", "直すところ"]];
  result.invoices.forEach(function (inv) {
    rows.push([inv.number, "作る", inv.customer.name, inv.total, ""]);
  });
  result.skipped.forEach(function (s) {
    rows.push([s.number, s.reason, "", "", s.errors.join("\n")]);
  });
  result.settingsErrors.forEach(function (e) {
    rows.push(["（設定）", "直してください", "", "", e]);
  });
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rowsAsText_(rows));
  sh.setFrozenRows(1);
  return InvoiceLogic.summary(result);
}

function checkInvoices() {
  var result = planNow_();
  notify_(writeCheck_(result) + "\n詳しくは「確認の結果」を見てください。");
  return result;
}

function folder_() {
  var settings = readSettings_();
  var id = String(settings[FOLDER_KEY] || "").trim();
  if (id) return DriveApp.getFolderById(id);
  var folder = DriveApp.createFolder("請求書PDF");
  var st = ss_().getSheetByName(SHEETS.settings);
  var values = st.getDataRange().getValues();
  for (var i = 0; i < values.length; i++) {
    if (String(values[i][0]).trim() === FOLDER_KEY) {
      st.getRange(i + 1, 2).setValue(folder.getId());
      return folder;
    }
  }
  st.appendRow([FOLDER_KEY, folder.getId()]);
  return folder;
}

// 請求書1枚を「印刷用」のシートに書く
function writeInvoice_(sh, inv, settings) {
  var layout = InvoiceLayout.build(inv, settings);
  sh.clear();
  sh.getRange(1, 1, InvoiceLayout.ROWS, InvoiceLayout.COLS).setValues(rowsAsText_(layout.values));
  sh.getRange("A1:F1").merge().setFontSize(20).setFontWeight("bold").setHorizontalAlignment("center");
  sh.getRange("A5").setFontSize(14).setFontWeight("bold");
  sh.getRange("A11:C11").setFontWeight("bold").setFontSize(13);
  var head = InvoiceLayout.FIRST_LINE_ROW - 1;
  sh.getRange(head, 1, 1, 6).setFontWeight("bold").setBackground("#eeeeee");
  sh.getRange(head, 1, layout.lineRows[1] - head + 1, 6).setBorder(true, true, true, true, true, true);
  sh.getRange("C11").setNumberFormat("¥#,##0");
  sh.getRange(layout.lineRows[0], 4, layout.lineRows[1] - layout.lineRows[0] + 1, 1).setNumberFormat("#,##0");
  sh.getRange(layout.lineRows[0], 6, layout.lineRows[1] - layout.lineRows[0] + 1, 1).setNumberFormat("#,##0");
  sh.getRange(layout.subtotalRow, 3, layout.totalRow - layout.subtotalRow + 1, 4).setNumberFormat("#,##0");
  sh.getRange(layout.totalRow, 4, 1, 3).setFontWeight("bold");
  sh.setColumnWidth(1, 240);
  for (var c = 2; c <= 5; c++) sh.setColumnWidth(c, 90);
  sh.setColumnWidth(6, 130); // 請求書番号（INV-20261225-C001 など）が1行に入る幅
  // 長い品目・住所・備考などは、切らずに折り返す
  var count = layout.lineRows[1] - layout.lineRows[0] + 1;
  sh.getRange(layout.lineRows[0], 1, count, 6).setWrap(true).setVerticalAlignment("top");
  sh.getRange(layout.lineRows[0], 5, count, 1).setHorizontalAlignment("right");
  sh.getRange("F2").setWrap(true);
  sh.autoResizeRows(2, 1);
  sh.autoResizeRows(layout.lineRows[0], count);
  // つないだセルは高さが自動で変わらないので、行の数から決める（前の請求書の高さも、ここで元に戻る）
  layout.wraps.forEach(function (w) { sh.getRange(w.range).merge().setWrap(true).setVerticalAlignment("top"); });
  Object.keys(layout.rowLines).forEach(function (r) {
    sh.setRowHeight(Number(r), layout.rowLines[r] * (Number(r) === 5 ? 28 : 21));
  });
}

// シート1枚を A4 縦の PDF にする URL（Google の書き出しの決まり）
function exportUrl_(spreadsheetId, sheetId) {
  var params = {
    format: "pdf", size: "A4", portrait: "true", fitw: "true", gridlines: "false",
    printtitle: "false", sheetnames: "false", pagenum: "UNDEFINED", fzr: "false",
    top_margin: "0.6", bottom_margin: "0.6", left_margin: "0.6", right_margin: "0.6",
    gid: String(sheetId)
  };
  return "https://docs.google.com/spreadsheets/d/" + spreadsheetId + "/export?" +
    Object.keys(params).map(function (k) { return k + "=" + encodeURIComponent(params[k]); }).join("&");
}

function exportPdf_(sh, fileName) {
  var url = exportUrl_(ss_().getId(), sh.getSheetId());
  var opts = { headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() }, muteHttpExceptions: true };
  for (var attempt = 0; attempt < 3; attempt++) {
    var res = UrlFetchApp.fetch(url, opts);
    var code = res.getResponseCode();
    if (code === 200) return res.getBlob().setName(fileName);
    if (code !== 429) throw new Error("PDF の書き出しに失敗しました（" + code + "）");
    Utilities.sleep(PAUSE_MS * (attempt + 2)); // 混んでいるときは待ってやり直す
  }
  throw new Error("PDF の書き出しが混んでいて、続けられませんでした。時間をおいてもう一度押してください");
}

function createInvoices() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) {
    notify_("ほかの人が作っている最中です。終わってからもう一度押してください。");
    return null;
  }
  var started = Date.now();
  var made = [];
  var left = 0;
  var failed = "";
  try {
    var result = planNow_();
    var summary = writeCheck_(result);
    if (!result.invoices.length) {
      notify_("作る請求書がありません（" + summary + "）。「確認の結果」を見てください。");
      return { made: made, left: 0, result: result };
    }
    var settings = readSettings_();
    var folder = folder_();
    var printSheet = sheet_(SHEETS.print);
    var doneSheet = sheet_(SHEETS.done, DONE_HEADERS);
    for (var i = 0; i < result.invoices.length; i++) {
      if (Date.now() - started > TIME_BUDGET_MS) {
        left = result.invoices.length - i;
        break;
      }
      var inv = result.invoices[i];
      writeInvoice_(printSheet, inv, settings);
      SpreadsheetApp.flush();
      try {
        var file = folder.createFile(exportPdf_(printSheet, inv.fileName));
      } catch (e) {
        failed = inv.number + "：" + e.message;
        left = result.invoices.length - i;
        break;
      }
      doneSheet.appendRow([asText_(inv.number), asText_(inv.customer.name), inv.total, asText_(inv.fileName), file.getUrl(), new Date()]);
      made.push(inv.number);
      if (i < result.invoices.length - 1) Utilities.sleep(PAUSE_MS);
    }
  } finally {
    lock.releaseLock();
  }
  var msg = "請求書を " + made.length + "件 作りました。";
  if (failed) msg += "\n止まったところ：" + failed;
  if (left) msg += "\n残り " + left + "件 は、もう一度「請求書の PDF を作る」を押すと、続きから作ります。";
  notify_(msg);
  return { made: made, left: left, failed: failed };
}

// メニューから動かしたときは画面に出す。トリガーやテストのときは記録だけ
function notify_(message) {
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (e) {
    console.log(message);
  }
}
