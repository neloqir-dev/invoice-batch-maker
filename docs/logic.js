/**
 * 請求書づくりの計算と確認（行のまとめ方・入力の確認・金額と消費税・ファイル名）。
 *
 * このファイルは、次の3か所で同じものを使います。
 *   ・Google Apps Script（gas/main.js から呼ぶ）
 *   ・デモ画面（docs/logic.js は、このファイルのコピーです）
 *   ・自動テスト（Node.js）
 * スプレッドシートやファイルには触れず、受け取った値から結果を返すだけにしています。
 * Excel 版（vba/）は、同じ決まりを VBA で書き直したものです（tests/cases.json の例で合わせています）。
 */
var InvoiceLogic = (function () {
  "use strict";

  // 「請求データ」の列（1行が明細1行）
  var DATA_HEADERS = ["請求書番号", "取引先コード", "請求日", "支払期限", "品目", "数量", "単位", "単価", "税率", "備考"];
  // 「取引先」の列
  var CUSTOMER_HEADERS = ["取引先コード", "取引先名", "敬称", "郵便番号", "住所", "担当者"];

  var MAX_LINES = 15; // ひな形の明細の行数
  var RATES = [10, 8];
  var ROUNDINGS = ["切り捨て", "四捨五入", "切り上げ"];
  var DUE_RULES = ["翌月末", "当月末", "30日後"];

  var DEFAULT_SETTINGS = {
    自社名: "",
    登録番号: "",
    郵便番号: "",
    住所: "",
    電話: "",
    振込先: "",
    端数処理: "切り捨て",
    支払期限: "翌月末",
    番号の頭: "INV-"
  };

  function settingsWith(overrides) {
    var s = {};
    Object.keys(DEFAULT_SETTINGS).forEach(function (k) { s[k] = DEFAULT_SETTINGS[k]; });
    Object.keys(overrides || {}).forEach(function (k) {
      var v = overrides[k];
      if (v !== undefined && v !== null && String(v).trim() !== "") s[k] = String(v).trim();
    });
    return s;
  }

  function text(v) {
    if (v === undefined || v === null) return "";
    return String(v).replace(/　/g, " ").trim();
  }

  function pad(n, w) {
    var s = String(n);
    while (s.length < w) s = "0" + s;
    return s;
  }

  function isDateValue(v) {
    return v instanceof Date || !!(v && typeof v.getFullYear === "function");
  }

  // 日付を "YYYY-MM-DD" にそろえる。読めなければ ""。
  function normalizeDate(v) {
    if (isDateValue(v)) {
      if (isNaN(v.getTime())) return "";
      return v.getFullYear() + "-" + pad(v.getMonth() + 1, 2) + "-" + pad(v.getDate(), 2);
    }
    var t = text(v)
      .replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xfee0); })
      .replace(/年|月/g, "-").replace(/日/g, "").replace(/\//g, "-");
    var m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(t);
    if (!m) return "";
    var y = +m[1], mo = +m[2], d = +m[3];
    var check = new Date(y, mo - 1, d);
    if (check.getFullYear() !== y || check.getMonth() !== mo - 1 || check.getDate() !== d) return "";
    return y + "-" + pad(mo, 2) + "-" + pad(d, 2);
  }

  function lastDayOfMonth(y, m) { // m は 1〜12
    return new Date(y, m, 0).getDate();
  }

  function dueDateFor(issueDate, rule) {
    var p = issueDate.split("-").map(Number);
    var y = p[0], m = p[1], d = p[2];
    if (rule === "当月末") return y + "-" + pad(m, 2) + "-" + pad(lastDayOfMonth(y, m), 2);
    if (rule === "30日後") return normalizeDate(new Date(y, m - 1, d + 30));
    var ny = m === 12 ? y + 1 : y, nm = m === 12 ? 1 : m + 1; // 翌月末
    return ny + "-" + pad(nm, 2) + "-" + pad(lastDayOfMonth(ny, nm), 2);
  }

  // "1,200" や "１２００円" を数に。読めなければ NaN。
  function parseNumber(v) {
    if (typeof v === "number") return v;
    var t = text(v)
      .replace(/[０-９．－]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xfee0); })
      .replace(/[,，円¥￥\s]/g, "").replace(/^ー/, "-");
    if (!/^-?\d+(\.\d+)?$/.test(t)) return NaN;
    return Number(t);
  }

  function parseRate(v) {
    var t = text(v).replace(/[％%]/g, "").replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xfee0); });
    if (typeof v === "number" && v > 0 && v < 1) return Math.round(v * 100); // セルが 10% の書式で 0.1 のとき
    var n = Number(t);
    return RATES.indexOf(n) >= 0 ? n : NaN;
  }

  // 分子 / 100 を、決めた端数処理で整数にする（負の数は、0から遠ざけない向きで同じ処理）
  function roundHundredths(numerator, mode) {
    var sign = numerator < 0 ? -1 : 1;
    var n = Math.abs(numerator);
    var r;
    if (mode === "四捨五入") r = Math.floor((n + 50) / 100);
    else if (mode === "切り上げ") r = Math.ceil(n / 100);
    else r = Math.floor(n / 100);
    return sign * r + 0; // -0 を 0 に
  }

  function lineAmount(qty, unitPrice, mode) {
    var q100 = Math.round(qty * 100);
    return roundHundredths(q100 * unitPrice, mode);
  }

  function taxFor(base, rate, mode) {
    return roundHundredths(base * rate, mode);
  }

  function isBlankRow(row) {
    return DATA_HEADERS.every(function (h) { return text(row[h]) === ""; });
  }

  function checkSettings(settings) {
    var errors = [];
    if (!settings.自社名) errors.push("「設定」の自社名が空です");
    if (!/^T\d{13}$/.test(settings.登録番号)) errors.push("「設定」の登録番号は、T と13桁の数字で入れてください（適格請求書に要ります）");
    if (!settings.振込先) errors.push("「設定」の振込先が空です");
    if (ROUNDINGS.indexOf(settings.端数処理) < 0) errors.push("「設定」の端数処理は、" + ROUNDINGS.join("・") + " のどれかにしてください");
    if (DUE_RULES.indexOf(settings.支払期限) < 0) errors.push("「設定」の支払期限は、" + DUE_RULES.join("・") + " のどれかにしてください");
    return errors;
  }

  function customerMap(customers) {
    var map = Object.create(null); // "constructor" のような名前が来ても、もとからある物と混ざらないように
    (customers || []).forEach(function (c) {
      var code = text(c.取引先コード);
      if (!code) return;
      if (map[code]) { map[code].count++; return; } // 同じコードが2行あれば、どちらの宛先か決められない
      map[code] = {
        count: 1,
        code: code,
        name: text(c.取引先名),
        honorific: text(c.敬称) || "御中",
        zip: text(c.郵便番号),
        address: text(c.住所),
        person: text(c.担当者)
      };
    });
    return map;
  }

  // 1行を読む。rowNumber はシートの行番号（見出しが1行目なら、データは2行目から）。
  function readRow(row, rowNumber, settings) {
    var errors = [];
    function err(field, msg) { errors.push({ row: rowNumber, field: field, message: msg }); }

    // 「2026-12」のような番号は、表計算の側で日付に変わることがある。そのまま使うと、ちがう番号になる
    var asText = "が日付に変わっています。セルの表示形式を文字（書式なしテキスト）にして、入れ直してください";
    var badNumber = isDateValue(row.請求書番号);
    if (badNumber) err("請求書番号", "請求書番号" + asText);
    var code = isDateValue(row.取引先コード) ? "" : text(row.取引先コード);
    if (isDateValue(row.取引先コード)) err("取引先コード", "取引先コード" + asText);
    else if (!code) err("取引先コード", "取引先コードが空です");
    var issue = normalizeDate(row.請求日);
    if (!issue) err("請求日", "請求日が日付として読めません（例：2026-12-25）");
    var due = "";
    if (text(row.支払期限) !== "") {
      due = normalizeDate(row.支払期限);
      if (!due) err("支払期限", "支払期限が日付として読めません");
      else if (issue && due < issue) err("支払期限", "支払期限が請求日より前です");
    }
    var item = text(row.品目);
    if (!item) err("品目", "品目が空です");
    var qty = parseNumber(row.数量);
    if (isNaN(qty)) err("数量", "数量が数として読めません");
    else if (qty <= 0) err("数量", "数量は0より大きくしてください（値引きは、単価をマイナスにします）");
    else if (Math.abs(Math.round(qty * 100) - qty * 100) > 1e-6) err("数量", "数量は小数第2位までにしてください");
    var price = parseNumber(row.単価);
    if (isNaN(price)) err("単価", "単価が数として読めません");
    else if (Math.round(price) !== price) err("単価", "単価は円の整数にしてください");
    var rate = parseRate(row.税率);
    if (isNaN(rate)) err("税率", "税率は 10 か 8 にしてください（8 は軽減税率）");

    return {
      errors: errors,
      line: {
        row: rowNumber,
        number: badNumber ? "" : text(row.請求書番号),
        badNumber: badNumber,
        code: code,
        issueDate: issue,
        dueDate: due,
        item: item,
        qty: qty,
        unit: text(row.単位),
        unitPrice: price,
        rate: rate,
        reduced: rate === 8,
        note: text(row.備考),
        amount: errors.length ? 0 : lineAmount(qty, price, settings.端数処理)
      }
    };
  }

  function safeFileName(s) {
    return String(s).replace(/[\\/:*?"<>|\r\n\t]/g, "_").replace(/\s+/g, " ").trim();
  }

  function fileNameFor(invoice) {
    return safeFileName("請求書_" + invoice.number + "_" + invoice.customer.name) + ".pdf";
  }

  /**
   * 表の行から、請求書を組み立てる。
   *   rows      : 「請求データ」の行（見出しの名前をキーにしたもの）
   *   customers : 「取引先」の行
   *   settings  : 「設定」（settingsWith を通す前のものでもよい）
   *   done      : すでに作った請求書の配列（作り直さない）。番号だけか、{ number, total }。
   *               total があれば、いまの表の合計とくらべ、ちがうときは理由に書く（あとから足した行に気づくため）
   * 戻り値: { settingsErrors, invoices: [...], skipped: [...], rowErrors: [...] }
   *   invoices は作ってよいもの、skipped は作らないもの（理由つき）。
   */
  function plan(rows, customers, settings, done) {
    var s = settingsWith(settings);
    var settingsErrors = checkSettings(s);
    var cmap = customerMap(customers);
    var doneSet = Object.create(null);
    (done || []).forEach(function (d) {
      var isObject = d !== null && typeof d === "object";
      doneSet[text(isObject ? d.number : d)] = { total: isObject ? parseNumber(d.total) : NaN };
    });

    var groups = Object.create(null);
    var order = [];
    var rowErrors = [];
    (rows || []).forEach(function (row, i) {
      if (isBlankRow(row)) return;
      var r = readRow(row, i + 2, s);
      rowErrors = rowErrors.concat(r.errors);
      var line = r.line;
      var key;
      if (line.badNumber) key = "（番号を決められない行 " + line.row + "）";
      else if (line.number) key = line.number;
      else if (line.code && line.issueDate) key = s.番号の頭 + line.issueDate.replace(/-/g, "") + "-" + line.code;
      else key = "（番号を決められない行 " + line.row + "）";
      if (!groups[key]) { groups[key] = { number: key, lines: [], errors: [] }; order.push(key); }
      groups[key].lines.push(line);
      r.errors.forEach(function (e) { groups[key].errors.push(e.row + "行目の" + e.field + "：" + e.message); });
    });

    var invoices = [];
    var skipped = [];
    order.forEach(function (key) {
      var g = groups[key];
      var first = g.lines[0];
      var errors = g.errors.slice();
      var codes = unique(g.lines.map(function (l) { return l.code; }));
      var dates = unique(g.lines.map(function (l) { return l.issueDate; }));
      var dues = unique(g.lines.map(function (l) { return l.dueDate; }).filter(Boolean));
      if (codes.length > 1) errors.push("同じ請求書番号に、別の取引先が入っています（" + codes.join("・") + "）");
      if (dates.length > 1) errors.push("同じ請求書番号に、別の請求日が入っています（" + dates.join("・") + "）");
      if (dues.length > 1) errors.push("同じ請求書番号に、別の支払期限が入っています（" + dues.join("・") + "）");
      var customer = cmap[first.code];
      if (first.code && !customer) errors.push("取引先「" + first.code + "」が「取引先」の表にありません");
      else if (customer && customer.count > 1) errors.push("取引先「" + first.code + "」が「取引先」の表に" + customer.count + "行あります。1行にしてください");
      else if (customer && !customer.name) errors.push("取引先「" + first.code + "」の取引先名が空です");
      if (g.lines.length > MAX_LINES) errors.push("明細が" + MAX_LINES + "行を超えています（" + g.lines.length + "行）。請求書を分けてください");

      var inv = null;
      if (!errors.length) {
        inv = build(key, customer, g.lines, s);
        if (inv.total <= 0) errors.push("合計が0円以下です");
        inv.byRate.forEach(function (b) {
          if (b.base < 0) errors.push(b.rate + "%の対象の合計がマイナスです");
        });
      }
      if (errors.length) {
        skipped.push({ number: key, reason: "直すところがあります", errors: errors });
      } else if (doneSet[key]) {
        var before = doneSet[key].total;
        if (!isNaN(before) && before !== inv.total) {
          skipped.push({ number: key, reason: "作成済みですが、合計が変わっています", errors: [
            "作成済みの合計は " + yen(before) + "、いまの表では " + yen(inv.total) + " です。あとから足した行は、別の請求書番号を書くと作れます"
          ] });
        } else {
          skipped.push({ number: key, reason: "作成済みなので飛ばしました", errors: [] });
        }
      } else if (settingsErrors.length) {
        skipped.push({ number: key, reason: "「設定」を直してください", errors: settingsErrors.slice() });
      } else {
        invoices.push(inv);
      }
    });
    return { settingsErrors: settingsErrors, invoices: invoices, skipped: skipped, rowErrors: rowErrors };
  }

  function unique(list) {
    var seen = Object.create(null);
    return list.filter(function (x) { if (seen[x]) return false; seen[x] = true; return true; });
  }

  function build(number, customer, lines, s) {
    var mode = s.端数処理;
    var byRate = RATES.map(function (rate) {
      var base = 0;
      lines.forEach(function (l) { if (l.rate === rate) base += l.amount; });
      var has = lines.some(function (l) { return l.rate === rate; });
      return has ? { rate: rate, base: base, tax: taxFor(base, rate, mode) } : null;
    }).filter(Boolean);
    var subtotal = 0, taxTotal = 0;
    byRate.forEach(function (b) { subtotal += b.base; taxTotal += b.tax; });
    var issueDate = lines[0].issueDate;
    var due = lines.map(function (l) { return l.dueDate; }).filter(Boolean)[0] || dueDateFor(issueDate, s.支払期限);
    var inv = {
      number: number,
      customer: customer,
      issueDate: issueDate,
      dueDate: due,
      lines: lines.map(function (l) {
        return { item: l.item, qty: l.qty, unit: l.unit, unitPrice: l.unitPrice, rate: l.rate, reduced: l.reduced, amount: l.amount, note: l.note };
      }),
      byRate: byRate,
      subtotal: subtotal,
      taxTotal: taxTotal,
      total: subtotal + taxTotal,
      hasReduced: lines.some(function (l) { return l.reduced; }),
      rows: lines.map(function (l) { return l.row; })
    };
    inv.fileName = fileNameFor(inv);
    return inv;
  }

  function yen(n) {
    var sign = n < 0 ? "-" : "";
    return sign + "¥" + String(Math.abs(n)).replace(/\B(?=(\d{3})+(?!\d))/g, ",");
  }

  function jpDate(iso) {
    var p = iso.split("-");
    return p[0] + "年" + Number(p[1]) + "月" + Number(p[2]) + "日";
  }

  function qtyText(q) {
    return String(Math.round(q * 100) / 100);
  }

  // 結果のまとめの文（ログと画面に出す）
  function summary(result) {
    var made = result.invoices.length;
    var done = result.skipped.filter(function (s) { return s.reason === "作成済みなので飛ばしました"; }).length;
    var bad = result.skipped.length - done;
    var parts = ["作る請求書 " + made + "件"];
    if (done) parts.push("作成済みで飛ばす " + done + "件");
    if (bad) parts.push("直すところがあって作らない " + bad + "件");
    return parts.join("、");
  }

  return {
    DATA_HEADERS: DATA_HEADERS,
    CUSTOMER_HEADERS: CUSTOMER_HEADERS,
    DEFAULT_SETTINGS: DEFAULT_SETTINGS,
    MAX_LINES: MAX_LINES,
    settingsWith: settingsWith,
    checkSettings: checkSettings,
    normalizeDate: normalizeDate,
    dueDateFor: dueDateFor,
    parseNumber: parseNumber,
    parseRate: parseRate,
    lineAmount: lineAmount,
    taxFor: taxFor,
    safeFileName: safeFileName,
    plan: plan,
    yen: yen,
    jpDate: jpDate,
    qtyText: qtyText,
    summary: summary
  };
})();

// 自動テスト（Node.js）から読み込めるようにする。Apps Script とブラウザでは何もしない
if (typeof module !== "undefined" && module.exports) {
  module.exports = InvoiceLogic;
}
