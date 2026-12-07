/**
 * 請求書1枚を、シートのどのセルに何を書くか（A〜F の6列、36行）。
 * GAS（gas/main.js）とテストで使います。Excel 版（vba/modInvoiceMain.bas の WriteInvoice）は同じ配置です。
 */
var InvoiceLayout = (function () {
  "use strict";

  var COLS = 6;
  var ROWS = 36;
  var FIRST_LINE_ROW = 14; // 明細の1行目（1から数える）
  // Apps Script ではファイルを読む順番が決まっていないので、使うときに探す
  function lib() {
    return typeof InvoiceLogic !== "undefined" ? InvoiceLogic : require("./logic.js");
  }

  function grid() {
    var g = [];
    for (var r = 0; r < ROWS; r++) {
      var row = [];
      for (var c = 0; c < COLS; c++) row.push("");
      g.push(row);
    }
    return g;
  }

  function put(g, a1, value) {
    var m = /^([A-F])(\d+)$/.exec(a1);
    g[Number(m[2]) - 1]["ABCDEF".indexOf(m[1])] = value;
  }

  /**
   * 戻り値: { values: 36行×6列の配列, lineRows: [最初, 最後], totalRows: {...} }
   * 数のセルには数を入れ（書式はシート側で付ける）、見せる文だけ文字にします。
   */
  function build(inv, settingsIn) {
    var L = lib();
    var s = L.settingsWith(settingsIn);
    var g = grid();
    var c = inv.customer;
    put(g, "A1", "請求書");
    put(g, "E2", "請求書番号");
    put(g, "F2", inv.number);
    put(g, "E3", "請求日");
    put(g, "F3", L.jpDate(inv.issueDate));

    put(g, "A5", c.name + " " + c.honorific);
    put(g, "A6", c.zip ? "〒" + c.zip : "");
    put(g, "A7", c.address);
    put(g, "A8", c.person ? c.person + " 様" : "");

    put(g, "D5", s.自社名);
    put(g, "D6", s.郵便番号 ? "〒" + s.郵便番号 : "");
    put(g, "D7", s.住所);
    put(g, "D8", s.電話 ? "電話 " + s.電話 : "");
    put(g, "D9", "登録番号 " + s.登録番号);

    put(g, "A10", "下記のとおり、ご請求申し上げます。");
    put(g, "A11", "ご請求金額（税込）");
    put(g, "C11", inv.total);
    put(g, "D11", "お支払期限");
    put(g, "E11", L.jpDate(inv.dueDate));

    var head = ["品目", "数量", "単位", "単価", "税率", "金額"];
    for (var i = 0; i < COLS; i++) g[FIRST_LINE_ROW - 2][i] = head[i];
    inv.lines.forEach(function (l, k) {
      g[FIRST_LINE_ROW - 1 + k] = [
        l.item + (l.reduced ? " ※" : ""),
        Number(L.qtyText(l.qty)),
        l.unit,
        l.unitPrice,
        l.rate + "%",
        l.amount
      ];
    });

    var r = FIRST_LINE_ROW + L.MAX_LINES; // 明細のあと（29行目）
    put(g, "D" + r, "小計（税抜）");
    put(g, "F" + r, inv.subtotal);
    var row = r + 1;
    inv.byRate.forEach(function (b) {
      put(g, "B" + row, b.rate + "%対象" + (b.rate === 8 ? "（軽減税率）" : ""));
      put(g, "C" + row, b.base);
      put(g, "D" + row, "消費税（" + b.rate + "%）");
      put(g, "F" + row, b.tax);
      row++;
    });
    var totalRow = row;
    put(g, "D" + row, "合計（税込）");
    put(g, "F" + row, inv.total);
    row++;
    if (inv.hasReduced) put(g, "A" + row, "※は軽減税率（8%）の対象です。");
    put(g, "A" + (ROWS - 2), "お振込先：" + s.振込先);
    var notes = inv.lines.map(function (l) { return l.note; }).filter(Boolean);
    put(g, "A" + ROWS, notes.length ? "備考：" + notes.join("／") : "");
    return {
      values: g,
      lineRows: [FIRST_LINE_ROW, FIRST_LINE_ROW + L.MAX_LINES - 1],
      totalRow: totalRow,
      subtotalRow: r
    };
  }

  return { COLS: COLS, ROWS: ROWS, FIRST_LINE_ROW: FIRST_LINE_ROW, build: build };
})();

if (typeof module !== "undefined" && module.exports) {
  module.exports = InvoiceLayout;
}
