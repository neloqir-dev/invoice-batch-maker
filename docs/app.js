// デモの画面の動き。計算と確認は logic.js（gas/logic.js のコピー）が行う。
// 何も送らず、何も保存しない（画面を閉じると元に戻る）。
(function () {
  "use strict";
  var L = window.InvoiceLogic;
  var SAMPLE = window.INVOICE_SAMPLE;
  var EDIT_COLS = L.DATA_HEADERS;
  var state;

  function clone(x) { return JSON.parse(JSON.stringify(x)); }
  function $(id) { return document.getElementById(id); }
  function el(tag, attrs, children) {
    var e = document.createElement(tag);
    Object.keys(attrs || {}).forEach(function (k) {
      if (k === "text") e.textContent = attrs[k];
      else if (k === "class") e.className = attrs[k];
      else e.setAttribute(k, attrs[k]);
    });
    (children || []).forEach(function (c) { if (c) e.appendChild(c); });
    return e;
  }

  function reset() {
    state = { rows: clone(SAMPLE.rows), customers: clone(SAMPLE.customers), settings: clone(SAMPLE.settings), done: [] };
    renderAll();
    $("summary").textContent = "「確かめる」か「請求書を作る」を押してください。";
    $("skipped").innerHTML = "";
    $("invoices").innerHTML = "";
  }

  // ---- 表 ----
  function renderData() {
    var t = $("data-grid");
    t.innerHTML = "";
    var head = el("tr", {}, [el("th", { class: "rownum", text: "" })].concat(EDIT_COLS.map(function (h) { return el("th", { scope: "col", text: h }); })));
    t.appendChild(el("thead", {}, [head]));
    var body = el("tbody");
    state.rows.forEach(function (row, i) {
      var tr = el("tr", {}, [el("th", { class: "rownum", scope: "row", text: String(i + 2) })]);
      EDIT_COLS.forEach(function (h) {
        var input = el("input", { type: "text", value: row[h] || "", "aria-label": (i + 2) + "行目の" + h, "data-col": h });
        if (["数量", "単価", "税率"].indexOf(h) >= 0) input.className = "num";
        input.addEventListener("input", function () { row[h] = input.value; });
        tr.appendChild(el("td", {}, [input]));
      });
      body.appendChild(tr);
    });
    t.appendChild(body);
  }

  function renderSimple(tableId, headers, rows) {
    var t = $(tableId);
    t.innerHTML = "";
    t.appendChild(el("thead", {}, [el("tr", {}, headers.map(function (h) { return el("th", { scope: "col", text: h }); }))]));
    var body = el("tbody");
    rows.forEach(function (r) {
      body.appendChild(el("tr", {}, headers.map(function (h) { return el("td", { text: r[h] === undefined ? "" : String(r[h]) }); })));
    });
    if (!rows.length) body.appendChild(el("tr", {}, [el("td", { colspan: String(headers.length), class: "empty", text: "まだありません" })]));
    t.appendChild(body);
  }

  var CHOICES = { 端数処理: ["切り捨て", "四捨五入", "切り上げ"], 支払期限: ["翌月末", "当月末", "30日後"] };
  function renderSettings() {
    var dl = $("settings");
    dl.innerHTML = "";
    Object.keys(L.DEFAULT_SETTINGS).forEach(function (k) {
      var id = "set-" + k;
      var field;
      if (CHOICES[k]) {
        field = el("select", { id: id }, CHOICES[k].map(function (c) { return el("option", { value: c, text: c }); }));
        field.value = state.settings[k] || L.DEFAULT_SETTINGS[k];
      } else {
        field = el("input", { id: id, type: "text", value: state.settings[k] || "" });
      }
      field.addEventListener("input", function () { state.settings[k] = field.value; });
      field.addEventListener("change", function () { state.settings[k] = field.value; });
      dl.appendChild(el("dt", {}, [el("label", { for: id, text: k })]));
      dl.appendChild(el("dd", {}, [field]));
    });
  }

  function renderDone() {
    renderSimple("done-grid", ["請求書番号", "取引先名", "合計（税込）", "ファイル名"], state.done);
    $("done-count").textContent = String(state.done.length);
  }

  function renderAll() {
    renderData();
    renderSimple("customer-grid", L.CUSTOMER_HEADERS, state.customers);
    renderSettings();
    renderDone();
  }

  // ---- 結果 ----
  function renderSkipped(result) {
    var ul = $("skipped");
    ul.innerHTML = "";
    result.skipped.forEach(function (s) {
      var cls = s.reason === "作成済みなので飛ばしました" ? "skip done" : "skip bad";
      var li = el("li", { class: cls }, [
        el("p", {}, [el("b", { text: s.number }), document.createTextNode("　" + s.reason)])
      ]);
      if (s.errors.length) li.appendChild(el("ul", {}, s.errors.map(function (e) { return el("li", { text: e }); })));
      ul.appendChild(li);
    });
  }

  function invoiceCard(inv, settings, mode) {
    var s = L.settingsWith(settings);
    var c = inv.customer;
    var lines = inv.lines.map(function (l) {
      return el("tr", {}, [
        el("td", { text: l.item + (l.reduced ? " ※" : "") }),
        el("td", { class: "num", text: L.qtyText(l.qty) }),
        el("td", { text: l.unit }),
        el("td", { class: "num", text: l.unitPrice.toLocaleString("ja-JP") }),
        el("td", { class: "num", text: l.rate + "%" }),
        el("td", { class: "num", text: l.amount.toLocaleString("ja-JP") })
      ]);
    });
    var rates = inv.byRate.map(function (b) {
      return el("tr", {}, [
        el("th", { scope: "row", text: b.rate + "%対象" + (b.rate === 8 ? "（軽減税率）" : "") }),
        el("td", { class: "num", text: L.yen(b.base) }),
        el("td", { text: "消費税" }),
        el("td", { class: "num", text: L.yen(b.tax) })
      ]);
    });
    var notes = inv.lines.map(function (l) { return l.note; }).filter(Boolean);
    var art = el("article", { class: "paper", "aria-label": "請求書 " + inv.number }, [
      el("div", { class: "paper-actions" }, [
        el("span", { class: "file", text: mode === "made" ? "作った PDF：" + inv.fileName : "作る予定：" + inv.fileName }),
        el("button", { type: "button", class: "ghost print", "data-number": inv.number, text: "この1枚を印刷" })
      ]),
      el("h3", { text: "請求書" }),
      el("dl", { class: "meta" }, [
        el("dt", { text: "請求書番号" }), el("dd", { text: inv.number }),
        el("dt", { text: "請求日" }), el("dd", { text: L.jpDate(inv.issueDate) })
      ]),
      el("div", { class: "parties" }, [
        el("div", { class: "to" }, [
          el("p", { class: "name", text: c.name + "\u00a0" + c.honorific }),
          c.zip ? el("p", { text: "〒" + c.zip }) : null,
          el("p", { text: c.address }),
          c.person ? el("p", { text: c.person + " 様" }) : null
        ]),
        el("div", { class: "from" }, [
          el("p", { class: "name", text: s.自社名 }),
          s.郵便番号 ? el("p", { text: "〒" + s.郵便番号 }) : null,
          el("p", { text: s.住所 }),
          s.電話 ? el("p", { text: "電話 " + s.電話 }) : null,
          el("p", { text: "登録番号 " + s.登録番号 }),
          el("span", { class: "stamp", "aria-hidden": "true", text: "見本" })
        ])
      ]),
      el("p", { class: "lead-in", text: "下記のとおり、ご請求申し上げます。" }),
      el("div", { class: "amount" }, [
        el("p", {}, [el("span", { text: "ご請求金額（税込）" }), el("strong", { text: L.yen(inv.total) })]),
        el("p", {}, [el("span", { text: "お支払期限" }), el("b", { text: L.jpDate(inv.dueDate) })])
      ]),
      el("table", { class: "lines" }, [
        el("thead", {}, [el("tr", {}, ["品目", "数量", "単位", "単価", "税率", "金額"].map(function (h) { return el("th", { scope: "col", text: h }); }))]),
        el("tbody", {}, lines)
      ]),
      el("table", { class: "totals" }, [el("tbody", {}, [
        el("tr", {}, [el("th", { scope: "row", text: "小計（税抜）" }), el("td", { class: "num", colspan: "3", text: L.yen(inv.subtotal) })])
      ].concat(rates).concat([
        el("tr", { class: "grand" }, [el("th", { scope: "row", text: "合計（税込）" }), el("td", { class: "num", colspan: "3", text: L.yen(inv.total) })])
      ]))]),
      inv.hasReduced ? el("p", { class: "small", text: "※は軽減税率（8%）の対象です。" }) : null,
      el("p", { class: "small", text: "お振込先：" + s.振込先 }),
      notes.length ? el("p", { class: "small", text: "備考：" + notes.join("／") }) : null
    ]);
    return art;
  }

  function show(result, mode) {
    var text = L.summary(result);
    if (result.settingsErrors.length) text += "。「設定」を直してください：" + result.settingsErrors.join("／");
    if (mode === "made") text = "作りました（" + text + "）";
    $("summary").textContent = text;
    renderSkipped(result);
    var box = $("invoices");
    box.innerHTML = "";
    result.invoices.forEach(function (inv) { box.appendChild(invoiceCard(inv, state.settings, mode)); });
  }

  function plan() {
    return L.plan(state.rows, state.customers, state.settings, state.done.map(function (d) { return { number: d.請求書番号, total: d["合計（税込）"] }; }));
  }

  $("check").addEventListener("click", function () { show(plan(), "check"); });
  $("make").addEventListener("click", function () {
    var result = plan();
    show(result, "made");
    result.invoices.forEach(function (inv) {
      state.done.push({ 請求書番号: inv.number, 取引先名: inv.customer.name, "合計（税込）": L.yen(inv.total), ファイル名: inv.fileName });
    });
    renderDone();
  });
  $("add-row").addEventListener("click", function () {
    state.rows.push({});
    renderData();
    var inputs = $("data-grid").querySelectorAll("tbody tr:last-child input");
    if (inputs[1]) inputs[1].focus();
  });
  $("reset").addEventListener("click", reset);
  $("clear-done").addEventListener("click", function () { state.done = []; renderDone(); });

  $("invoices").addEventListener("click", function (e) {
    var b = e.target.closest("button.print");
    if (!b) return;
    var card = b.closest(".paper");
    document.querySelectorAll(".paper").forEach(function (p) { p.classList.toggle("print-target", p === card); });
    document.body.classList.add("printing-one");
    window.print();
    document.body.classList.remove("printing-one");
  });

  // タブ
  var tabs = Array.prototype.slice.call(document.querySelectorAll('[role="tab"]'));
  function select(tab) {
    tabs.forEach(function (t) {
      var on = t === tab;
      t.setAttribute("aria-selected", String(on));
      t.tabIndex = on ? 0 : -1;
      $(t.getAttribute("aria-controls")).hidden = !on;
    });
  }
  tabs.forEach(function (t, i) {
    t.tabIndex = i === 0 ? 0 : -1;
    t.addEventListener("click", function () { select(t); });
    t.addEventListener("keydown", function (e) {
      var d = e.key === "ArrowRight" ? 1 : e.key === "ArrowLeft" ? -1 : 0;
      if (!d) return;
      var next = tabs[(i + d + tabs.length) % tabs.length];
      select(next);
      next.focus();
    });
  });

  reset();
  // 画面の画像を撮るとき用：?view=made で、作ったあとの画面から始める
  var view = new URLSearchParams(location.search).get("view");
  if (view === "made") $("make").click();
  if (view === "check") $("check").click();
})();
