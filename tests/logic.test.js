// 計算と確認の決まり（gas/logic.js）を確かめる。
const test = require("node:test");
const assert = require("node:assert/strict");
const L = require("../gas/logic.js");
const Layout = require("../gas/layout.js");
const cases = require("./cases.json");
const { readObjects, readSettings } = require("./helpers.js");

const rows = readObjects("請求データ.csv");
const customers = readObjects("取引先.csv");
const settings = readSettings();

test("金額の例（VBA と同じ表）", () => {
  for (const c of cases.lineAmount) assert.equal(L.lineAmount(c.qty, c.unitPrice, c.mode), c.expected, JSON.stringify(c));
  for (const c of cases.taxFor) assert.equal(L.taxFor(c.base, c.rate, c.mode), c.expected, JSON.stringify(c));
  for (const c of cases.dueDateFor) assert.equal(L.dueDateFor(c.issue, c.rule), c.expected, JSON.stringify(c));
});

test("見本のデータから、4件を作り、2件を理由つきで作らない", () => {
  const r = L.plan(rows, customers, settings, []);
  assert.deepEqual(r.settingsErrors, []);
  assert.deepEqual(r.invoices.map((i) => i.number), ["INV-20261225-C001", "INV-2026-0101", "INV-20261225-C003", "INV-20261220-C004"]);
  assert.deepEqual(r.skipped.map((s) => s.number), ["INV-20261225-C005", "INV-20261226-C001"]);
  assert.match(r.skipped[0].errors[0], /取引先「C005」が「取引先」の表にありません/);
  assert.match(r.skipped[1].errors[0], /12行目の税率/);
  assert.equal(L.summary(r), "作る請求書 4件、直すところがあって作らない 2件");
});

test("合計・税率ごとの消費税・支払期限", () => {
  const [a, b, c, d] = L.plan(rows, customers, settings, []).invoices;
  assert.deepEqual([a.subtotal, a.taxTotal, a.total, a.dueDate], [101000, 10100, 111100, "2027-01-31"]);
  assert.equal(a.customer.name, "株式会社みほん商事");
  assert.equal(a.lines.length, 3);
  assert.deepEqual([b.subtotal, b.taxTotal, b.total], [27000, 2700, 29700]);
  // 10% と 8%（軽減）を分けて、それぞれで1回だけ端数を処理する
  assert.deepEqual(c.byRate, [{ rate: 10, base: 20000, tax: 2000 }, { rate: 8, base: 1620, tax: 129 }]);
  assert.equal(c.total, 23749);
  assert.equal(c.hasReduced, true);
  assert.equal(c.customer.honorific, "様");
  assert.deepEqual([d.subtotal, d.total, d.dueDate], [57300, 63030, "2027-01-15"]);
  assert.equal(a.fileName, "請求書_INV-20261225-C001_株式会社みほん商事.pdf");
});

test("端数処理を変えると、消費税が変わる", () => {
  const r = L.plan(rows, customers, { ...settings, 端数処理: "四捨五入" }, []);
  assert.equal(r.invoices[2].byRate[1].tax, 130);
});

test("作成済みの番号は飛ばす（2回目に押しても、同じ請求書は作らない）", () => {
  const r = L.plan(rows, customers, settings, ["INV-20261225-C001", "INV-2026-0101"]);
  assert.deepEqual(r.invoices.map((i) => i.number), ["INV-20261225-C003", "INV-20261220-C004"]);
  assert.equal(r.skipped.filter((s) => s.reason === "作成済みなので飛ばしました").length, 2);
  assert.equal(L.summary(r), "作る請求書 2件、作成済みで飛ばす 2件、直すところがあって作らない 2件");
});

test("設定が足りないときは、1件も作らない", () => {
  const r = L.plan(rows, customers, { ...settings, 登録番号: "1234" }, []);
  assert.equal(r.invoices.length, 0);
  assert.match(r.settingsErrors[0], /登録番号/);
  const bad = L.plan(rows, customers, { ...settings, 端数処理: "まるめ", 支払期限: "来月" }, []);
  assert.equal(bad.settingsErrors.length, 2);
});

test("同じ番号に、別の取引先や請求日が混ざっていたら作らない", () => {
  const mixed = [
    { 請求書番号: "X-1", 取引先コード: "C001", 請求日: "2026-12-25", 品目: "a", 数量: "1", 単価: "100", 税率: "10" },
    { 請求書番号: "X-1", 取引先コード: "C002", 請求日: "2026-12-26", 品目: "b", 数量: "1", 単価: "100", 税率: "10" },
  ];
  const r = L.plan(mixed, customers, settings, []);
  assert.equal(r.invoices.length, 0);
  assert.equal(r.skipped[0].errors.length, 2);
});

test("入力の読み方（全角・カンマ・日付の書き方・セルの書式）", () => {
  assert.equal(L.parseNumber("1,200"), 1200);
  assert.equal(L.parseNumber("１２００円"), 1200);
  assert.equal(L.parseNumber("¥-3,000"), -3000);
  assert.ok(Number.isNaN(L.parseNumber("たくさん")));
  assert.equal(L.parseRate("10%"), 10);
  assert.equal(L.parseRate("８"), 8);
  assert.equal(L.parseRate(0.1), 10); // セルが % の書式
  assert.ok(Number.isNaN(L.parseRate("5")));
  assert.equal(L.normalizeDate("2026/12/5"), "2026-12-05");
  assert.equal(L.normalizeDate("2026年12月5日"), "2026-12-05");
  assert.equal(L.normalizeDate(new Date(2026, 11, 5)), "2026-12-05");
  assert.equal(L.normalizeDate("2026-02-30"), "");
  assert.equal(L.normalizeDate("あした"), "");
});

test("行ごとの誤りを、行番号と欄の名前つきで返す", () => {
  const r = L.plan([{ 取引先コード: "C001", 請求日: "2026-12-25", 支払期限: "2026-12-01", 品目: "", 数量: "0", 単価: "10.5", 税率: "10" }], customers, settings, []);
  const fields = r.rowErrors.map((e) => `${e.row}:${e.field}`);
  assert.deepEqual(fields, ["2:支払期限", "2:品目", "2:数量", "2:単価"]);
});

test("明細が多すぎる・合計が0円以下は作らない", () => {
  const many = Array.from({ length: L.MAX_LINES + 1 }, (_, i) => ({ 取引先コード: "C001", 請求日: "2026-12-25", 品目: "p" + i, 数量: "1", 単価: "100", 税率: "10" }));
  assert.match(L.plan(many, customers, settings, []).skipped[0].errors[0], /明細が15行を超えています/);
  const minus = [{ 取引先コード: "C001", 請求日: "2026-12-25", 品目: "値引き", 数量: "1", 単価: "-100", 税率: "10" }];
  assert.ok(L.plan(minus, customers, settings, []).skipped[0].errors.includes("合計が0円以下です"));
});

test("空の行は飛ばす・ファイル名に使えない文字は置きかえる", () => {
  const r = L.plan([{}, ...rows], customers, settings, []);
  assert.equal(r.invoices.length, 4);
  assert.equal(L.safeFileName('a/b:c*?"<>|d'), "a_b_c______d");
});

test("表示のための書き方", () => {
  assert.equal(L.yen(1234567), "¥1,234,567");
  assert.equal(L.yen(-3000), "-¥3,000");
  assert.equal(L.jpDate("2027-01-05"), "2027年1月5日");
  assert.equal(L.qtyText(2.5), "2.5");
});

const row = (over) => ({ 取引先コード: "C001", 請求日: "2026-12-25", 品目: "作業", 数量: "1", 単価: "10000", 税率: "10", ...over });

test("作成済みの合計と、いまの表の合計がちがえば、理由に書く（あとから足した行に気づくため）", () => {
  const done = [{ number: "INV-20261225-C001", total: "¥11,000" }];
  const same = L.plan([row()], customers, settings, done);
  assert.equal(same.skipped[0].reason, "作成済みなので飛ばしました");
  const added = L.plan([row(), row({ 品目: "追加", 単価: "50000" })], customers, settings, done);
  assert.equal(added.invoices.length, 0);
  assert.equal(added.skipped[0].reason, "作成済みですが、合計が変わっています");
  assert.match(added.skipped[0].errors[0], /¥11,000、いまの表では ¥66,000/);
  // 足した行に別の番号を書けば、その分だけ作れる
  const split = L.plan([row(), row({ 請求書番号: "INV-20261225-C001-2", 単価: "50000" })], customers, settings, done);
  assert.deepEqual(split.invoices.map((i) => [i.number, i.total]), [["INV-20261225-C001-2", 55000]]);
  assert.equal(split.skipped[0].reason, "作成済みなので飛ばしました");
});

test("取引先の表に同じコードが2行あれば、作らずに知らせる", () => {
  const r = L.plan([row()], [...customers, { 取引先コード: "C001", 取引先名: "別の会社" }], settings, []);
  assert.equal(r.invoices.length, 0);
  assert.match(r.skipped[0].errors[0], /取引先「C001」が「取引先」の表に2行あります/);
});

test("番号やコードが日付に変わっていたら、作らずに知らせる", () => {
  const r = L.plan([row({ 請求書番号: new Date(2026, 11, 1) }), row({ 取引先コード: new Date(2026, 11, 1) }), row()], customers, settings, []);
  assert.deepEqual(r.rowErrors.map((e) => `${e.row}:${e.field}`), ["2:請求書番号", "3:取引先コード"]);
  assert.match(r.rowErrors[0].message, /日付に変わっています/);
  assert.deepEqual(r.invoices.map((i) => i.number), ["INV-20261225-C001"]);
});

test("番号やコードが特別な英単語でも、止まらない", () => {
  for (const word of ["constructor", "__proto__", "toString"]) {
    const r = L.plan([row({ 請求書番号: word }), row()], customers, settings, []);
    assert.deepEqual(r.invoices.map((i) => i.number), [word, "INV-20261225-C001"]);
    assert.match(L.plan([row({ 取引先コード: word })], customers, settings, []).skipped[0].errors[0], /表にありません/);
  }
});

test("文字の幅から、何行になるかを数える（VBA と同じ表）", () => {
  for (const c of cases.textLines) assert.equal(Layout.textLines(c.text, c.half), c.expected, JSON.stringify(c));
});
