// Excel 版（vba/）を、Excel 無しで確かめられる範囲だけ確かめる。
// ※ VBA を実際に動かしてはいません（このテストを書いた Mac に Excel が無いため）。README の「確かめていないこと」。
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const { execFileSync } = require("node:child_process");
const cases = require("./cases.json");
const Layout = require("../gas/layout.js");

const dir = path.join(__dirname, "..", "vba");
const files = fs.readdirSync(dir).filter((f) => /\.(bas|cls)$/.test(f));
const read = (f) => fs.readFileSync(path.join(dir, f), "utf8");
// コメントと文字列を消して、コードの形だけを見る
const codeOnly = (src) => src.split("\n").map((line) => line.replace(/"[^"]*"/g, '""').replace(/'.*$/, "")).join("\n");

test("どのファイルも Option Explicit がある", () => {
  for (const f of files) assert.match(read(f), /^Option Explicit$/m, f);
});

test("Sub・Function・If・For・With・Select の始まりと終わりの数が合う", () => {
  for (const f of files) {
    const lines = codeOnly(read(f)).split("\n").map((l) => l.trim());
    const count = (re) => lines.filter((l) => re.test(l)).length;
    assert.equal(count(/^(Public |Private )?Sub /), count(/^End Sub$/), f + " Sub");
    assert.equal(count(/^(Public |Private )?Function /), count(/^End Function$/), f + " Function");
    assert.equal(count(/^With /), count(/^End With$/), f + " With");
    assert.equal(count(/^Select Case /), count(/^End Select$/), f + " Select");
    assert.equal(count(/^For (Each )?/), count(/^Next\b/), f + " For");
    // 1行で終わる If（Then のあとに文がある）は数えない
    assert.equal(count(/^(Else)?If .* Then$/) - count(/^ElseIf .* Then$/), count(/^End If$/), f + " If");
  }
});

test("Mac の Excel で動かないもの・外に送るもの・消すものを使っていない", () => {
  for (const f of files) {
    const code = codeOnly(read(f));
    for (const bad of [/CreateObject/i, /Scripting\./i, /RegExp/i, /\bShell\b/, /\bKill\b/, /SendKeys/i, /Outlook/i, /\.Send\b/, /\bDeclare\b/]) {
      assert.ok(!bad.test(code), `${f} に ${bad} がある`);
    }
  }
});

test("VBA の確かめ（modSelfTest）は、tests/cases.json の例をすべて写している", () => {
  const src = read("modSelfTest.bas");
  for (const x of cases.lineAmount) assert.ok(src.includes(`LineAmount(${x.qty}, ${x.unitPrice}, "${x.mode}"), ${x.expected}`), JSON.stringify(x));
  for (const x of cases.taxFor) assert.ok(src.includes(`TaxFor(${x.base}, ${x.rate}, "${x.mode}"), ${x.expected}`), JSON.stringify(x));
  for (const x of cases.dueDateFor) assert.ok(src.includes(`DueDateFor("${x.issue}", "${x.rule}"), "${x.expected}"`), JSON.stringify(x));
  for (const x of cases.textLines) assert.ok(src.includes(`TextLines("${x.text}", ${x.half}), ${x.expected}`), JSON.stringify(x));
});

test("請求書のセルの配置が、GAS 版（gas/layout.js）と同じ", () => {
  const main = read("modInvoiceMain.bas");
  assert.match(main, new RegExp(`FIRST_LINE_ROW As Long = ${Layout.FIRST_LINE_ROW}\\b`));
  assert.match(main, new RegExp(`LAYOUT_ROWS As Long = ${Layout.ROWS}\\b`));
  for (const a1 of ["A1", "E2", "F2", "E3", "F3", "A5", "A6", "A7", "A8", "D5", "D6", "D7", "D8", "D9", "A10", "A11", "C11", "D11", "E11"]) {
    assert.ok(main.includes(`ws.Range("${a1}").Value`), a1);
  }
  const logic = read("modInvoiceLogic.bas");
  assert.match(logic, /MAX_LINES As Long = 15\b/);
});

test("見出しの名前が GAS 版と同じ", () => {
  const L = require("../gas/logic.js");
  const logic = read("modInvoiceLogic.bas");
  assert.ok(logic.includes("Array(" + L.DATA_HEADERS.map((h) => `"${h}"`).join(", ") + ")"));
  assert.ok(logic.includes("Array(" + L.CUSTOMER_HEADERS.map((h) => `"${h}"`).join(", ") + ")"));
  assert.ok(logic.includes("Array(" + Object.keys(L.DEFAULT_SETTINGS).map((h) => `"${h}"`).join(", ") + ")"));
});

test("取り込む用のファイル（Shift_JIS・CRLF）が最新", () => {
  execFileSync(process.execPath, [path.join(__dirname, "..", "scripts", "build-vba.js"), "--check"]);
});

test("長い文字を折り返す所と幅が、GAS 版と同じ", () => {
  const main = read("modInvoiceMain.bas");
  const rowName = { [Layout.ROWS]: "LAYOUT_ROWS", [Layout.ROWS - 2]: "LAYOUT_ROWS - 2" };
  for (const w of Layout.WRAPS) assert.ok(main.includes(`WrapBlock ws, ${rowName[w.row] || w.row}, "${w.from}", "${w.to}", ${w.half}, `), JSON.stringify(w));
});

test("表から来た文字は、CellText を通してセルに書く（数・日付・式に変わらないように）", () => {
  const main = read("modInvoiceMain.bas");
  assert.ok(!/\.Value = (inv\.(Number|CustomerName|Address|Person|FileName)|ln\.(ItemName|UnitName)|GetSettingValue)/.test(main));
});

test("GAS 版と同じ知らせの文がある（合計のちがい・同じコード・日付に変わった番号）", () => {
  const logic = read("modInvoiceLogic.bas");
  const gas = fs.readFileSync(path.join(__dirname, "..", "gas", "logic.js"), "utf8");
  for (const s of ["作成済みですが、合計が変わっています", "行あります。1行にしてください", "が日付に変わっています。セルの表示形式を文字（書式なしテキスト）にして、入れ直してください"]) {
    assert.ok(logic.includes(s) && gas.includes(s), s);
  }
});
