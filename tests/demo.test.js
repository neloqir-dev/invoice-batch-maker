// デモの画面（docs/）が、本体と同じ計算を使い、何も送らないことを確かめる。
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { readObjects, readSettings } = require("./helpers.js");

const root = path.join(__dirname, "..");
const read = (p) => fs.readFileSync(path.join(root, p), "utf8");

test("docs/logic.js は gas/logic.js と同じ", () => {
  assert.equal(read("docs/logic.js"), read("gas/logic.js"));
});

test("docs/data.js は sample/ の CSV と同じ", () => {
  const ctx = { window: {} };
  vm.runInNewContext(read("docs/data.js"), ctx);
  const d = JSON.parse(JSON.stringify(ctx.window.INVOICE_SAMPLE));
  assert.deepEqual(d.rows, readObjects("請求データ.csv"));
  assert.deepEqual(d.customers, readObjects("取引先.csv"));
  assert.deepEqual(d.settings, readSettings());
});

test("デモは外と通信しない・外の文字や部品を読み込まない", () => {
  const js = read("docs/app.js");
  assert.ok(!/fetch\(|XMLHttpRequest|sendBeacon|WebSocket|localStorage/.test(js));
  const html = read("docs/index.html");
  assert.ok(!/<script[^>]+src="https?:/.test(html));
  assert.ok(!/<link[^>]+href="https?:/.test(html));
  assert.match(html, /見本（架空のデータ）/);
});

test("押す所は 44px、小さい字は 12px を下回らない指定がある", () => {
  const css = read("docs/style.css");
  assert.match(css, /\.tabs \[role="tab"\] \{[^}]*min-height: 44px/);
  assert.match(css, /\.ghost \{[^}]*height: 44px/);
  assert.match(css, /\.settings input, \.settings select \{[^}]*height: 44px/);
  assert.match(css, /pointer: coarse\) \{\s*\.grid input \{ height: 44px/);
  assert.match(css, /code \{[^}]*max\(12px/);
});
