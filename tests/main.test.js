// Apps Script 側の処理（gas/main.js）を、Google の機能を模したもので動かして確かめる。
// 本物のスプレッドシート・ドライブ・通信は使わない。
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { parseCsv } = require("./helpers.js");

const read = (dir, file) => fs.readFileSync(path.join(__dirname, "..", dir, file), "utf8");
const csv = (file) => parseCsv(read("sample", file));

// Google の表が、書かれた文字を変える動きをまねる（' で始まれば文字のまま。= は式、数字だけなら数、日付らしければ日付）。
// 本物の Google で確かめたものではなく、知られている決まりを写したもの
function asGoogle(v) {
  if (typeof v !== "string") return v;
  if (v.startsWith("'")) return v.slice(1);
  if (v.startsWith("=")) return "#式:" + v;
  if (/^\d+$/.test(v)) return Number(v);
  if (/^\d{4}-\d{1,2}(-\d{1,2})?$/.test(v)) return new Date(v);
  return v;
}

function createEnvironment(options = {}) {
  const sheets = {};
  let nextId = 1;
  const files = [];
  const fetches = [];
  const alerts = [];
  const sleeps = [];
  const responses = (options.responses || []).slice();
  let now = 0;

  function makeSheet(name, rows) {
    const sh = { name, rows: rows || [], id: nextId++, merged: [], cleared: 0, wrapped: [], heights: {}, formats: {} };
    const width = () => Math.max(0, ...sh.rows.map((r) => r.length));
    const range = (r, c, nr = 1, nc = 1) => {
      const api = {
        setValues: (vals) => {
          vals.forEach((row, i) => row.forEach((v, j) => {
            while (sh.rows.length < r + i) sh.rows.push([]);
            sh.rows[r - 1 + i][c - 1 + j] = asGoogle(v);
          }));
          return api;
        },
        setValue: (v) => api.setValues([[v]]),
        getValues: () => sh.rows.slice(r - 1, r - 1 + nr).map((row) => {
          const out = row.slice(c - 1, c - 1 + nc);
          while (out.length < nc) out.push("");
          return out;
        }),
      };
      ["merge", "setFontSize", "setFontWeight", "setHorizontalAlignment", "setBackground", "setBorder", "setVerticalAlignment"]
        .forEach((m) => { api[m] = () => api; });
      api.setNumberFormat = (f) => { sh.formats[r + "," + c] = f; return api; };
      api.setWrap = (on) => { if (on) sh.wrapped.push([r, c, nr, nc].join(",")); return api; };
      return api;
    };
    Object.assign(sh, {
      getName: () => name,
      getSheetId: () => sh.id,
      getLastRow: () => sh.rows.length,
      appendRow: (row) => { sh.rows.push(row.map(asGoogle)); },
      setFrozenRows: () => {},
      setColumnWidth: () => {},
      getMaxRows: () => 1000,
      autoResizeRows: () => {},
      setRowHeight: (r, h) => { sh.heights[r] = h; },
      clear: () => { sh.rows = []; sh.cleared++; },
      getDataRange: () => range(1, 1, sh.rows.length, width()),
      getRange: (a, b, c2, d) => {
        if (typeof a === "string") {
          const m = /^([A-Z])(\d+)/.exec(a);
          return range(Number(m[2]), m[1].charCodeAt(0) - 64);
        }
        return range(a, b, c2, d);
      },
    });
    sheets[name] = sh;
    return sh;
  }

  if (options.withSample !== false) {
    makeSheet("請求データ", csv("請求データ.csv"));
    makeSheet("取引先", csv("取引先.csv"));
    makeSheet("設定", csv("設定.csv").concat(options.folderId ? [["PDFの保存先フォルダID", options.folderId]] : []));
  }

  const folder = (id) => ({
    getId: () => id,
    createFile: (blob) => {
      const f = { name: blob.name, folder: id, url: "https://drive.example/" + encodeURIComponent(blob.name) };
      files.push(f);
      return { getUrl: () => f.url };
    },
  });
  const folders = [];

  const context = {
    console: { log: (m) => alerts.push(m) },
    Date: class extends Date { constructor(...a) { super(...(a.length ? a : [Date.UTC(2026, 11, 25, 1, 0, 0)])); } static now() { return now; } },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getId: () => "SHEET-ID",
        getSheetByName: (n) => sheets[n] || null,
        insertSheet: (n) => makeSheet(n),
      }),
      flush: () => {},
      getUi: () => {
        if (options.noUi) throw new Error("no ui");
        return { alert: (m) => alerts.push(m), createMenu: () => { const menu = { addItem: () => menu, addToUi: () => {} }; return menu; } };
      },
    },
    DriveApp: {
      getFolderById: (id) => folder(id),
      createFolder: (name) => { folders.push(name); return folder("NEW-FOLDER"); },
    },
    ScriptApp: { getOAuthToken: () => "TOKEN" },
    UrlFetchApp: {
      fetch: (url, opts) => {
        fetches.push({ url, opts });
        const code = responses.length ? responses.shift() : 200;
        return { getResponseCode: () => code, getBlob: () => ({ name: "", setName(n) { this.name = n; return this; } }) };
      },
    },
    Utilities: { sleep: (ms) => { sleeps.push(ms); now += ms + (options.slowMs || 0); } },
    LockService: { getScriptLock: () => ({ tryLock: () => !options.lockBusy, releaseLock: () => {} }) },
  };
  vm.createContext(context);
  // Apps Script と同じく、3つのファイルを同じ場所で読み込む（順番は名前の順）
  for (const f of ["layout.js", "logic.js", "main.js"]) vm.runInContext(read("gas", f), context, { filename: f });
  return { context, sheets, files, fetches, alerts, sleeps, folders };
}

test("PDF を4件作り、作成済みに書き、確認の結果に理由を書く", () => {
  const env = createEnvironment({ folderId: "FOLDER-1" });
  const out = env.context.createInvoices();
  assert.deepEqual([...out.made], ["INV-20261225-C001", "INV-2026-0101", "INV-20261225-C003", "INV-20261220-C004"]);
  assert.deepEqual(env.files.map((f) => f.name), [
    "請求書_INV-20261225-C001_株式会社みほん商事.pdf",
    "請求書_INV-2026-0101_合同会社サンプル工房.pdf",
    "請求書_INV-20261225-C003_見本 花子.pdf",
    "請求書_INV-20261220-C004_カフェ・ミホン.pdf",
  ]);
  assert.ok(env.files.every((f) => f.folder === "FOLDER-1"));
  const done = env.sheets["作成済み"].rows;
  assert.equal(done.length, 5);
  assert.deepEqual([...done[1].slice(0, 3)], ["INV-20261225-C001", "株式会社みほん商事", 111100]);
  const check = env.sheets["確認の結果"].rows;
  assert.ok(check.some((r) => r[0] === "INV-20261225-C005" && /C005/.test(r[4])));
  assert.match(env.alerts.at(-1), /請求書を 4件 作りました/);
  // PDF の書き出しは、A4・縦・印刷用のシートだけ・トークンつき
  const f = env.fetches[0];
  assert.match(f.url, /^https:\/\/docs\.google\.com\/spreadsheets\/d\/SHEET-ID\/export\?format=pdf&size=A4&portrait=true/);
  assert.match(f.url, new RegExp("gid=" + env.sheets["印刷用"].id));
  assert.equal(f.opts.headers.Authorization, "Bearer TOKEN");
});

test("2回目に押しても、同じ請求書は作らない", () => {
  const env = createEnvironment({ folderId: "F" });
  env.context.createInvoices();
  env.context.createInvoices();
  assert.equal(env.files.length, 4);
  assert.match(env.alerts.at(-1), /作る請求書がありません（作る請求書 0件、作成済みで飛ばす 4件、直すところがあって作らない 2件）/);
});

test("印刷用のシートに、最後の請求書の中身が入っている", () => {
  const env = createEnvironment({ folderId: "F" });
  env.context.createInvoices();
  const rows = env.sheets["印刷用"].rows;
  assert.equal(rows[0][0], "請求書");
  assert.equal(rows[1][5], "INV-20261220-C004");
  assert.equal(rows[4][0], "カフェ・ミホン 御中");
  assert.equal(rows[8][3], "登録番号 T0000000000000");
  assert.equal(rows[10][2], 63030);
  assert.equal(rows[10][4], "2027年1月15日");
  assert.deepEqual([...rows[13]], ["メニュー表のデザイン", 1, "式", 45000, "10%", 45000]);
});

test("保存先のフォルダが無ければ作り、設定に ID を書く", () => {
  const env = createEnvironment();
  env.context.createInvoices();
  assert.deepEqual(env.folders, ["請求書PDF"]);
  assert.ok(env.sheets["設定"].rows.some((r) => r[0] === "PDFの保存先フォルダID" && r[1] === "NEW-FOLDER"));
});

test("混んでいる（429）ときは待ってやり直し、ほかの失敗はそこで止めて残りを知らせる", () => {
  const env = createEnvironment({ folderId: "F", responses: [429, 200, 500] });
  const out = env.context.createInvoices();
  assert.deepEqual([...out.made], ["INV-20261225-C001"]);
  assert.equal(out.left, 3);
  assert.match(out.failed, /INV-2026-0101：PDF の書き出しに失敗しました（500）/);
  assert.match(env.alerts.at(-1), /残り 3件 は、もう一度/);
  assert.ok(env.sleeps[0] >= 3000);
});

test("5分を超えそうなら区切り、続きは次に押したときに作る", () => {
  const env = createEnvironment({ folderId: "F", slowMs: 2 * 60 * 1000 });
  const first = env.context.createInvoices();
  assert.ok(first.made.length < 4 && first.left > 0);
  const second = env.context.createInvoices();
  assert.equal(first.made.length + second.made.length, 4);
  assert.equal(new Set(env.files.map((f) => f.name)).size, 4);
});

test("ほかの人が実行中なら、何もしない", () => {
  const env = createEnvironment({ lockBusy: true });
  assert.equal(env.context.createInvoices(), null);
  assert.equal(env.files.length, 0);
});

test("確かめるだけのときは、PDF を作らない", () => {
  const env = createEnvironment({ folderId: "F" });
  const r = env.context.checkInvoices();
  assert.equal(r.invoices.length, 4);
  assert.equal(env.files.length, 0);
  assert.equal(env.fetches.length, 0);
  assert.match(env.alerts.at(-1), /作る請求書 4件/);
});

test("設定が足りないと、1件も作らない", () => {
  const env = createEnvironment({ folderId: "F" });
  env.sheets["設定"].rows = env.sheets["設定"].rows.filter((r) => r[0] !== "登録番号");
  env.context.createInvoices();
  assert.equal(env.files.length, 0);
  assert.ok(env.sheets["確認の結果"].rows.some((r) => r[0] === "（設定）" && /登録番号/.test(r[4])));
});

test("はじめての表の用意", () => {
  const env = createEnvironment({ withSample: false });
  env.context.setupSheets();
  assert.deepEqual(Object.keys(env.sheets).sort(), ["作成済み", "取引先", "請求データ", "設定"].sort());
  assert.equal(env.sheets["請求データ"].rows[0][0], "請求書番号");
  assert.ok(env.sheets["設定"].rows.some((r) => r[0] === "登録番号"));
  env.context.onOpen();
  // 番号とコードの列は、はじめから文字の形にしておく
  assert.deepEqual(env.sheets["請求データ"].formats, { "2,1": "@", "2,2": "@" });
  assert.deepEqual(env.sheets["取引先"].formats, { "2,1": "@" });
});

const oneRow = (env, over) => {
  const head = env.sheets["請求データ"].rows[0];
  const base = { 取引先コード: "C001", 請求日: "2026-12-25", 品目: "作業", 数量: "1", 単位: "式", 単価: "10000", 税率: "10" };
  return head.map((h) => ({ ...base, ...over })[h] ?? "");
};

test("番号が 001 や 2026-12 でも、変わらずに書かれ、二度作らない", () => {
  const env = createEnvironment({ folderId: "F" });
  const data = env.sheets["請求データ"];
  data.rows = [data.rows[0], oneRow(env, { 請求書番号: "001" }), oneRow(env, { 請求書番号: "2026-12" })];
  env.context.createInvoices();
  assert.deepEqual(env.sheets["作成済み"].rows.slice(1).map((r) => r[0]), ["001", "2026-12"]);
  assert.equal(env.sheets["印刷用"].rows[1][5], "2026-12");
  assert.ok(env.sheets["確認の結果"].rows.some((r) => r[0] === "001"));
  env.context.createInvoices();
  assert.equal(env.files.length, 2);
});

test("「=」で始まる品目・備考を、式にしない", () => {
  const env = createEnvironment({ folderId: "F" });
  const data = env.sheets["請求データ"];
  data.rows = [data.rows[0], oneRow(env, { 品目: "=1+1", 単位: "=A1" })];
  env.context.createInvoices();
  assert.deepEqual([...env.sheets["印刷用"].rows[13].slice(0, 3)], ["=1+1", 1, "=A1"]);
});

test("作ったあとに行を足すと、合計が変わったことを「確認の結果」に書く", () => {
  const env = createEnvironment({ folderId: "F" });
  env.context.createInvoices();
  env.sheets["請求データ"].rows.push(oneRow(env, { 品目: "追加の作業", 単価: "50000" }));
  env.context.createInvoices();
  assert.equal(env.files.length, 4);
  const row = env.sheets["確認の結果"].rows.find((r) => r[0] === "INV-20261225-C001");
  assert.equal(row[1], "作成済みですが、合計が変わっています");
  assert.match(row[4], /¥111,100、いまの表では ¥166,100/);
  assert.match(env.alerts.at(-1), /直すところがあって作らない 3件/);
});

test("長い品目と備考は折り返し、備考の行は高くする。次の請求書では元の高さに戻る", () => {
  const env = createEnvironment({ folderId: "F" });
  const data = env.sheets["請求データ"];
  data.rows = [data.rows[0], oneRow(env, { 請求書番号: "A", 備考: "あ".repeat(100) })];
  env.context.createInvoices();
  const sh = env.sheets["印刷用"];
  assert.ok(sh.wrapped.includes("14,1,15,6"));
  assert.ok(sh.wrapped.some((w) => w.startsWith("36,1,")));
  assert.equal(sh.heights[36], 21 * 3);
  data.rows.push(oneRow(env, { 請求書番号: "B" }));
  env.context.createInvoices();
  assert.equal(sh.heights[36], 21);
});

test("メールを送る・外に送る処理が入っていない（PDF の書き出しの URL だけ）", () => {
  const src = read("gas", "main.js");
  assert.ok(!/MailApp|GmailApp|sendEmail/.test(src));
  const urls = src.match(/https:\/\/[^"']+/g);
  assert.deepEqual(urls, ["https://docs.google.com/spreadsheets/d/"]);
});
