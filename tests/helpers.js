// テストで使う小さな道具：見本の CSV を読む（引用符の中のカンマにも対応）
const fs = require("node:fs");
const path = require("node:path");

function parseCsv(text) {
  text = text.replace(/^﻿/, "");
  const rows = [];
  let row = [], cell = "", quoted = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (quoted) {
      if (c === '"' && text[i + 1] === '"') { cell += '"'; i++; }
      else if (c === '"') quoted = false;
      else cell += c;
    } else if (c === '"') quoted = true;
    else if (c === ",") { row.push(cell); cell = ""; }
    else if (c === "\n" || c === "\r") {
      if (c === "\r" && text[i + 1] === "\n") i++;
      row.push(cell); rows.push(row); row = []; cell = "";
    } else cell += c;
  }
  if (cell !== "" || row.length) { row.push(cell); rows.push(row); }
  return rows.filter((r) => r.some((x) => x !== ""));
}

function readObjects(file) {
  const [head, ...body] = parseCsv(fs.readFileSync(path.join(__dirname, "..", "sample", file), "utf8"));
  return body.map((r) => Object.fromEntries(head.map((h, i) => [h, r[i] ?? ""])));
}

function readSettings() {
  return Object.fromEntries(readObjects("設定.csv").map((r) => [r.項目, r.値]));
}

module.exports = { parseCsv, readObjects, readSettings };
