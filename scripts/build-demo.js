// デモの画面（docs/）に、gas/logic.js のコピーと、sample/ の CSV から作った見本のデータを置く。
// 使い方: node scripts/build-demo.js
const fs = require("node:fs");
const path = require("node:path");
const { readObjects, readSettings } = require("../tests/helpers.js");

const root = path.join(__dirname, "..");
fs.copyFileSync(path.join(root, "gas", "logic.js"), path.join(root, "docs", "logic.js"));
const data = {
  rows: readObjects("請求データ.csv"),
  customers: readObjects("取引先.csv"),
  settings: readSettings(),
};
fs.writeFileSync(path.join(root, "docs", "data.js"),
  "// sample/ の CSV から作った見本のデータ（架空）。scripts/build-demo.js で作り直せます。\n" +
  "window.INVOICE_SAMPLE = " + JSON.stringify(data, null, 2) + ";\n");
console.log("docs/logic.js と docs/data.js を作りました");
