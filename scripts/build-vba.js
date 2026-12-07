// vba/ の中身（UTF-8・LF、読む用）から、Excel に取り込む用のファイル（Shift_JIS・CRLF）を vba-import/ に作る。
// 日本語の Windows の Excel は、取り込むファイルを Shift_JIS として読むため。
// 使い方: node scripts/build-vba.js        （作る）
//         node scripts/build-vba.js --check（作ったものが最新かだけ確かめる）
const fs = require("node:fs");
const path = require("node:path");
const { execFileSync } = require("node:child_process");

const root = path.join(__dirname, "..");
const src = path.join(root, "vba");
const out = path.join(root, "vba-import");
const check = process.argv.includes("--check");

function toSjisCrlf(text) {
  const crlf = text.replace(/\r?\n/g, "\r\n");
  return execFileSync("iconv", ["-f", "UTF-8", "-t", "CP932"], { input: Buffer.from(crlf, "utf8") });
}

const files = fs.readdirSync(src).filter((f) => /\.(bas|cls)$/.test(f)).sort();
let stale = [];
if (!check) fs.mkdirSync(out, { recursive: true });
for (const f of files) {
  const bytes = toSjisCrlf(fs.readFileSync(path.join(src, f), "utf8"));
  const dest = path.join(out, f);
  if (check) {
    if (!fs.existsSync(dest) || !fs.readFileSync(dest).equals(bytes)) stale.push(f);
  } else {
    fs.writeFileSync(dest, bytes);
  }
}
if (check && stale.length) {
  console.error("vba-import/ が古いです。node scripts/build-vba.js を実行してください: " + stale.join(", "));
  process.exit(1);
}
console.log((check ? "最新です: " : "作りました: ") + files.join(", "));
