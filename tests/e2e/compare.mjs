// Excel 실행 결과(<id>.excel.txt)와 Apps Script 모의 실행 결과를 비교한다.
import fs from "node:fs";
import path from "node:path";
import { run } from "./gas_mock.mjs";

const dir = process.argv[2];
let bad = 0;

function readExcel(file) {
  const out = { messages: [], active: "", sheets: {} };
  let cur;
  for (const line of fs.readFileSync(file, "utf8").split("\n")) {
    const f = line.split("\t");
    if (f[0] === "FAIL") throw new Error(`Excel 실행 실패: ${f[1]}`);
    if (f[0] === "MSG") out.messages.push(f[1]);
    if (f[0] === "ACTIVE") out.active = f[1];
    if (f[0] === "SHEET") cur = out.sheets[f[1]] = { charts: +f[2], rules: +f[3], cells: {} };
    if (f[0] === "CELL") cur.cells[`${f[1]},${f[2]}`] = `${f[3]}:${f[3] === "N" ? Number(f[4]) : f[4]}|${f[5]}`;
  }
  return out;
}

const flat = (o, p = "") => Object.entries(o).flatMap(([k, v]) => (v && typeof v === "object" ? flat(v, `${p}${k}/`) : [[p + k, v]]));

for (const c of JSON.parse(fs.readFileSync(path.join(dir, "cases.json"), "utf8"))) {
  const problems = [];
  try {
    const g = run(fs.readFileSync(path.join(dir, `${c.id}.gs`), "utf8"), c.macro, c.sheets);
    if (/^(01|06|07|08)/.test(c.id)) {
      g.wb.active = g.wb.sheets[0];
      g.once();
    }
    const gas = g.dump();
    gas.messages = gas.messages.filter((m) => !m.startsWith("FILE "));
    const xl = readExcel(path.join(dir, `${c.id}.excel.txt`));
    const a = new Map(flat(xl));
    const b = new Map(flat(gas));
    for (const k of new Set([...a.keys(), ...b.keys()])) {
      if (a.get(k) !== b.get(k)) problems.push(`  ${k}: Excel=${a.get(k)}  Sheets=${b.get(k)}`);
    }
    if (process.argv.includes("-v")) console.log(JSON.stringify(xl, null, 1));
  } catch (e) {
    problems.push(`  ${e.message}`);
  }
  console.log(`${problems.length ? "실패" : "통과"}  ${c.id}`);
  problems.slice(0, 15).forEach((p) => console.log(p));
  bad += problems.length ? 1 : 0;
}
for (const [id, ext] of [["10_pdf_export", ".pdf"]]) {
  const pdf = fs.readdirSync(dir).filter((f) => f.endsWith(ext));
  if (!pdf.length) { bad++; console.log(`실패  ${id}: PDF가 만들어지지 않았습니다`); }
  else console.log(`통과  PDF: ${pdf.join(", ")}`);
}
process.exit(bad ? 1 : 0);
