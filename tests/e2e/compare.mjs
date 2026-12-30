// Excel 실행 결과(<id>.excel.txt)와 Apps Script 모의 실행 결과를 비교한다.
import fs from "node:fs";
import path from "node:path";
import { run } from "./gas_mock.mjs";

const dir = process.argv[2];
let bad = 0;

function readExcel(file) {
  const out = { messages: [], active: "", sheets: {} };
  // 표시 형식과, 열이 좁아 ####로 보이는 칸, 배경색
  const [shown, fills] = [{}, {}];
  // 숨은 행과, 조건부 서식으로 칠해진 칸
  const extra = {};
  let cur, name;
  for (const line of fs.readFileSync(file, "utf8").split("\n")) {
    const f = line.split("\t");
    if (f[0] === "FAIL") throw new Error(`Excel 실행 실패: ${f[1]}`);
    if (f[0] === "MSG") out.messages.push(f[1]);
    if (f[0] === "ACTIVE") out.active = f[1];
    if (f[0] === "SHEET") cur = out.sheets[(name = f[1])] = { charts: +f[2], rules: +f[3], cells: {} };
    if (f[0] === "SHOWN") ["숨은 행", "칠한 칸", "차트", "고정", "숨김", "목록"].forEach((k, i) => (extra[`${f[1]}/${k}`] = f[i + 2]));
    if (f[0] === "CELL") {
      cur.cells[`${f[1]},${f[2]}`] = `${f[3]}:${f[3] === "N" ? Number(f[4]) : f[4]}|${f[5]}`;
      shown[`${name}/${f[1]},${f[2]}`] = `${f[7]}${f[8]}`;
      fills[`${name}/${f[1]},${f[2]}`] = f[6];
    }
  }
  return { ...out, shown: () => shown, fills: () => fills, extra: () => extra };
}

/** 모양이 다른 파일에 맞춘 매크로(m…)의 결과를 원래 결과와 견줄 수 있게, 표는 제목별 값으로, 양식은 첫 칸부터의 자리로 바꾼다. */
function shape(sheet, form) {
  const at = Object.entries(sheet.cells).map(([k, v]) => [...k.split(",").map(Number), v]);
  if (form) {
    const [r0, c0] = [0, 1].map((i) => Math.min(...at.map((x) => x[i])));
    return { charts: sheet.charts, rules: sheet.rules, cells: Object.fromEntries(at.map(([r, c, v]) => [`${r - r0},${c - c0}`, v])) };
  }
  const rows = [...new Set(at.map((x) => x[0]))].sort((a, b) => a - b).map((r) => at.filter((x) => x[0] === r));
  // 표 위에는 한 칸짜리 표 이름만 있다.
  const head = rows.findIndex((r) => r.length > 1);
  const titles = Object.fromEntries((rows[head] ?? []).map(([, c, v]) => [c, v]));
  const records = rows.slice(head).map((r) => Object.fromEntries(r.map(([, c, v]) => [titles[c], v])));
  return { charts: sheet.charts, rules: sheet.rules, records: rows.length ? records : [] };
}
const RENAMED = { "2026 지출 내역": "지출", "매출(원본)": "매출", "상품 목록": "상품표", "직원 목록": "명단", "보고서 양식": "양식", "7월": "이번달", "6월": "지난달" };
const back = (s) => Object.entries(RENAMED).reduce((t, [a, b]) => t.replaceAll(a, b), s);

const flat = (o, p = "") => Object.entries(o).filter(([, v]) => typeof v !== "function").flatMap(([k, v]) => (v && typeof v === "object" ? flat(v, `${p}${k}/`) : [[p + k, v]]));

const cases = JSON.parse(fs.readFileSync(path.join(dir, "cases.json"), "utf8"));
for (const c of cases) {
  const problems = [];
  try {
    const g = run(fs.readFileSync(path.join(dir, `${c.id}.gs`), "utf8"), c.macro, c.sheets, c.files);
    if (/^[mst]?(01|06|07|08|1[1-8])/.test(c.id)) {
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
    const [seen, mine] = [xl.extra(), g.extra()];
    for (const k of Object.keys(mine)) if (seen[k] !== mine[k]) problems.push(`  ${k}: Excel=${seen[k]}  Sheets=${mine[k]}`);
    if (c.id === "xi_conditions") {
      const cell = (sheet, at) => (xl.sheets[sheet]?.cells[at] ?? "S:|").replace(/^\w:|\|b?$/g, "");
      c.sheets[0].rows.forEach(([ask, sheet], k) => {
        const all = c.sheets.find((s) => s.name === sheet).rows.slice(1).map((r, i) => ({ row: i + 2, v: r[1], made: `${i + 2},2` in xl.sheets[sheet].cells }));
        const [op] = ask.split(" ");
        const want = cell("결과", `${k + 1},3`).split(" ").slice(1).join(" ");
        const hidden = new Set((seen[`필터${k + 1}/숨은 행`] ?? "").split(" "));
        const shown = all.filter((x) => !hidden.has(`${x.row}`)).map((x) => x.row).join(" ");
        if (shown !== want) problems.push(`  ${ask}: 만약=${want}  필터=${shown}`);
        const moved = Object.keys(xl.sheets[`행${k + 1}`]?.cells ?? {}).filter((at) => /^(?!1,)\d+,1$/.test(at)).map((at) => cell(`행${k + 1}`, at)).join(" ");
        if (moved !== want) problems.push(`  ${ask}: 만약=${want}  조건에 맞는 행=${moved}`);
        // 강조는 빈칸을 칠하지 않고, 크기를 견줄 때 글자로 저장된 숫자를 보지 않는다.
        const skip = (x) => (/^(<>|!contains)$/.test(op) && !x.made) || (/^[<>]=?$/.test(op) && typeof x.v === "string" && x.v !== "");
        const bare = all.filter((x) => want.split(" ").includes(`${x.row}`) && !skip(x)).map((x) => `B${x.row}`).join(" ");
        if (seen[`강조${k + 1}/칠한 칸`] !== bare) problems.push(`  ${ask}: 만약=${bare}  강조=${seen[`강조${k + 1}/칠한 칸`]}`);
      });
    }
    if (/^m\d/.test(c.id)) {
      const base = readExcel(path.join(dir, `${c.id.slice(1)}.excel.txt`));
      const view = (r) => ({
        messages: r.messages.map(back),
        active: back(r.active),
        // 안내 시트는 더 넣은 것이고 바뀌지 않는다.
        sheets: Object.fromEntries(Object.entries(r.sheets).filter(([n]) => n !== "안내").map(([n, s]) => [back(n), shape(s, /^m?(09|15)/.test(c.id) && !/^명단/.test(back(n)))])),
      });
      const [want, got] = [base, xl].map((r) => new Map(flat(view(r))));
      for (const k of new Set([...want.keys(), ...got.keys()])) {
        if (want.get(k) !== got.get(k)) problems.push(`  ${k}: 원래=${want.get(k)}  맞춘 것=${got.get(k)}`);
      }
    }
    if (/^t\d/.test(c.id)) {
      // 있던 시트에는 붙인 합계 줄이 맨 아래에 그대로 있고, 나머지는 합계 줄이 없는 파일의 결과와 같다.
      const base = readExcel(path.join(dir, `${c.id.slice(1)}.excel.txt`));
      const view = (r, total) => flat({
        messages: r.messages,
        active: r.active,
        sheets: Object.fromEntries(Object.entries(r.sheets).map(([n, s]) => {
          const v = shape(s, false);
          const at = total && c.sheets.some((x) => x.name === n) ? v.records.pop() : null;
          if (at && !Object.values(at).some((x) => /^S:합계\|/.test(x))) problems.push(`  ${n}: 맨 아래가 합계 줄이 아닙니다 ${JSON.stringify(at)}`);
          return [n, v];
        })),
      });
      const [want, got] = [new Map(view(base, false)), new Map(view(xl, true))];
      for (const k of new Set([...want.keys(), ...got.keys()])) {
        if (want.get(k) !== got.get(k)) problems.push(`  ${k}: 합계 줄 없이=${want.get(k)}  있을 때=${got.get(k)}`);
      }
    }
    if (/^s\d/.test(c.id)) {
      // 옆에 있던 다른 표는 제자리에 그대로 있고, 나머지는 그 표가 없는 파일의 결과와 같다.
      for (const { name, rows } of c.sheets) {
        const cells = xl.sheets[name]?.cells ?? {};
        rows.forEach((row, r) => row.slice(rows[0].indexOf("옆 이름")).forEach((v, k) => {
          const at = `${r + 1},${rows[0].indexOf("옆 이름") + k + 1}`;
          const got = (cells[at] ?? "").replace(/\|b?$/, "");
          if (got !== `${typeof v === "number" ? "N" : "S"}:${v}`) problems.push(`  ${name}/${at} 옆 표: 원래=${v}  실행 뒤=${got}`);
          delete cells[at];
        }));
      }
      const view = (r) => new Map(flat({
        messages: r.messages,
        active: r.active,
        sheets: Object.fromEntries(Object.entries(r.sheets).map(([n, s]) => [n, shape(s, false)])),
      }));
      const [want, got] = [view(readExcel(path.join(dir, `t${c.id.slice(1)}.excel.txt`))), view(xl)];
      for (const k of new Set([...want.keys(), ...got.keys()])) {
        if (want.get(k) !== got.get(k)) problems.push(`  ${k}: 옆 표 없이=${want.get(k)}  있을 때=${got.get(k)}`);
      }
    }
    // 바뀔 값을 옆 칸에 적어 두었다.
    if (c.id === "x6_typed") for (const [k, v] of a) if (v.startsWith?.("S:다름")) problems.push(`  ${k}: 바뀐 값이 기대와 다릅니다`);
    if (/^x[6bc]/.test(c.id)) {
      const [formats, fills] = [g.formats(), g.fills()];
      for (const [k, v] of Object.entries(xl.shown())) if (!/^x6.*,[25]$/.test(c.id + k) && v !== formats[k]) problems.push(`  ${k} 표시 형식: Excel=${v}  Sheets=${formats[k]}`);
      for (const [k, v] of Object.entries(xl.fills())) if (v !== fills[k]) problems.push(`  ${k} 배경색: Excel=${v}  Sheets=${fills[k]}`);
    }
    if (c.want) {
      // 손으로 구한 답과 견준다. 결과가 ####로 보여도 안 된다.
      for (const [k, { id, v }] of Object.entries(c.want)) {
        const got = xl.extra()[k] ?? (a.get(`sheets/${k.replace("/", "/cells/")}`) ?? "S:|").replace(/\|b?$/, "");
        if (got !== v) problems.push(`  ${k} ${id}: 답=${v}  Excel=${got}`);
      }
      for (const [k, v] of Object.entries(xl.shown())) if (v.includes("좁음")) problems.push(`  ${k}: 열이 좁아 ####로 보입니다 (${a.get(`sheets/${k.replace("/", "/cells/")}`)})`);
    }
    if (process.argv.includes("-v")) console.log(JSON.stringify(xl, null, 1));
    // 매크로가 만든 CSV는 내용까지 같아야 한다.
    for (const [name, text] of Object.entries(g.made).filter(([n]) => n.endsWith(".csv"))) {
      const made = fs.readFileSync(path.join(dir, name), "utf8").replace(/^\ufeff/, "").trim();
      if (made !== text.replace(/^\ufeff/, "").trim()) problems.push(`  ${name}\n${made}\n  ---- Sheets\n${text}`);
    }
  } catch (e) {
    problems.push(`  ${e.message}`);
  }
  console.log(`${problems.length ? "실패" : "통과"}  ${c.id}`);
  problems.slice(0, 40).forEach((p) => console.log(p));
  bad += problems.length ? 1 : 0;
}
for (const [id, prefix, ext, count] of [["10_pdf_export", "판매_", "pdf", 1], ["x3_form_batch_pdf", "급여명세서_", "pdf", 3], ["18_split_to_files", "서울_", "xlsx", 1], ["x5_files", "모음", "xlsx", 1], ["x5_files", "모음", "pdf", 1]]) {
  if (!cases.some((c) => c.id === id)) continue;
  const made = fs.readdirSync(dir).filter((f) => f.startsWith(prefix) && f.endsWith(ext));
  const ok = made.length === count;
  if (!ok) bad++;
  console.log(`${ok ? "통과" : "실패"}  ${id} ${ext} ${made.length}/${count}: ${made.join(", ")}`);
}
process.exit(bad ? 1 : 0);
