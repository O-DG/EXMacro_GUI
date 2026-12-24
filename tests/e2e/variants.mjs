// variants.ps1이 만든 파일마다 템플릿을 실행해 원본(plain)에서 나온 결과와 비교한다.
import fs from "node:fs";
import path from "node:path";
import { each } from "./server.mjs";

const [exe, dir] = process.argv.slice(2).map((p) => path.resolve(p));
const books = path.join(dir, "books");

const files = fs.readdirSync(books).filter((f) => f.endsWith(".xlsx") && !f.startsWith("~")).sort();
const results = new Map();
await each(exe, 8, files, async (s, f) => {
  const project = await s.ok("get_template", { id: f.split("__")[0] });
  results.set(f, await s.call("run_in_excel", {
    project, source: path.join(books, f), output: path.join(dir, "results", f), overwrite: true, max_rows: 200, timeout_seconds: 90,
  }));
});

// 표로 만들면 숫자 제목이 글자가 되는 것처럼 형식만 다른 경우는 같게 본다.
const plain = (r) => JSON.stringify([r.messages, r.sheets.filter((s) => s.sheet !== "숨김")]);
const same = (a, b) => plain(a) === plain(b);
let bad = 0;
for (const f of files) {
  const [id, kind] = f.replace(".xlsx", "").split("__");
  const r = results.get(f);
  const base = results.get(`${id}__plain.xlsx`);
  let why = "";
  if (kind === "chartsheet" || kind === "protected") {
    // 그 시트를 쓰지 않는 매크로는 성공하고, 쓰는 매크로는 까닭을 알려 주며 실패해야 한다.
    const word = kind === "protected" ? "보호된 시트" : "차트 시트입니다";
    if (r.bad && !r.text.includes(word)) why = r.text;
  } else if (r.bad) {
    why = r.text;
  } else if (kind !== "empty" && !same(JSON.parse(r.text), JSON.parse(base.text))) {
    const [a, b] = [JSON.parse(r.text), JSON.parse(base.text)];
    why = `결과가 다름\n    메시지 ${JSON.stringify(a.messages.map((m) => m.text))} / 원본 ${JSON.stringify(b.messages.map((m) => m.text))}`;
    for (const s of b.sheets) {
      const t = a.sheets.find((x) => x.sheet === s.sheet);
      if (JSON.stringify(t) !== JSON.stringify(s)) why += `\n    ${s.sheet}: ${JSON.stringify(t).slice(0, 600)}\n    원본: ${JSON.stringify(s).slice(0, 600)}`;
    }
  }
  if (why) bad++;
  console.log(`${why ? "실패" : "통과"}  ${id} ${kind}${why ? `: ${why}` : r.bad ? ` (알기 쉬운 오류: ${r.text.slice(0, 160)})` : ""}`);
}
console.log(`${files.length - bad}/${files.length} 통과`);
process.exit(bad ? 1 : 0);
