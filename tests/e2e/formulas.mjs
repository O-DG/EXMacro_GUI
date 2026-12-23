// 템플릿이 쓰는 시트 수식을 계산한다. 그 밖의 함수는 오류를 내어 빠진 것을 알 수 있게 한다.
const colNum = (s) => [...s].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
const colName = (n) => (n > 0 ? colName(Math.floor((n - 1) / 26)) + String.fromCharCode(65 + ((n - 1) % 26)) : "");
const isDate = (v) => Object.prototype.toString.call(v) === "[object Date]";
const serial = (y, m, d) => Date.UTC(y, m - 1, d) / 864e5 + 25569;
const plain = (v) => (isDate(v) ? serial(v.getFullYear(), v.getMonth() + 1, v.getDate()) : v);
class SheetError extends Error {}
const fail = (m) => { throw new SheetError(m); };

/** 여러 칸에 넣은 수식의 상대 주소를 칸마다 옮긴다. */
export const shift = (f, dr, dc) =>
  f.replace(/"[^"]*"|'[^']*'|(\$?)\b([A-Z]{1,3})(\$?)(\d+)\b/g, (all, a, c, b, r) =>
    c ? a + (a ? c : colName(colNum(c) + dc)) + b + (b ? r : +r + dr) : all);

const num = (v) => {
  v = plain(v);
  if (v === "") return 0;
  const n = typeof v === "string" ? (v.trim() === "" ? NaN : Number(v.replace(/,/g, ""))) : Number(v);
  return Number.isNaN(n) ? fail("#VALUE!") : n;
};
const same = (a, b) => (typeof a === typeof b ? String(a).toLowerCase() === String(b).toLowerCase() : a === "" || b === "" ? a === b || a === 0 || b === 0 : false);

/** SUMIFS, COUNTIF의 조건: 숫자처럼 보이는 글자와 숫자를 같게 본다. */
function criterion(c) {
  c = plain(c);
  const [, op, raw] = String(c).match(/^(>=|<=|<>|>|<|=)?(.*)$/s);
  const n = raw.trim() === "" ? NaN : Number(raw);
  return (v) => {
    v = plain(v);
    const isNum = !Number.isNaN(n) && v !== "" && !Number.isNaN(Number(v));
    if (op && op !== "=" && op !== "<>") {
      if (typeof v !== "number" || Number.isNaN(n)) return false;
      return { ">=": v >= n, "<=": v <= n, ">": v > n, "<": v < n }[op];
    }
    const eq = isNum ? Number(v) === n : String(v).toLowerCase() === raw.toLowerCase();
    return op === "<>" ? !eq : eq;
  };
}

/** get(시트 이름|null, 행, 열) → 값, size(시트) → 마지막 행 */
export function evaluate(formula, at, get, size) {
  const src = formula.slice(1);
  let i = 0;
  const ws = () => { while (src[i] === " ") i++; };
  const eat = (re) => { ws(); const m = src.slice(i).match(re); if (m) i += m[0].length; return m; };
  const need = (re) => eat(re) || fail(`수식을 읽을 수 없습니다: ${formula} (${i})`);
  // 인자는 필요할 때 계산해야 IFERROR가 오류를 잡는다.
  const binary = (next, re, f) => () => {
    let a = next();
    for (let m; (m = eat(re)); ) { const [l, r] = [a, next()]; a = () => f(m[0], l(), r()); }
    return a;
  };
  const list = (v) => (v?.cells ? v.cells().flat() : [v]);
  const one = (v) => (v?.cells ? v.cells()[0][0] : v);
  const fn = {
    IF: (c, a, b) => (one(c()) ? a() : b()),
    IFERROR: (a, b) => { try { return one(a()); } catch (e) { if (e instanceof SheetError) return b(); throw e; } },
    SUM: (...a) => a.flatMap((x) => list(x())).map(plain).filter((v) => typeof v === "number").reduce((s, v) => s + v, 0),
    TRIM: (a) => String(one(a())).trim().replace(/ +/g, " "),
    VALUE: (a) => { const v = one(a()); return v === "" ? fail("#VALUE!") : num(v); },
    COLUMN: () => at.c,
    DATE: (y, m, d) => serial(num(one(y())), num(one(m())), num(one(d()))),
    COUNTIF: (r, c) => list(r()).filter(criterion(one(c()))).length,
    SUMIFS: (sum, ...rest) => {
      const s = list(sum()).map(plain);
      const conds = [];
      for (let k = 0; k < rest.length; k += 2) conds.push([list(rest[k]()), criterion(one(rest[k + 1]()))]);
      return s.reduce((t, v, k) => t + (typeof v === "number" && conds.every(([r, ok]) => ok(r[k])) ? v : 0), 0);
    },
    VLOOKUP: (key, table, col, near) => {
      if (near()) throw new Error("정확히 일치하는 VLOOKUP만 지원");
      const k = plain(one(key()));
      const row = table().cells().find((r) => r[0] !== "" && same(plain(r[0]), k));
      return row ? row[col() - 1] : fail("#N/A");
    },
  };
  function primary() {
    let m;
    if (eat(/^\(/)) { const v = compare(); need(/^\)/); return v; }
    if (eat(/^-/)) { const v = primary(); return () => -num(one(v())); }
    if ((m = eat(/^"((?:[^"]|"")*)"/))) return () => m[1].replace(/""/g, '"');
    if ((m = eat(/^(TRUE|FALSE)\b/))) return () => m[1] === "TRUE";
    if ((m = eat(/^([A-Z]+)\(/))) {
      const f = fn[m[1]];
      if (!f) throw new Error(`모의 환경에 없는 함수: ${m[1]}`);
      const args = [];
      while (!eat(/^\)/)) { args.push(compare()); eat(/^,/); }
      return () => f(...args);
    }
    if ((m = eat(/^(?:'([^']+)'!)?\$?([A-Z]{1,3})\$?(\d*)(?::\$?([A-Z]{1,3})\$?(\d*))?/))) {
      const [, sheet = null, c1, r1, c2 = c1, r2 = r1] = m;
      return () => ({
        cells: () => {
          const out = [];
          const last = r2 ? +r2 : size(sheet);
          for (let r = r1 ? +r1 : 1; r <= last; r++) {
            const row = [];
            for (let c = colNum(c1); c <= colNum(c2); c++) row.push(get(sheet, r, c));
            out.push(row);
          }
          return out;
        },
      });
    }
    const n = +need(/^\d+(\.\d+)?/)[0];
    return () => n;
  }
  const mul = binary(primary, /^[*/]/, (o, a, b) => (o === "*" ? num(one(a)) * num(one(b)) : num(one(b)) === 0 ? fail("#DIV/0!") : num(one(a)) / num(one(b))));
  const add = binary(mul, /^[+-]/, (o, a, b) => num(one(a)) + (o === "+" ? 1 : -1) * num(one(b)));
  const join = binary(add, /^&/, (_, a, b) => `${plain(one(a))}${plain(one(b))}`);
  const compare = binary(join, /^(<>|>=|<=|=|>|<)/, (o, a, b) => {
    [a, b] = [plain(one(a)), plain(one(b))];
    return { "=": () => same(a, b), "<>": () => !same(a, b), ">": () => a > b, "<": () => a < b, ">=": () => a >= b, "<=": () => a <= b }[o]();
  });
  const run = compare();
  ws();
  if (i !== src.length) throw new Error(`수식을 읽을 수 없습니다: ${formula} (${i})`);
  try { return one(run()); } catch (e) { if (e instanceof SheetError) return e.message; throw e; }
}
