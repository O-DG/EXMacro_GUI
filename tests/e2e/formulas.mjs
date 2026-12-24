// 템플릿과 계산이 쓰는 시트 수식을 계산한다. 그 밖의 함수는 오류를 내어 빠진 것을 알 수 있게 한다.
const colNum = (s) => [...s].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
const colName = (n) => (n > 0 ? colName(Math.floor((n - 1) / 26)) + String.fromCharCode(65 + ((n - 1) % 26)) : "");
const isDate = (v) => Object.prototype.toString.call(v) === "[object Date]";
const serial = (y, m, d) => Date.UTC(y, m - 1, d) / 864e5 + 25569;
const plain = (v) => (isDate(v) ? serial(v.getFullYear(), v.getMonth() + 1, v.getDate()) + (v.getHours() * 3600 + v.getMinutes() * 60 + v.getSeconds()) / 86400 : v);
class SheetError extends Error {}
const fail = (m) => { throw new SheetError(m); };

/** 여러 칸에 넣은 수식의 상대 주소를 칸마다 옮긴다. */
export const shift = (f, dr, dc) =>
  f.replace(/"[^"]*"|'[^']*'|(\$?)\b([A-Z]{1,3})(\$?)(\d+)\b/g, (all, a, c, b, r) =>
    c ? a + (a ? c : colName(colNum(c) + dc)) + b + (b ? r : +r + dr) : all);

/** 행을 넣거나 지우면 같은 시트를 가리키는 주소도 따라 옮긴다. `to(행, 끝인가, 열)`은 새 행 번호 */
export const follow = (f, to) =>
  f.replace(/"[^"]*"|'[^']*'![$A-Z\d:]+|(\$?)\b([A-Z]{1,3})(\$?)(\d+)\b(?::(\$?)([A-Z]{1,3})(\$?)(\d+)\b)?/g, (all, a, c, b, r, a2, c2, b2, r2) => {
    if (!c) return all;
    if (!c2) return `${a}${c}${b}${to(+r, false, colNum(c)) ?? "#REF!"}`;
    return `${a}${c}${b}${to(+r, false, colNum(c), true)}:${a2}${c2}${b2}${to(+r2, true, colNum(c2), true)}`;
  });

// 빈칸은 null로 받는다. 빈칸은 0이나 ""와 같지만, 빈 글자("")는 0과 다르고 계산하면 오류다.
const num = (v) => {
  v = plain(v);
  if (v === null) return 0;
  const n = typeof v === "string" ? (v.trim() === "" ? NaN : Number(v.replace(/,/g, ""))) : Number(v);
  return Number.isNaN(n) ? fail("#VALUE!") : n;
};
const same = (a, b) => {
  if (a === null || b === null) return [null, "", 0, false].includes(a ?? b);
  return typeof a === "number" && typeof b === "number" ? Math.abs(a - b) < 1e-9 : typeof a === typeof b && String(a).toLowerCase() === String(b).toLowerCase();
};

/** 날짜 값 → [연, 월, 일] */
const ymd = (v) => { const d = new Date((Math.floor(num(v)) - 25569) * 864e5); return [d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()]; };
const today = () => { const d = new Date(); return serial(d.getFullYear(), d.getMonth() + 1, d.getDate()); };
/** 10진수로 보이는 대로 자릿수를 맞춘다. */
const rounded = (how) => (v, n) => {
  const [x, k] = [num(v), 10 ** num(n)];
  const y = Number((Math.abs(x) * k).toPrecision(15));
  return (Math.sign(x) * Math[how](how === "round" ? y + 1e-12 : y)) / k;
};
/** TEXT: 날짜 모양과 `000-0000`처럼 0만 있는 모양 */
function text(v, f) {
  if (typeof v === "string" && (v.trim() === "" || Number.isNaN(Number(v)))) return v;
  if (/y/.test(f)) { const [y, m, d] = ymd(v); return f.replace("yyyy", y).replace("mm", String(m).padStart(2, "0")).replace("dd", String(d).padStart(2, "0")); }
  if (!/^[0-]+$/.test(f)) throw new Error(`모의 환경에 없는 TEXT 형식: ${f}`);
  let digits = String(Math.round(num(v))).padStart(f.replace(/-/g, "").length, "0");
  const out = [...f].reverse().map((c) => { if (c === "-") return c; const d = digits.at(-1); digits = digits.slice(0, -1); return d; });
  return digits + out.reverse().join("");
}
/** *와 ?를 '아무 글자'로 보는 조건. ~를 붙이면 그 글자 그대로다. */
const wild = (s) => new RegExp(`^${s.replace(/~([*?~])|([*])|([?])|([.+^${}()|[\]\\/])/g, (_, a, b, c, d) => (a ? `\\${a}` : b ? ".*" : c ? "." : `\\${d}`))}$`, "is");

/** SUMIFS, COUNTIF의 조건: 숫자처럼 보이는 글자와 숫자를 같게 본다. */
function criterion(c) {
  c = plain(c) ?? "";
  const [, op, raw] = String(c).match(/^(>=|<=|<>|>|<|=)?(.*)$/s);
  const n = raw.trim() === "" ? NaN : Number(raw);
  return (v) => {
    v = plain(v) ?? "";
    const isNum = !Number.isNaN(n) && v !== "" && !Number.isNaN(Number(v));
    if (op && op !== "=" && op !== "<>") {
      if (typeof v !== "number" || Number.isNaN(n)) return false;
      return { ">=": v >= n, "<=": v <= n, ">": v > n, "<": v < n }[op];
    }
    const eq = isNum ? Number(v) === n : /[*?~]/.test(raw) ? typeof v === "string" && wild(raw).test(v) : String(v).toLowerCase() === raw.toLowerCase();
    return op === "<>" ? !eq : eq;
  };
}

/** get(시트 이름|null, 행, 열) → 값(빈칸은 null), size(시트) → 마지막 행, raw(시트, 행, 열) → 수식. whole이면 넘치는 칸까지 모두 돌려준다. */
export function evaluate(formula, at, get, size, raw, whole = false) {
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
  const many = (v) => v?.cells && (v.cells().length > 1 || v.cells()[0].length > 1);
  // 여러 칸에서 값 하나가 필요하면 수식과 같은 행이나 열의 칸을 쓴다.
  const one = (v) => {
    if (!v?.cells) return v;
    const g = v.cells();
    if (!many(v) || !v.row) return g[0][0];
    if (g[0].length === 1 && g[at.r - v.row]) return g[at.r - v.row][0];
    if (g.length === 1 && at.c - v.col in g[0]) return g[0][at.c - v.col];
    return fail("#VALUE!");
  };
  // 배열로 셈하는 함수 안에서는 칸마다 계산한다. 밖에서는 여러 칸도 값 하나로 본다.
  let arrays = 0;
  const zip = (f, ...vs) => {
    if (!arrays || !vs.some(many)) return f(...vs.map(one));
    const g = vs.map((v) => (v?.cells ? v.cells() : [[v]]));
    const [h, w] = [Math.max(...g.map((x) => x.length)), Math.max(...g.map((x) => x[0].length))];
    const pick = (x, r, c) => (x.length === 1 ? x[0] : x[r] ?? fail("#N/A"))[x[0].length === 1 ? 0 : c];
    const out = Array.from({ length: h }, (_, r) => Array.from({ length: w }, (_, c) => f(...g.map((x) => pick(x, r, c)))));
    return { cells: () => out };
  };
  const each = (v, f) => zip(f, v);
  // 문자열이 든 자리를 1부터 센다.
  const find = (part, all) => { const at = str(all).indexOf(str(part)); return at < 0 ? fail("#VALUE!") : at + 1; };
  const str = (v) => String(plain(one(v())) ?? "");
  const n1 = (v) => num(one(v()));
  const matching = (rest) => {
    const conds = [];
    for (let k = 0; k < rest.length; k += 2) conds.push([list(rest[k]()), criterion(one(rest[k + 1]()))]);
    return (k) => conds.every(([r, ok]) => ok(r[k]));
  };
  const fn = {
    AND: (...a) => a.map((x) => one(x())).every(Boolean),
    ISNUMBER: (a) => { try { return typeof plain(one(a())) === "number"; } catch (e) { if (e instanceof SheetError) return false; throw e; } },
    COUNT: (...a) => a.flatMap((x) => list(x())).map(plain).filter((v) => typeof v === "number").length,
    COUNTA: (...a) => a.flatMap((x) => list(x())).filter((v) => v !== null).length,
    COUNTIFS: (...rest) => { const ok = matching(rest); return list(rest[0]()).filter((_, k) => ok(k)).length; },
    ROUND: (a, n) => rounded("round")(one(a()), one(n())),
    ROUNDUP: (a, n) => rounded("ceil")(one(a()), one(n())),
    ROUNDDOWN: (a, n) => rounded("floor")(one(a()), one(n())),
    ABS: (a) => Math.abs(n1(a)),
    INT: (a) => Math.floor(n1(a)),
    MOD: (a, b) => n1(a) - n1(b) * Math.floor(n1(a) / n1(b)),
    MIN: (...a) => Math.min(...a.flatMap((x) => list(x())).map(num)),
    MAX: (...a) => Math.max(...a.flatMap((x) => list(x())).map(num)),
    ARRAYFORMULA: (a) => a(),
    UNIQUE: (r) => { const seen = new Set(); const out = r().cells().filter((l) => !seen.has(JSON.stringify(l)) && seen.add(JSON.stringify(l))); return { cells: () => out }; },
    FILTER: (r, ok) => { const keep = list(ok()); const out = r().cells().filter((_, k) => keep[k]); return out.length ? { cells: () => out } : fail("#N/A"); },
    TEXTJOIN: (sep, skip, ...a) => a.flatMap((x) => list(x())).map((v) => String(plain(v) ?? "")).filter((v) => !one(skip()) || v !== "").join(one(sep())),
    SUMIF: (r, c, sum) => zip((c) => { const ok = criterion(c); const to = list(sum()); return list(r()).reduce((s, v, k) => s + (ok(v) && typeof to[k] === "number" ? to[k] : 0), 0); }, c()),
    RANK: (a, r, up) => { const [v, all] = [n1(a), list(r()).map(plain).filter((x) => typeof x === "number")]; return all.filter((x) => (n1(up) ? x < v : x > v)).length + 1; },
    FIND: find,
    SEARCH: (part, all) => find(() => str(part).toLowerCase(), () => str(all).toLowerCase()),
    LEFT: (a, n) => str(a).slice(0, n1(n)),
    RIGHT: (a, n) => (n1(n) ? str(a).slice(-n1(n)) : ""),
    MID: (a, at, n) => str(a).substr(n1(at) - 1, n1(n)),
    LEN: (a) => zip((v) => String(plain(v) ?? "").length, a()),
    REPT: (a, n) => str(a).repeat(n1(n)),
    SUBSTITUTE: (a, b, c) => str(a).replaceAll(str(b), () => str(c)),
    TEXT: (a, f) => text(plain(one(a())), one(f())),
    CHOOSE: (n, ...a) => one(a[n1(n) - 1]()),
    TODAY: today,
    YEAR: (a) => ymd(one(a()))[0],
    MONTH: (a) => ymd(one(a()))[1],
    DAY: (a) => ymd(one(a()))[2],
    WEEKDAY: (a) => ((Math.floor(n1(a)) - 1) % 7) + 1,
    EDATE: (a, n) => { const [y, m, d] = ymd(one(a())); const last = new Date(Date.UTC(y, m + n1(n), 0)); return serial(last.getUTCFullYear(), last.getUTCMonth() + 1, Math.min(d, last.getUTCDate())); },
    DATEDIF: (a, b, unit) => {
      const [x, z] = [Math.floor(n1(a)), Math.floor(n1(b))];
      if (x > z) fail("#NUM!");
      const [p, q] = [ymd(x), ymd(z)];
      const months = (q[0] - p[0]) * 12 + q[1] - p[1] - (q[2] < p[2] ? 1 : 0);
      return { Y: Math.floor(months / 12), YM: months % 12, M: months, D: z - x }[one(unit())];
    },
    NETWORKDAYS: (a, b) => { let n = 0; for (let d = Math.floor(n1(a)); d <= Math.floor(n1(b)); d++) n += (d - 1) % 7 >= 1 && (d - 1) % 7 <= 5 ? 1 : 0; return n; },
    IF: (c, a, b = () => false) => { const v = c(); return arrays && many(v) ? zip((x, p, q) => (x ? p : q), v, a(), b()) : one(v) ? a() : b(); },
    OR: (...a) => a.map((x) => one(x())).some(Boolean),
    // 셀 하나를 가리키는 참조로 돌려준다. 빈칸은 빈칸으로 견줄 수 있어야 한다.
    INDEX: (r, n) => { const row = r().cells()[one(n()) - 1]; return row ? { cells: () => [[row[0]]] } : fail("#REF!"); },
    MATCH: (key, r, near) => {
      if (one(near()) !== 0) throw new Error("정확히 일치하는 MATCH만 지원");
      const k = plain(one(key()));
      // 글자를 찾을 때는 *, ?, ~를 다른 뜻으로 본다.
      const hit = typeof k === "string" && /[*?~]/.test(k) ? (v) => typeof v === "string" && wild(k).test(v) : (v) => same(plain(v), k);
      const at = list(r()).findIndex((v) => v !== null && hit(v));
      return at < 0 ? fail("#N/A") : at + 1;
    },
    ISNA: (a) => { try { one(a()); return false; } catch (e) { if (e instanceof SheetError) return e.message === "#N/A"; throw e; } },
    SUMPRODUCT: (a) => list(a()).reduce((s, v) => s + num(v), 0),
    ISERROR: (a) => { try { one(a()); return false; } catch (e) { if (e instanceof SheetError) return true; throw e; } },
    UPPER: (a) => str(a).toUpperCase(),
    IFERROR: (a, b) => { try { return one(a()); } catch (e) { if (e instanceof SheetError) return b(); throw e; } },
    SUM: (...a) => a.flatMap((x) => list(x())).map(plain).filter((v) => typeof v === "number").reduce((s, v) => s + v, 0),
    // 범위 안에 든 다른 SUBTOTAL은 빼고 더한다.
    SUBTOTAL: (n, r) => {
      if (n1(n) % 100 !== 9) throw new Error("합계(9, 109)만 지원");
      const inner = r().cells(raw).flat().map((f) => /^=SUBTOTAL\(/i.test(f));
      return list(r()).map(plain).reduce((s, v, k) => s + (typeof v === "number" && !inner[k] ? v : 0), 0);
    },
    TRIM: (a) => str(a).trim().replace(/ +/g, " "),
    VALUE: (a) => {
      const v = one(a());
      const m = typeof v === "string" && v.match(/^(\d{4})-(\d\d)-(\d\d)(?: (\d\d?):(\d\d)(?::(\d\d))?)?$/);
      if (m) return serial(+m[1], +m[2], +m[3]) + ((+m[4] || 0) * 3600 + (+m[5] || 0) * 60 + (+m[6] || 0)) / 86400;
      return v === null ? fail("#VALUE!") : num(v);
    },
    COLUMN: (r) => (r ? r().col : at.c),
    DATE: (y, m, d) => serial(num(one(y())), num(one(m())), num(one(d()))),
    COUNTIF: (r, c) => zip((c) => list(r()).filter(criterion(c)).length, c()),
    SUMIFS: (sum, ...rest) => {
      const ok = matching(rest);
      return list(sum()).map(plain).reduce((t, v, k) => t + (typeof v === "number" && ok(k) ? v : 0), 0);
    },
    VLOOKUP: (key, table, col, near) => zip((k) => {
      k = plain(k);
      const row = near && !near() ? table().cells().find((r) => r[0] !== null && same(plain(r[0]), k)) : table().cells().findLast((r) => plain(r[0]) <= k);
      return row ? row[col() - 1] : fail("#N/A");
    }, key()),
  };
  function primary() {
    let m;
    if (eat(/^\(/)) { const v = compare(); need(/^\)/); return v; }
    if (eat(/^-/)) { const v = primary(); return () => each(v(), (x) => -num(x)); }
    if ((m = eat(/^"((?:[^"]|"")*)"/))) return () => m[1].replace(/""/g, '"');
    if ((m = eat(/^(TRUE|FALSE)\b/))) return () => m[1] === "TRUE";
    if ((m = eat(/^([A-Z]+)\(/))) {
      const f = fn[m[1]];
      if (!f) throw new Error(`모의 환경에 없는 함수: ${m[1]}`);
      const args = [];
      while (!eat(/^\)/)) { args.push(compare()); eat(/^,/); }
      if (!/^(ARRAYFORMULA|SUMPRODUCT|FILTER)$/.test(m[1])) return () => f(...args);
      return () => { arrays++; try { return f(...args); } finally { arrays--; } };
    }
    if ((m = eat(/^\{([^}]*)\}/))) {
      const value = (t) => (/^"/.test(t) ? t.slice(1, -1) : Number(t));
      const out = m[1].split(";").map((r) => r.split(",").map((t) => value(t.trim())));
      return () => ({ cells: () => out });
    }
    if ((m = eat(/^(?:(?:'([^']+)'|([가-힣_][\w가-힣.]*))!)?\$?([A-Z]{1,3})\$?(\d*)(?::\$?([A-Z]{1,3})\$?(\d*))?/))) {
      const [, quoted, bare, c1, r1, c2 = c1, r2 = r1] = m;
      const sheet = quoted ?? bare ?? null;
      let kept;
      return () => ({
        col: colNum(c1),
        row: +r1 || 1,
        cells: (read = get) => {
          if (read === get && kept) return kept;
          const out = [];
          const last = r2 ? +r2 : size(sheet);
          for (let r = r1 ? +r1 : 1; r <= last; r++) {
            const row = [];
            for (let c = colNum(c1); c <= colNum(c2); c++) row.push(read(sheet, r, c));
            out.push(row);
          }
          if (read === get) kept = out;
          return out;
        },
      });
    }
    const n = +need(/^\d+(\.\d+)?/)[0];
    return () => n;
  }
  const pow = binary(primary, /^\^/, (_, a, b) => zip((x, y) => num(x) ** num(y), a, b));
  const mul = binary(pow, /^[*/]/, (o, a, b) => zip((x, y) => (o === "*" ? num(x) * num(y) : num(y) === 0 ? fail("#DIV/0!") : num(x) / num(y)), a, b));
  const add = binary(mul, /^[+-]/, (o, a, b) => zip((x, y) => num(x) + (o === "+" ? 1 : -1) * num(y), a, b));
  const join = binary(add, /^&/, (_, a, b) => zip((x, y) => `${plain(x) ?? ""}${plain(y) ?? ""}`, a, b));
  const compare = binary(join, /^(<>|>=|<=|=|>|<)/, (o, a, b) => zip((x, y) => {
    [x, y] = [plain(x), plain(y)];
    // 숫자는 15자리까지만 견준다.
    const eq = same(x, y);
    return { "=": () => eq, "<>": () => !eq, ">": () => !eq && x > y, "<": () => !eq && x < y, ">=": () => eq || x > y, "<=": () => eq || x < y }[o]();
  }, a, b));
  const run = compare();
  ws();
  if (i !== src.length) throw new Error(`수식을 읽을 수 없습니다: ${formula} (${i})`);
  try { const v = run(); return whole && many(v) ? v : one(v) ?? ""; } catch (e) { if (e instanceof SheetError) return e.message; throw e; }
}
