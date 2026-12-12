export class FErr {
  code: string;
  constructor(code: string) {
    this.code = code;
  }
}
export type Val = number | string | boolean | null | FErr;
interface Range {
  rows: Val[][];
}

export function colName(i: number): string {
  let s = "";
  i++;
  while (i > 0) {
    const m = (i - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    i = Math.floor((i - 1) / 26);
  }
  return s;
}
export function colIndex(s: string): number {
  let n = 0;
  for (const ch of s.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}
export const ref = (r: number, c: number) => colName(c) + (r + 1);
export function parseRef(s: string): { r: number; c: number } | null {
  const m = s.replace(/\$/g, "").match(/^([A-Za-z]{1,3})(\d+)$/);
  if (!m) return null;
  return { r: parseInt(m[2]) - 1, c: colIndex(m[1]) };
}

export function parseInput(raw: string): number | string | boolean {
  const t = raw.trim();
  if (/^-?\d+([.,]\d+)?$/.test(t)) return parseFloat(t.replace(",", "."));
  if (/^-?\d*\.\d+(e[+-]?\d+)?$/i.test(t)) return parseFloat(t);
  if (/^-?\d+(\.\d+)?e[+-]?\d+$/i.test(t)) return parseFloat(t);
  const u = t.toUpperCase();
  if (u === "TRUE" || u === "ИСТИНА") return true;
  if (u === "FALSE" || u === "ЛОЖЬ") return false;
  return raw;
}

type Tok = { t: string; v: string };

function tokenize(src: string): Tok[] | null {
  const out: Tok[] = [];
  let s = src;
  while (s.length) {
    let m: RegExpMatchArray | null;
    if ((m = s.match(/^\s+/))) {
      s = s.slice(m[0].length);
      continue;
    }
    if ((m = s.match(/^(\d+(\.\d+)?([eE][+-]?\d+)?|\.\d+)/))) out.push({ t: "num", v: m[0] });
    else if ((m = s.match(/^"(?:[^"]|"")*"/))) out.push({ t: "str", v: m[0].slice(1, -1).replace(/""/g, '"') });
    else if ((m = s.match(/^[A-Za-zА-Яа-я_][A-Za-zА-Яа-я0-9_.]*(?=\()/))) out.push({ t: "fn", v: m[0].toUpperCase() });
    else if ((m = s.match(/^\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+/))) out.push({ t: "range", v: m[0] });
    else if ((m = s.match(/^\$?[A-Za-z]{1,3}\$?\d+(?![A-Za-z0-9_(])/))) out.push({ t: "cell", v: m[0] });
    else if ((m = s.match(/^[A-Za-zА-Яа-я_][A-Za-zА-Яа-я0-9_.]*/))) out.push({ t: "id", v: m[0].toUpperCase() });
    else if ((m = s.match(/^(<=|>=|<>|[-+*/^&=<>(),;%])/))) out.push({ t: "op", v: m[0] });
    else return null;
    s = s.slice(m[0].length);
  }
  return out;
}

const num = (v: Val): number | FErr => {
  if (v instanceof FErr) return v;
  if (v === null || v === "") return 0;
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return v ? 1 : 0;
  const n = Number(String(v).replace(",", "."));
  return isNaN(n) ? new FErr("#VALUE!") : n;
};
const str = (v: Val): string => (v === null ? "" : v instanceof FErr ? v.code : typeof v === "boolean" ? (v ? "TRUE" : "FALSE") : String(v));

export function fmtNum(n: number): string {
  if (!isFinite(n)) return "#NUM!";
  return String(parseFloat(n.toPrecision(12)));
}

const ALIASES: Record<string, string> = {
  СУММ: "SUM",
  СРЗНАЧ: "AVERAGE",
  МИН: "MIN",
  МАКС: "MAX",
  ЕСЛИ: "IF",
  СЧЁТ: "COUNT",
  СЧЕТ: "COUNT",
  СЧЁТЗ: "COUNTA",
  СЧЕТЗ: "COUNTA",
  ОКРУГЛ: "ROUND",
  ABS: "ABS",
  КОРЕНЬ: "SQRT",
  СТЕПЕНЬ: "POWER",
  ДЛСТР: "LEN",
  ПРОПИСН: "UPPER",
  СТРОЧН: "LOWER",
  СЦЕПИТЬ: "CONCATENATE",
  И: "AND",
  ИЛИ: "OR",
  НЕ: "NOT",
  СЕГОДНЯ: "TODAY",
  ТДАТА: "NOW",
  ОСТАТ: "MOD",
  ЦЕЛОЕ: "INT",
  ПРОИЗВЕД: "PRODUCT",
  СУММЕСЛИ: "SUMIF",
  СЧЁТЕСЛИ: "COUNTIF",
  СЧЕТЕСЛИ: "COUNTIF",
};

export function makeEvaluator(cells: Record<string, string>) {
  const cache = new Map<string, Val>();
  const busy = new Set<string>();

  function cellVal(key: string): Val {
    if (cache.has(key)) return cache.get(key)!;
    const raw = cells[key];
    if (raw === undefined || raw === "") return null;
    if (raw[0] === "=") {
      if (busy.has(key)) return new FErr("#CIRC!");
      busy.add(key);
      const v = evalFormula(raw.slice(1));
      busy.delete(key);
      cache.set(key, v);
      return v;
    }
    const v = raw[0] === "'" ? raw.slice(1) : parseInput(raw);
    cache.set(key, v);
    return v;
  }

  function getRange(a: string): Range {
    const [p, q] = a.split(":");
    const A = parseRef(p)!;
    const B = parseRef(q)!;
    const rows: Val[][] = [];
    for (let r = Math.min(A.r, B.r); r <= Math.max(A.r, B.r); r++) {
      const row: Val[] = [];
      for (let c = Math.min(A.c, B.c); c <= Math.max(A.c, B.c); c++) row.push(cellVal(ref(r, c)));
      rows.push(row);
    }
    return { rows };
  }

  function evalFormula(src: string): Val {
    const tk = tokenize(src);
    if (!tk) return new FErr("#NAME?");
    const toks: Tok[] = tk;
    let i = 0;
    const peek = () => toks[i];
    const isOp = (v: string) => peek() && peek().t === "op" && peek().v === v;
    let failed: FErr | null = null;

    const scalar = (v: Val | Range): Val => {
      if (v && typeof v === "object" && "rows" in v) return v.rows[0]?.[0] ?? null;
      return v as Val;
    };
    const flat = (args: (Val | Range)[]): Val[] => {
      const out: Val[] = [];
      for (const a of args) {
        if (a && typeof a === "object" && "rows" in a) a.rows.forEach((r) => r.forEach((x) => out.push(x)));
        else out.push(a as Val);
      }
      return out;
    };
    const nums = (args: (Val | Range)[]): number[] | FErr => {
      const out: number[] = [];
      for (const a of args) {
        const isRange = a && typeof a === "object" && "rows" in a;
        for (const v of flat([a])) {
          if (v instanceof FErr) return v;
          if (isRange) {
            if (typeof v === "number") out.push(v);
          } else {
            if (v === null) continue;
            const n = num(v);
            if (n instanceof FErr) return n;
            out.push(n);
          }
        }
      }
      return out;
    };

    function cmp(a: Val, b: Val, op: string): Val {
      if (a instanceof FErr) return a;
      if (b instanceof FErr) return b;
      let x: number | string | boolean = a === null ? (typeof b === "string" ? "" : 0) : a;
      let y: number | string | boolean = b === null ? (typeof a === "string" ? "" : 0) : b;
      if (typeof x === "string" && typeof y === "string") {
        x = x.toLowerCase();
        y = y.toLowerCase();
      } else if (typeof x !== typeof y) {
        // numbers < strings < booleans
        const rank = (v: unknown) => (typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2);
        x = rank(x);
        y = rank(y);
      }
      switch (op) {
        case "=": return x === y;
        case "<>": return x !== y;
        case "<": return x < y;
        case ">": return x > y;
        case "<=": return x <= y;
        default: return x >= y;
      }
    }

    function crit(v: Val, c: Val): boolean {
      const cs = str(c);
      const m = cs.match(/^(<=|>=|<>|<|>|=)?(.*)$/)!;
      const op = m[1] || "=";
      const rhs = parseInput(m[2]);
      const r = cmp(v, rhs as Val, op);
      return r === true;
    }

    function callFn(name: string, args: (Val | Range)[]): Val {
      name = ALIASES[name] || name;
      const first = args[0];
      switch (name) {
        case "SUM": { const n = nums(args); return n instanceof FErr ? n : n.reduce((a, b) => a + b, 0); }
        case "PRODUCT": { const n = nums(args); return n instanceof FErr ? n : n.reduce((a, b) => a * b, 1); }
        case "AVERAGE": { const n = nums(args); if (n instanceof FErr) return n; return n.length ? n.reduce((a, b) => a + b, 0) / n.length : new FErr("#DIV/0!"); }
        case "MIN": { const n = nums(args); return n instanceof FErr ? n : n.length ? Math.min(...n) : 0; }
        case "MAX": { const n = nums(args); return n instanceof FErr ? n : n.length ? Math.max(...n) : 0; }
        case "COUNT": return flat(args).filter((v) => typeof v === "number").length;
        case "COUNTA": return flat(args).filter((v) => v !== null && v !== "").length;
        case "IF": { const c = scalar(first); if (c instanceof FErr) return c; const t = c === true || (typeof c === "number" && c !== 0) || (typeof c === "string" && c.toUpperCase() === "TRUE"); return t ? scalar(args[1] ?? true) : scalar(args[2] ?? false); }
        case "ROUND": { const n = num(scalar(first)); const d = num(scalar(args[1] ?? 0)); if (n instanceof FErr) return n; if (d instanceof FErr) return d; const f = Math.pow(10, d); return Math.round(n * f) / f; }
        case "ABS": { const n = num(scalar(first)); return n instanceof FErr ? n : Math.abs(n); }
        case "INT": { const n = num(scalar(first)); return n instanceof FErr ? n : Math.floor(n); }
        case "SQRT": { const n = num(scalar(first)); if (n instanceof FErr) return n; return n < 0 ? new FErr("#NUM!") : Math.sqrt(n); }
        case "POWER": { const a = num(scalar(first)); const b = num(scalar(args[1])); if (a instanceof FErr) return a; if (b instanceof FErr) return b; return Math.pow(a, b); }
        case "MOD": { const a = num(scalar(first)); const b = num(scalar(args[1])); if (a instanceof FErr) return a; if (b instanceof FErr) return b; return b === 0 ? new FErr("#DIV/0!") : a - b * Math.floor(a / b); }
        case "LEN": return str(scalar(first)).length;
        case "UPPER": return str(scalar(first)).toUpperCase();
        case "LOWER": return str(scalar(first)).toLowerCase();
        case "CONCAT":
        case "CONCATENATE": return flat(args).map(str).join("");
        case "AND": return flat(args).every((v) => v === true || (typeof v === "number" && v !== 0));
        case "OR": return flat(args).some((v) => v === true || (typeof v === "number" && v !== 0));
        case "NOT": return !(scalar(first) === true || (typeof scalar(first) === "number" && scalar(first) !== 0));
        case "PI": return Math.PI;
        case "TODAY": return new Date().toLocaleDateString("ru-RU");
        case "NOW": return new Date().toLocaleString("ru-RU");
        case "SUMIF":
        case "COUNTIF": {
          const rg = first as Range;
          if (!rg || !("rows" in rg)) return new FErr("#VALUE!");
          const c = scalar(args[1]);
          const sr = name === "SUMIF" && args[2] && typeof args[2] === "object" && "rows" in args[2] ? (args[2] as Range) : rg;
          let total = 0;
          rg.rows.forEach((row, r) =>
            row.forEach((v, cI) => {
              if (crit(v, c)) {
                if (name === "COUNTIF") total++;
                else {
                  const x = sr.rows[r]?.[cI];
                  if (typeof x === "number") total += x;
                }
              }
            })
          );
          return total;
        }
        default: return new FErr("#NAME?");
      }
    }

    function parseCmp(): Val | Range {
      let l = parseConcat();
      while (peek() && peek().t === "op" && ["=", "<>", "<", ">", "<=", ">="].includes(peek().v)) {
        const op = toks[i++].v;
        const r = parseConcat();
        l = cmp(scalar(l), scalar(r), op);
      }
      return l;
    }
    function parseConcat(): Val | Range {
      let l = parseAdd();
      while (isOp("&")) {
        i++;
        const r = parseAdd();
        const a = scalar(l), b = scalar(r);
        l = a instanceof FErr ? a : b instanceof FErr ? b : str(a) + str(b);
      }
      return l;
    }
    function parseAdd(): Val | Range {
      let l = parseMul();
      while (isOp("+") || isOp("-")) {
        const op = toks[i++].v;
        const r = parseMul();
        const a = num(scalar(l)), b = num(scalar(r));
        l = a instanceof FErr ? a : b instanceof FErr ? b : op === "+" ? a + b : a - b;
      }
      return l;
    }
    function parseMul(): Val | Range {
      let l = parsePow();
      while (isOp("*") || isOp("/")) {
        const op = toks[i++].v;
        const r = parsePow();
        const a = num(scalar(l)), b = num(scalar(r));
        if (a instanceof FErr) l = a;
        else if (b instanceof FErr) l = b;
        else if (op === "*") l = a * b;
        else l = b === 0 ? new FErr("#DIV/0!") : a / b;
      }
      return l;
    }
    function parsePow(): Val | Range {
      let l = parseUnary();
      while (isOp("^")) {
        i++;
        const r = parseUnary();
        const a = num(scalar(l)), b = num(scalar(r));
        l = a instanceof FErr ? a : b instanceof FErr ? b : Math.pow(a, b);
      }
      return l;
    }
    function parseUnary(): Val | Range {
      if (isOp("-")) {
        i++;
        const v = num(scalar(parseUnary()));
        return v instanceof FErr ? v : -v;
      }
      if (isOp("+")) {
        i++;
        return parseUnary();
      }
      return parsePercent();
    }
    function parsePercent(): Val | Range {
      let v = parsePrimary();
      while (isOp("%")) {
        i++;
        const n = num(scalar(v));
        v = n instanceof FErr ? n : n / 100;
      }
      return v;
    }
    function parsePrimary(): Val | Range {
      const t = toks[i++];
      if (!t) { failed = new FErr("#ERROR!"); return failed; }
      if (t.t === "num") return parseFloat(t.v);
      if (t.t === "str") return t.v;
      if (t.t === "cell") {
        const p = parseRef(t.v)!;
        if (p.r < 0 || p.c < 0) return new FErr("#REF!");
        return cellVal(ref(p.r, p.c));
      }
      if (t.t === "range") return getRange(t.v);
      if (t.t === "id") {
        if (t.v === "TRUE" || t.v === "ИСТИНА") return true;
        if (t.v === "FALSE" || t.v === "ЛОЖЬ") return false;
        return new FErr("#NAME?");
      }
      if (t.t === "fn") {
        i++; // (
        const args: (Val | Range)[] = [];
        if (!isOp(")")) {
          for (;;) {
            args.push(parseCmp());
            if (isOp(",") || isOp(";")) { i++; continue; }
            break;
          }
        }
        if (!isOp(")")) { failed = new FErr("#ERROR!"); return failed; }
        i++;
        return callFn(t.v, args);
      }
      if (t.t === "op" && t.v === "(") {
        const v = parseCmp();
        if (!isOp(")")) { failed = new FErr("#ERROR!"); return failed; }
        i++;
        return v;
      }
      failed = new FErr("#ERROR!");
      return failed;
    }

    const res = parseCmp();
    if (failed) return failed;
    if (i < toks.length) return new FErr("#ERROR!");
    return scalar(res);
  }

  return { value: cellVal };
}

export function formatValue(v: Val, fmt?: string): string {
  if (v === null) return "";
  if (v instanceof FErr) return v.code;
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (typeof v === "string") return v;
  switch (fmt) {
    case "num2": return v.toLocaleString("ru-RU", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    case "int": return Math.round(v).toLocaleString("ru-RU");
    case "percent": return (v * 100).toFixed(2) + "%";
    case "money": return v.toLocaleString("ru-RU", { style: "currency", currency: "RUB" });
    case "sci": return v.toExponential(2);
    default: return fmtNum(v);
  }
}

/** Shift references in formula when rows/cols are inserted (delta>0) or deleted (delta<0). */
export function shiftFormula(f: string, axis: "r" | "c", at: number, delta: number): string {
  return f
    .split(/("(?:[^"]|"")*")/)
    .map((part, idx) => {
      if (idx % 2) return part;
      return part.replace(/(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])/g, (_m, d1, cl, d2, rw) => {
        let r = parseInt(rw) - 1;
        let c = colIndex(cl);
        if (axis === "r") {
          if (r >= at) {
            if (delta < 0 && r < at - delta) return "#REF!";
            r += delta;
          }
        } else if (c >= at) {
          if (delta < 0 && c < at - delta) return "#REF!";
          c += delta;
        }
        return d1 + colName(c) + d2 + (r + 1);
      });
    })
    .join("");
}
