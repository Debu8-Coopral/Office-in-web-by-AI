// Движок формул: токенизатор, парсер, вычислитель и вспомогательные функции для электронных таблиц

export class XlError {
  constructor(public code: string) {}
  toString() {
    return this.code;
  }
}
export type Scalar = number | string | boolean | null;
export type Val = Scalar | XlError;
export type Matrix = Val[][];

/* ───────────── Адреса ───────────── */
export function colName(c: number) {
  let s = "";
  c++;
  while (c > 0) {
    const m = (c - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    c = Math.floor((c - 1) / 26);
  }
  return s;
}
export function colIndex(s: string) {
  let n = 0;
  for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64;
  return n - 1;
}
export const addr = (r: number, c: number) => colName(c) + (r + 1);
export function parseAddr(s: string) {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(s.trim());
  if (!m) return null;
  return { r: parseInt(m[2], 10) - 1, c: colIndex(m[1]) };
}

/* ───────────── Числа и даты ───────────── */
export function parseNumber(str: string): number | null {
  let s = str.trim().replace(/[\s\u00a0]/g, "");
  if (!s) return null;
  let pct = false;
  if (s.endsWith("%")) {
    pct = true;
    s = s.slice(0, -1);
  }
  if (/^[+-]?\d+,\d+$/.test(s) || /^[+-]?\d*,\d+(e[+-]?\d+)?$/i.test(s)) s = s.replace(",", ".");
  if (!/^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(s)) return null;
  const n = Number(s);
  if (!isFinite(n)) return null;
  return pct ? n / 100 : n;
}

export function literalOf(raw: string): Val {
  if (raw === "") return null;
  if (raw[0] === "'") return raw.slice(1);
  const u = raw.toUpperCase();
  if (u === "TRUE" || u === "ИСТИНА") return true;
  if (u === "FALSE" || u === "ЛОЖЬ") return false;
  const n = parseNumber(raw);
  if (n !== null) return n;
  return raw;
}

export function fmtGeneral(n: number): string {
  if (!isFinite(n)) return "#NUM!";
  const a = Math.abs(n);
  const s =
    a >= 1e11 || (a < 1e-6 && n !== 0)
      ? n.toExponential(5).replace(/\.?0+e/, "e")
      : String(Number(n.toPrecision(12)));
  return s.replace(".", ",");
}

const D0 = Date.UTC(1899, 11, 30);
export const serialToDate = (n: number) => new Date(D0 + Math.floor(n) * 864e5);
export const dateToSerial = (d: Date) => Math.floor((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - D0) / 864e5);
export function fmtDate(n: number) {
  const d = serialToDate(n);
  const p = (x: number) => String(x).padStart(2, "0");
  return `${p(d.getUTCDate())}.${p(d.getUTCMonth() + 1)}.${d.getUTCFullYear()}`;
}

/* ───────────── Токенизатор ───────────── */
interface Tok {
  t: "num" | "str" | "ref" | "range" | "id" | "op" | "eof";
  v?: string | number;
  sheet?: string;
  r?: number;
  c?: number;
  r2?: number;
  c2?: number;
}

const REF_RE =
  /^(?:(?:'([^']+)'|([A-Za-z0-9_А-Яа-яЁё]+))!)?\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?(?![A-Za-z0-9_(А-Яа-яЁё])/;
const COLRANGE_RE = /^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})(?![A-Za-z0-9_(А-Яа-яЁё])/;
const NUM_RE = /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/;
const ID_RE = /^[A-Za-zА-Яа-яЁё_][A-Za-zА-Яа-яЁё0-9_.]*/;
const MAXR = 1048575;

function tokenize(src: string): Tok[] {
  const out: Tok[] = [];
  let i = 0;
  while (i < src.length) {
    const ch = src[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    const rest = src.slice(i);
    if (ch === '"') {
      let j = i + 1;
      let s = "";
      while (j < src.length) {
        if (src[j] === '"') {
          if (src[j + 1] === '"') {
            s += '"';
            j += 2;
            continue;
          }
          break;
        }
        s += src[j++];
      }
      if (j >= src.length) throw new XlError("#ERROR!");
      out.push({ t: "str", v: s });
      i = j + 1;
      continue;
    }
    let m: RegExpExecArray | null;
    if ((m = REF_RE.exec(rest))) {
      const sheet = m[1] ?? m[2];
      const r = parseInt(m[4], 10) - 1;
      const c = colIndex(m[3]);
      if (m[5]) out.push({ t: "range", sheet, r, c, r2: parseInt(m[6], 10) - 1, c2: colIndex(m[5]) });
      else out.push({ t: "ref", sheet, r, c });
      i += m[0].length;
      continue;
    }
    if ((m = COLRANGE_RE.exec(rest))) {
      out.push({ t: "range", r: 0, c: colIndex(m[1]), r2: MAXR, c2: colIndex(m[2]) });
      i += m[0].length;
      continue;
    }
    if ((m = NUM_RE.exec(rest))) {
      out.push({ t: "num", v: parseFloat(m[0]) });
      i += m[0].length;
      continue;
    }
    if ((m = ID_RE.exec(rest))) {
      out.push({ t: "id", v: m[0] });
      i += m[0].length;
      continue;
    }
    const two = src.substr(i, 2);
    if (two === "<>" || two === "<=" || two === ">=") {
      out.push({ t: "op", v: two });
      i += 2;
      continue;
    }
    if ("+-*/^&=<>%(),;:".includes(ch)) {
      out.push({ t: "op", v: ch });
      i++;
      continue;
    }
    throw new XlError("#NAME?");
  }
  out.push({ t: "eof" });
  return out;
}

/* ───────────── Парсер ───────────── */
export type Node =
  | { k: "num"; v: number }
  | { k: "str"; v: string }
  | { k: "bool"; v: boolean }
  | { k: "err"; v: string }
  | { k: "ref"; sheet?: string; r: number; c: number }
  | { k: "range"; sheet?: string; r1: number; c1: number; r2: number; c2: number }
  | { k: "un"; op: string; x: Node }
  | { k: "pct"; x: Node }
  | { k: "bin"; op: string; l: Node; r: Node }
  | { k: "call"; name: string; args: Node[] };

function parse(src: string): Node {
  const toks = tokenize(src);
  let i = 0;
  const peek = () => toks[i];
  const next = () => toks[i++];
  const isOp = (v: string) => peek().t === "op" && peek().v === v;

  const cmp = (): Node => {
    let l = cat();
    while (peek().t === "op" && ["=", "<>", "<", ">", "<=", ">="].includes(peek().v as string)) {
      const op = next().v as string;
      l = { k: "bin", op, l, r: cat() };
    }
    return l;
  };
  const cat = (): Node => {
    let l = add();
    while (isOp("&")) {
      next();
      l = { k: "bin", op: "&", l, r: add() };
    }
    return l;
  };
  const add = (): Node => {
    let l = mul();
    while (isOp("+") || isOp("-")) {
      const op = next().v as string;
      l = { k: "bin", op, l, r: mul() };
    }
    return l;
  };
  const mul = (): Node => {
    let l = pow();
    while (isOp("*") || isOp("/")) {
      const op = next().v as string;
      l = { k: "bin", op, l, r: pow() };
    }
    return l;
  };
  const pow = (): Node => {
    let l = unary();
    while (isOp("^")) {
      next();
      l = { k: "bin", op: "^", l, r: unary() };
    }
    return l;
  };
  const unary = (): Node => {
    if (isOp("-") || isOp("+")) {
      const op = next().v as string;
      return { k: "un", op, x: unary() };
    }
    return post();
  };
  const post = (): Node => {
    let x = prim();
    while (isOp("%")) {
      next();
      x = { k: "pct", x };
    }
    return x;
  };
  const prim = (): Node => {
    const t = next();
    switch (t.t) {
      case "num":
        return { k: "num", v: t.v as number };
      case "str":
        return { k: "str", v: t.v as string };
      case "ref":
        return { k: "ref", sheet: t.sheet, r: t.r!, c: t.c! };
      case "range":
        return {
          k: "range",
          sheet: t.sheet,
          r1: Math.min(t.r!, t.r2!),
          c1: Math.min(t.c!, t.c2!),
          r2: Math.max(t.r!, t.r2!),
          c2: Math.max(t.c!, t.c2!),
        };
      case "id": {
        const name = String(t.v).toUpperCase();
        if (isOp("(")) {
          next();
          const args: Node[] = [];
          if (isOp(")")) {
            next();
            return { k: "call", name, args };
          }
          for (;;) {
            if (isOp(",") || isOp(";") || isOp(")")) args.push({ k: "str", v: "\u0000empty" });
            else args.push(cmp());
            if (isOp(",") || isOp(";")) {
              next();
              continue;
            }
            if (isOp(")")) {
              next();
              break;
            }
            throw new XlError("#ERROR!");
          }
          return { k: "call", name, args };
        }
        if (name === "TRUE" || name === "ИСТИНА") return { k: "bool", v: true };
        if (name === "FALSE" || name === "ЛОЖЬ") return { k: "bool", v: false };
        throw new XlError("#NAME?");
      }
      case "op":
        if (t.v === "(") {
          const e = cmp();
          if (!isOp(")")) throw new XlError("#ERROR!");
          next();
          return e;
        }
        throw new XlError("#ERROR!");
      default:
        throw new XlError("#ERROR!");
    }
  };

  const r = cmp();
  if (peek().t !== "eof") throw new XlError("#ERROR!");
  return r;
}

const astCache = new Map<string, Node | XlError>();
function getAst(src: string): Node {
  let a = astCache.get(src);
  if (!a) {
    try {
      a = parse(src);
    } catch (e) {
      a = e instanceof XlError ? e : new XlError("#ERROR!");
    }
    if (astCache.size > 5000) astCache.clear();
    astCache.set(src, a);
  }
  if (a instanceof XlError) throw a;
  return a;
}

/* ───────────── Вычисление ───────────── */
export interface EvalCtx {
  cell(sheet: string | undefined, r: number, c: number): Val;
  dims(sheet: string | undefined): { rows: number; cols: number };
}

const scalar = (x: Val | Matrix): Val => (Array.isArray(x) ? x[0]?.[0] ?? null : x);

function toNum(v: Val): number {
  if (v instanceof XlError) throw v;
  if (v === null) return 0;
  if (typeof v === "boolean") return v ? 1 : 0;
  if (typeof v === "number") return v;
  const n = parseNumber(v);
  if (n === null) throw new XlError("#VALUE!");
  return n;
}
function toStr(v: Val): string {
  if (v instanceof XlError) throw v;
  if (v === null) return "";
  if (typeof v === "boolean") return v ? "ИСТИНА" : "ЛОЖЬ";
  if (typeof v === "number") return fmtGeneral(v);
  return v;
}
function toBool(v: Val): boolean {
  if (v instanceof XlError) throw v;
  if (v === null) return false;
  if (typeof v === "boolean") return v;
  if (typeof v === "number") return v !== 0;
  const u = v.toUpperCase();
  if (u === "TRUE" || u === "ИСТИНА") return true;
  if (u === "FALSE" || u === "ЛОЖЬ") return false;
  throw new XlError("#VALUE!");
}

const typeRank = (v: Val) => (typeof v === "number" || v === null ? 0 : typeof v === "string" ? 1 : 2);
function compare(a: Val, b: Val): number {
  if (a instanceof XlError) throw a;
  if (b instanceof XlError) throw b;
  if (a === null) a = typeof b === "string" ? "" : typeof b === "boolean" ? false : 0;
  if (b === null) b = typeof a === "string" ? "" : typeof a === "boolean" ? false : 0;
  const ra = typeRank(a);
  const rb = typeRank(b);
  if (ra !== rb) return ra - rb;
  if (typeof a === "string") {
    const x = a.toLowerCase();
    const y = (b as string).toLowerCase();
    return x < y ? -1 : x > y ? 1 : 0;
  }
  const x = Number(a);
  const y = Number(b);
  return x < y ? -1 : x > y ? 1 : 0;
}

function ev(n: Node, ctx: EvalCtx): Val | Matrix {
  switch (n.k) {
    case "num":
    case "str":
    case "bool":
      return n.v;
    case "err":
      throw new XlError(n.v);
    case "ref":
      return ctx.cell(n.sheet, n.r, n.c);
    case "range": {
      const d = ctx.dims(n.sheet);
      const r2 = Math.min(n.r2, Math.max(d.rows - 1, n.r1));
      const c2 = Math.min(n.c2, Math.max(d.cols - 1, n.c1));
      const m: Matrix = [];
      for (let r = n.r1; r <= r2; r++) {
        const row: Val[] = [];
        for (let c = n.c1; c <= c2; c++) row.push(ctx.cell(n.sheet, r, c));
        m.push(row);
      }
      return m;
    }
    case "un": {
      const v = toNum(scalar(ev(n.x, ctx)));
      return n.op === "-" ? -v : v;
    }
    case "pct":
      return toNum(scalar(ev(n.x, ctx))) / 100;
    case "bin": {
      const a = scalar(ev(n.l, ctx));
      const b = scalar(ev(n.r, ctx));
      switch (n.op) {
        case "+":
          return chk(toNum(a) + toNum(b));
        case "-":
          return chk(toNum(a) - toNum(b));
        case "*":
          return chk(toNum(a) * toNum(b));
        case "/": {
          const d = toNum(b);
          if (d === 0) throw new XlError("#DIV/0!");
          return chk(toNum(a) / d);
        }
        case "^":
          return chk(Math.pow(toNum(a), toNum(b)));
        case "&":
          return toStr(a) + toStr(b);
        case "=":
          return compare(a, b) === 0;
        case "<>":
          return compare(a, b) !== 0;
        case "<":
          return compare(a, b) < 0;
        case ">":
          return compare(a, b) > 0;
        case "<=":
          return compare(a, b) <= 0;
        case ">=":
          return compare(a, b) >= 0;
      }
      throw new XlError("#ERROR!");
    }
    case "call":
      return callFn(n, ctx);
  }
}

function chk(x: number) {
  if (!isFinite(x)) throw new XlError("#NUM!");
  return x;
}

const isEmptyArg = (n: Node) => n.k === "str" && n.v === "\u0000empty";

function callFn(n: Extract<Node, { k: "call" }>, ctx: EvalCtx): Val | Matrix {
  const name = ALIAS[n.name] ?? n.name;
  const a = n.args;
  const sc = (i: number) => scalar(ev(a[i], ctx));
  switch (name) {
    case "IF": {
      if (a.length < 2) throw new XlError("#VALUE!");
      if (toBool(sc(0))) return isEmptyArg(a[1]) ? 0 : ev(a[1], ctx);
      return a.length > 2 ? (isEmptyArg(a[2]) ? 0 : ev(a[2], ctx)) : false;
    }
    case "IFS": {
      for (let i = 0; i + 1 < a.length; i += 2) if (toBool(sc(i))) return ev(a[i + 1], ctx);
      throw new XlError("#N/A");
    }
    case "IFERROR":
    case "IFNA": {
      try {
        const v = scalar(ev(a[0], ctx));
        if (v instanceof XlError) return ev(a[1], ctx);
        return v;
      } catch (e) {
        if (e instanceof XlError) return ev(a[1], ctx);
        throw e;
      }
    }
    case "ISERROR":
    case "ISERR":
    case "ISNA": {
      try {
        return scalar(ev(a[0], ctx)) instanceof XlError;
      } catch (e) {
        if (e instanceof XlError) return true;
        throw e;
      }
    }
  }
  const args = a.map((x) => (isEmptyArg(x) ? null : ev(x, ctx)));
  const f = FUNCS[name];
  if (!f) throw new XlError("#NAME?");
  return f(args, ctx);
}

export function evalFormula(src: string, ctx: EvalCtx): Val {
  try {
    const v = scalar(ev(getAst(src), ctx));
    return v === undefined ? null : v;
  } catch (e) {
    if (e instanceof XlError) return e;
    if (e instanceof RangeError) return new XlError("#STACK!");
    return new XlError("#ERROR!");
  }
}

/* ───────────── Функции ───────────── */
type Arg = Val | Matrix;

const ALIAS: Record<string, string> = {
  СУММ: "SUM", СРЗНАЧ: "AVERAGE", МИН: "MIN", МАКС: "MAX", СЧЁТ: "COUNT", СЧЕТ: "COUNT", СЧЁТЗ: "COUNTA", СЧЕТЗ: "COUNTA",
  СЧИТАТЬПУСТОТЫ: "COUNTBLANK", ЕСЛИ: "IF", ЕСЛИМН: "IFS", ЕСЛИОШИБКА: "IFERROR", И: "AND", ИЛИ: "OR", НЕ: "NOT",
  ОКРУГЛ: "ROUND", ОКРУГЛВВЕРХ: "ROUNDUP", ОКРУГЛВНИЗ: "ROUNDDOWN", КОРЕНЬ: "SQRT", СТЕПЕНЬ: "POWER", ОСТАТ: "MOD",
  ЦЕЛОЕ: "INT", ПИ: "PI", СЦЕПИТЬ: "CONCATENATE", СЦЕП: "CONCAT", ДЛСТР: "LEN", ПРОПИСН: "UPPER", СТРОЧН: "LOWER",
  СЖПРОБЕЛЫ: "TRIM", ЛЕВСИМВ: "LEFT", ПРАВСИМВ: "RIGHT", ПСТР: "MID", СУММЕСЛИ: "SUMIF", СУММЕСЛИМН: "SUMIFS",
  СЧЁТЕСЛИ: "COUNTIF", СЧЕТЕСЛИ: "COUNTIF", СЧЁТЕСЛИМН: "COUNTIFS", СЧЕТЕСЛИМН: "COUNTIFS", СРЗНАЧЕСЛИ: "AVERAGEIF",
  СЕГОДНЯ: "TODAY", ТДАТА: "NOW", ВПР: "VLOOKUP", МЕДИАНА: "MEDIAN", ПРОИЗВЕД: "PRODUCT", СЛЧИС: "RAND",
  СЛУЧМЕЖДУ: "RANDBETWEEN", ТЕКСТ: "TEXT", ПОДСТАВИТЬ: "SUBSTITUTE", НАЙТИ: "FIND", НАИБОЛЬШИЙ: "LARGE",
  НАИМЕНЬШИЙ: "SMALL", СТАНДОТКЛОН: "STDEV", ЕЧИСЛО: "ISNUMBER", ЕПУСТО: "ISBLANK", ИНДЕКС: "INDEX", ПОИСКПОЗ: "MATCH",
  СУММПРОИЗВ: "SUMPRODUCT", ДАТА: "DATE", ГОД: "YEAR", МЕСЯЦ: "MONTH", ДЕНЬ: "DAY", ЗНАЧЕН: "VALUE", ПОВТОР: "REPT",
  ЗНАК: "SIGN", ОКРВВЕРХ: "CEILING", ОКРВНИЗ: "FLOOR", МОДУЛЬ: "ABS", ЕОШИБКА: "ISERROR", ЛН: "LN", ЛОГ10: "LOG10",
  ЕТЕКСТ: "ISTEXT", СТРОЧН2: "LOWER", ПРОПНАЧ: "PROPER",
};

const flat = (args: Arg[]): Val[] => {
  const out: Val[] = [];
  for (const a of args) {
    if (Array.isArray(a)) for (const row of a) for (const v of row) out.push(v);
    else out.push(a);
  }
  return out;
};

function numsOf(args: Arg[]): number[] {
  const out: number[] = [];
  for (const a of args) {
    if (Array.isArray(a)) {
      for (const row of a)
        for (const v of row) {
          if (v instanceof XlError) throw v;
          if (typeof v === "number") out.push(v);
        }
    } else if (a !== null) out.push(toNum(a));
  }
  return out;
}

function critFn(c: Val): (v: Val) => boolean {
  if (c instanceof XlError) throw c;
  if (typeof c === "number") return (v) => (typeof v === "number" ? v === c : typeof v === "string" && parseNumber(v) === c);
  if (typeof c === "boolean") return (v) => v === c;
  if (c === null) return (v) => v === null || v === "";
  let op = "=";
  let s = c;
  const m = /^(<=|>=|<>|<|>|=)([\s\S]*)$/.exec(c);
  if (m) {
    op = m[1];
    s = m[2];
  }
  const n = parseNumber(s);
  const re = new RegExp(
    "^" + s.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, ".*").replace(/\?/g, ".") + "$",
    "i"
  );
  return (v) => {
    if (v instanceof XlError) return false;
    if (n !== null && s.trim() !== "" && (typeof v === "number" || (typeof v === "string" && parseNumber(v) !== null))) {
      const x = typeof v === "number" ? v : parseNumber(v as string)!;
      switch (op) {
        case "=": return x === n;
        case "<>": return x !== n;
        case "<": return x < n;
        case ">": return x > n;
        case "<=": return x <= n;
        default: return x >= n;
      }
    }
    const t = v === null ? "" : typeof v === "string" ? v : toStr(v);
    switch (op) {
      case "=": return re.test(t);
      case "<>": return !re.test(t);
      case "<": return t.toLowerCase() < s.toLowerCase();
      case ">": return t.toLowerCase() > s.toLowerCase();
      case "<=": return t.toLowerCase() <= s.toLowerCase();
      default: return t.toLowerCase() >= s.toLowerCase();
    }
  };
}

const mat = (a: Arg): Matrix => (Array.isArray(a) ? a : [[a]]);
const roundTo = (x: number, d: number, mode: "r" | "u" | "d") => {
  const k = Math.pow(10, d);
  const y = x * k;
  const v = mode === "r" ? Math.sign(y) * Math.round(Math.abs(y) + 1e-12) : mode === "u" ? Math.sign(y) * Math.ceil(Math.abs(y) - 1e-12) : Math.sign(y) * Math.floor(Math.abs(y) + 1e-12);
  return v / k;
};

function ifs(args: Arg[], start: number, sumRange: Matrix | null): number[] | number {
  // возвращает список индексов (в плоском виде), удовлетворяющих всем условиям
  const pairs: { m: Val[]; f: (v: Val) => boolean }[] = [];
  for (let i = start; i + 1 < args.length; i += 2) pairs.push({ m: flat([args[i]]), f: critFn(scalar(args[i + 1])) });
  const n = pairs[0]?.m.length ?? 0;
  const idx: number[] = [];
  for (let k = 0; k < n; k++) if (pairs.every((p) => p.f(p.m[k] ?? null))) idx.push(k);
  void sumRange;
  return idx;
}

function lookupEq(a: Val, b: Val) {
  try {
    return compare(a, b) === 0;
  } catch {
    return false;
  }
}

function textFmt(v: Val, f: string): string {
  if (typeof v !== "number") return toStr(v);
  const plain = f.replace(/"[^"]*"/g, "");
  if (/[dmyдмг]/i.test(plain) && !/^[0#,.%\s]+$/.test(plain)) {
    const d = serialToDate(v);
    const p = (x: number) => String(x).padStart(2, "0");
    return f.replace(/yyyy|гггг|yy|гг|dd|дд|mm|мм|d|д|m|м/gi, (t) => {
      const l = t.toLowerCase();
      if (l === "yyyy" || l === "гггг") return String(d.getUTCFullYear());
      if (l === "yy" || l === "гг") return String(d.getUTCFullYear()).slice(-2);
      if (l === "dd" || l === "дд") return p(d.getUTCDate());
      if (l === "mm" || l === "мм") return p(d.getUTCMonth() + 1);
      if (l === "d" || l === "д") return String(d.getUTCDate());
      return String(d.getUTCMonth() + 1);
    });
  }
  const pct = f.includes("%");
  const dec = (f.split(".")[1] ?? "").replace(/[^0#]/g, "").length;
  const s = (pct ? v * 100 : v).toLocaleString("ru-RU", {
    minimumFractionDigits: dec,
    maximumFractionDigits: dec,
    useGrouping: f.includes(","),
  });
  return pct ? s + "%" : s;
}

const FUNCS: Record<string, (a: Arg[], ctx: EvalCtx) => Arg> = {
  SUM: (a) => numsOf(a).reduce((x, y) => x + y, 0),
  AVERAGE: (a) => {
    const n = numsOf(a);
    if (!n.length) throw new XlError("#DIV/0!");
    return n.reduce((x, y) => x + y, 0) / n.length;
  },
  MIN: (a) => {
    const n = numsOf(a);
    return n.length ? Math.min(...n) : 0;
  },
  MAX: (a) => {
    const n = numsOf(a);
    return n.length ? Math.max(...n) : 0;
  },
  COUNT: (a) => {
    let k = 0;
    for (const x of a) {
      if (Array.isArray(x)) k += flat([x]).filter((v) => typeof v === "number").length;
      else if (typeof x === "number" || (typeof x === "string" && parseNumber(x) !== null)) k++;
    }
    return k;
  },
  COUNTA: (a) => flat(a).filter((v) => v !== null && v !== "").length,
  COUNTBLANK: (a) => flat(a).filter((v) => v === null || v === "").length,
  PRODUCT: (a) => numsOf(a).reduce((x, y) => x * y, 1),
  MEDIAN: (a) => {
    const n = numsOf(a).sort((x, y) => x - y);
    if (!n.length) throw new XlError("#NUM!");
    const m = Math.floor(n.length / 2);
    return n.length % 2 ? n[m] : (n[m - 1] + n[m]) / 2;
  },
  STDEV: (a) => {
    const n = numsOf(a);
    if (n.length < 2) throw new XlError("#DIV/0!");
    const m = n.reduce((x, y) => x + y, 0) / n.length;
    return Math.sqrt(n.reduce((s, x) => s + (x - m) ** 2, 0) / (n.length - 1));
  },
  LARGE: (a) => {
    const n = numsOf([a[0]]).sort((x, y) => y - x);
    const k = toNum(scalar(a[1]));
    if (k < 1 || k > n.length) throw new XlError("#NUM!");
    return n[k - 1];
  },
  SMALL: (a) => {
    const n = numsOf([a[0]]).sort((x, y) => x - y);
    const k = toNum(scalar(a[1]));
    if (k < 1 || k > n.length) throw new XlError("#NUM!");
    return n[k - 1];
  },
  AND: (a) => flat(a).filter((v) => v !== null && v !== "").every((v) => toBool(v)),
  OR: (a) => flat(a).filter((v) => v !== null && v !== "").some((v) => toBool(v)),
  NOT: (a) => !toBool(scalar(a[0])),
  ABS: (a) => Math.abs(toNum(scalar(a[0]))),
  SQRT: (a) => {
    const x = toNum(scalar(a[0]));
    if (x < 0) throw new XlError("#NUM!");
    return Math.sqrt(x);
  },
  POWER: (a) => chk(Math.pow(toNum(scalar(a[0])), toNum(scalar(a[1])))),
  MOD: (a) => {
    const x = toNum(scalar(a[0]));
    const y = toNum(scalar(a[1]));
    if (y === 0) throw new XlError("#DIV/0!");
    return x - y * Math.floor(x / y);
  },
  INT: (a) => Math.floor(toNum(scalar(a[0]))),
  SIGN: (a) => Math.sign(toNum(scalar(a[0]))),
  PI: () => Math.PI,
  EXP: (a) => chk(Math.exp(toNum(scalar(a[0])))),
  LN: (a) => {
    const x = toNum(scalar(a[0]));
    if (x <= 0) throw new XlError("#NUM!");
    return Math.log(x);
  },
  LOG10: (a) => {
    const x = toNum(scalar(a[0]));
    if (x <= 0) throw new XlError("#NUM!");
    return Math.log10(x);
  },
  SIN: (a) => Math.sin(toNum(scalar(a[0]))),
  COS: (a) => Math.cos(toNum(scalar(a[0]))),
  TAN: (a) => Math.tan(toNum(scalar(a[0]))),
  ROUND: (a) => roundTo(toNum(scalar(a[0])), a[1] == null ? 0 : toNum(scalar(a[1])), "r"),
  ROUNDUP: (a) => roundTo(toNum(scalar(a[0])), a[1] == null ? 0 : toNum(scalar(a[1])), "u"),
  ROUNDDOWN: (a) => roundTo(toNum(scalar(a[0])), a[1] == null ? 0 : toNum(scalar(a[1])), "d"),
  CEILING: (a) => {
    const s = a[1] == null ? 1 : toNum(scalar(a[1]));
    return s === 0 ? 0 : Math.ceil(toNum(scalar(a[0])) / s) * s;
  },
  FLOOR: (a) => {
    const s = a[1] == null ? 1 : toNum(scalar(a[1]));
    return s === 0 ? 0 : Math.floor(toNum(scalar(a[0])) / s) * s;
  },
  RAND: () => Math.random(),
  RANDBETWEEN: (a) => {
    const lo = Math.ceil(toNum(scalar(a[0])));
    const hi = Math.floor(toNum(scalar(a[1])));
    return lo + Math.floor(Math.random() * (hi - lo + 1));
  },
  CONCATENATE: (a) => flat(a).map(toStr).join(""),
  CONCAT: (a) => flat(a).map(toStr).join(""),
  LEN: (a) => toStr(scalar(a[0])).length,
  UPPER: (a) => toStr(scalar(a[0])).toUpperCase(),
  LOWER: (a) => toStr(scalar(a[0])).toLowerCase(),
  PROPER: (a) => toStr(scalar(a[0])).toLowerCase().replace(/(^|[^a-zа-яё])([a-zа-яё])/g, (_m, p, c) => p + c.toUpperCase()),
  TRIM: (a) => toStr(scalar(a[0])).trim().replace(/\s+/g, " "),
  LEFT: (a) => toStr(scalar(a[0])).slice(0, a[1] == null ? 1 : toNum(scalar(a[1]))),
  RIGHT: (a) => {
    const s = toStr(scalar(a[0]));
    const k = a[1] == null ? 1 : toNum(scalar(a[1]));
    return k <= 0 ? "" : s.slice(-k);
  },
  MID: (a) => {
    const s = toStr(scalar(a[0]));
    const st = toNum(scalar(a[1]));
    if (st < 1) throw new XlError("#VALUE!");
    return s.substr(st - 1, toNum(scalar(a[2])));
  },
  SUBSTITUTE: (a) => toStr(scalar(a[0])).split(toStr(scalar(a[1]))).join(toStr(scalar(a[2]))),
  FIND: (a) => {
    const i = toStr(scalar(a[1])).indexOf(toStr(scalar(a[0])), a[2] == null ? 0 : toNum(scalar(a[2])) - 1);
    if (i < 0) throw new XlError("#VALUE!");
    return i + 1;
  },
  REPT: (a) => toStr(scalar(a[0])).repeat(Math.max(0, toNum(scalar(a[1])))),
  VALUE: (a) => toNum(scalar(a[0])),
  TEXT: (a) => textFmt(scalar(a[0]), toStr(scalar(a[1]))),
  ISNUMBER: (a) => typeof scalar(a[0]) === "number",
  ISTEXT: (a) => typeof scalar(a[0]) === "string",
  ISBLANK: (a) => scalar(a[0]) === null,
  TODAY: () => dateToSerial(new Date()),
  NOW: () => {
    const d = new Date();
    return dateToSerial(d) + (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400;
  },
  DATE: (a) => dateToSerial(new Date(toNum(scalar(a[0])), toNum(scalar(a[1])) - 1, toNum(scalar(a[2])))),
  YEAR: (a) => serialToDate(toNum(scalar(a[0]))).getUTCFullYear(),
  MONTH: (a) => serialToDate(toNum(scalar(a[0]))).getUTCMonth() + 1,
  DAY: (a) => serialToDate(toNum(scalar(a[0]))).getUTCDate(),
  SUMIF: (a) => {
    const f = critFn(scalar(a[1]));
    const r = flat([a[0]]);
    const s = a[2] ? flat([a[2]]) : r;
    let t = 0;
    r.forEach((v, i) => {
      if (f(v)) {
        const x = s[i];
        if (typeof x === "number") t += x;
      }
    });
    return t;
  },
  COUNTIF: (a) => {
    const f = critFn(scalar(a[1]));
    return flat([a[0]]).filter(f).length;
  },
  AVERAGEIF: (a) => {
    const f = critFn(scalar(a[1]));
    const r = flat([a[0]]);
    const s = a[2] ? flat([a[2]]) : r;
    const vals: number[] = [];
    r.forEach((v, i) => {
      if (f(v) && typeof s[i] === "number") vals.push(s[i] as number);
    });
    if (!vals.length) throw new XlError("#DIV/0!");
    return vals.reduce((x, y) => x + y, 0) / vals.length;
  },
  SUMIFS: (a) => {
    const s = flat([a[0]]);
    const idx = ifs(a, 1, null) as number[];
    return idx.reduce((t, i) => t + (typeof s[i] === "number" ? (s[i] as number) : 0), 0);
  },
  COUNTIFS: (a) => (ifs(a, 0, null) as number[]).length,
  SUMPRODUCT: (a) => {
    const ms = a.map((x) => flat([x]));
    const n = ms[0]?.length ?? 0;
    let t = 0;
    for (let i = 0; i < n; i++) {
      let p = 1;
      for (const m of ms) p *= typeof m[i] === "number" ? (m[i] as number) : 0;
      t += p;
    }
    return t;
  },
  VLOOKUP: (a) => {
    const key = scalar(a[0]);
    const t = mat(a[1]);
    const col = toNum(scalar(a[2]));
    const approx = a[3] == null ? true : toBool(scalar(a[3]));
    if (col < 1 || col > (t[0]?.length ?? 0)) throw new XlError("#REF!");
    if (!approx) {
      for (const row of t) if (lookupEq(row[0], key)) return row[col - 1];
      throw new XlError("#N/A");
    }
    let best: Val[] | null = null;
    for (const row of t) {
      try {
        if (compare(row[0], key) <= 0) best = row;
        else break;
      } catch {
        /* пропуск */
      }
    }
    if (!best) throw new XlError("#N/A");
    return best[col - 1];
  },
  MATCH: (a) => {
    const key = scalar(a[0]);
    const arr = flat([a[1]]);
    const type = a[2] == null ? 1 : toNum(scalar(a[2]));
    if (type === 0) {
      const i = arr.findIndex((v) => lookupEq(v, key));
      if (i < 0) throw new XlError("#N/A");
      return i + 1;
    }
    let best = -1;
    arr.forEach((v, i) => {
      try {
        const c = compare(v, key);
        if (type > 0 ? c <= 0 : c >= 0) best = i;
      } catch {
        /* пропуск */
      }
    });
    if (best < 0) throw new XlError("#N/A");
    return best + 1;
  },
  INDEX: (a) => {
    const m = mat(a[0]);
    const r = a[1] == null ? 1 : toNum(scalar(a[1]));
    const c = a[2] == null ? 1 : toNum(scalar(a[2]));
    const row = m.length === 1 && a[2] == null ? 0 : r - 1;
    const col = m.length === 1 && a[2] == null ? r - 1 : c - 1;
    const v = m[row]?.[col];
    if (v === undefined) throw new XlError("#REF!");
    return v;
  },
};

/* ───────────── Движок вычислений листов ───────────── */
export interface EngineSheet {
  name: string;
  cells: Record<string, { v: string } | undefined>;
}

export function createEngine(sheets: EngineSheet[]) {
  const cache = new Map<string, Val>();
  const visiting = new Set<string>();
  const byName = new Map<string, number>();
  sheets.forEach((s, i) => byName.set(s.name.toLowerCase(), i));
  const dimsCache = new Map<number, { rows: number; cols: number }>();

  const dimsOf = (si: number) => {
    let d = dimsCache.get(si);
    if (!d) {
      let rows = 0;
      let cols = 0;
      for (const k of Object.keys(sheets[si].cells)) {
        if (!sheets[si].cells[k]?.v) continue;
        const [r, c] = k.split(",").map(Number);
        if (r + 1 > rows) rows = r + 1;
        if (c + 1 > cols) cols = c + 1;
      }
      d = { rows, cols };
      dimsCache.set(si, d);
    }
    return d;
  };

  const ctxs: EvalCtx[] = [];
  const ctxFor = (si: number): EvalCtx =>
    (ctxs[si] ??= {
      cell: (sheet, r, c) => {
        const idx = sheet ? byName.get(sheet.toLowerCase()) : si;
        if (idx === undefined) throw new XlError("#REF!");
        return get(idx, r, c);
      },
      dims: (sheet) => {
        const idx = sheet ? byName.get(sheet.toLowerCase()) : si;
        if (idx === undefined) throw new XlError("#REF!");
        return dimsOf(idx);
      },
    });

  function get(si: number, r: number, c: number): Val {
    const key = `${si}:${r},${c}`;
    const hit = cache.get(key);
    if (hit !== undefined) return hit;
    const raw = sheets[si].cells[`${r},${c}`]?.v;
    let v: Val;
    if (raw === undefined || raw === "") v = null;
    else if (raw[0] === "=" && raw.length > 1) {
      if (visiting.has(key)) return new XlError("#CIRC!");
      visiting.add(key);
      try {
        v = evalFormula(raw.slice(1), ctxFor(si));
      } finally {
        visiting.delete(key);
      }
    } else v = literalOf(raw);
    if (v === null && raw !== undefined && raw !== "") v = "";
    cache.set(key, v);
    return v;
  }

  return { get };
}

/* ───────────── Трансформации формул ───────────── */
const REF_G =
  /(?<![A-Za-z0-9_.$А-Яа-яЁё])((?:'[^']+'|[A-Za-z0-9_А-Яа-яЁё]+)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(А-Яа-яЁё])/g;

export interface RefInfo {
  sheet?: string;
  c: number;
  r: number;
  cAbs: boolean;
  rAbs: boolean;
}

export function mapRefs(formula: string, fn: (ref: RefInfo) => { c: number; r: number } | null): string {
  return formula
    .split(/("(?:[^"]|"")*")/)
    .map((part, i) =>
      i % 2
        ? part
        : part.replace(REF_G, (_m, sh: string | undefined, ca: string, col: string, ra: string, row: string) => {
            const res = fn({
              sheet: sh ? sh.slice(0, -1).replace(/^'|'$/g, "") : undefined,
              c: colIndex(col),
              r: parseInt(row, 10) - 1,
              cAbs: !!ca,
              rAbs: !!ra,
            });
            if (!res || res.c < 0 || res.r < 0) return (sh ?? "") + "#REF!";
            return (sh ?? "") + ca + colName(res.c) + ra + (res.r + 1);
          })
    )
    .join("");
}

export function shiftFormula(raw: string, dr: number, dc: number) {
  if (raw[0] !== "=") return raw;
  return mapRefs(raw, (x) => ({ r: x.rAbs ? x.r : x.r + dr, c: x.cAbs ? x.c : x.c + dc }));
}

/** Преобразует формулу в формат Excel (английские имена функций, разделитель-запятая) */
export function toExcelFormula(raw: string): string {
  return raw
    .split(/("(?:[^"]|"")*")/)
    .map((part, i) => {
      if (i % 2) return part;
      return part
        .replace(/;/g, ",")
        .replace(/([A-Za-zА-Яа-яЁё_][A-Za-zА-Яа-яЁё0-9_.]*)\(/g, (_m, n: string) => (ALIAS[n.toUpperCase()] ?? n) + "(")
        .replace(/(?<![A-Za-zА-Яа-яЁё0-9_])ИСТИНА(?![A-Za-zА-Яа-яЁё0-9_(])/g, "TRUE")
        .replace(/(?<![A-Za-zА-Яа-яЁё0-9_])ЛОЖЬ(?![A-Za-zА-Яа-яЁё0-9_(])/g, "FALSE");
    })
    .join("");
}
