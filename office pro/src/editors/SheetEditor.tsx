import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDownAZ,
  ArrowUpZA,
  Baseline,
  Bold,
  ChartColumn,
  ChevronDown,
  Download,
  FilePlus2,
  FolderOpen,
  Grid3x3,
  Italic,
  PaintBucket,
  Plus,
  Printer,
  Redo2,
  Sigma,
  Trash2,
  Underline,
  Undo2,
  X,
  FileSpreadsheet,
} from "lucide-react";
import { ColorMenu, Dropdown, MenuItem, MenuSep, Select, Sep, TBtn, Toast, useToast } from "@/components/ui";
import { ChartModal, type ChartData } from "@/components/ChartModal";
import { useUndo } from "@/lib/useUndo";
import {
  addr,
  colName,
  createEngine,
  fmtDate,
  fmtGeneral,
  literalOf,
  mapRefs,
  parseAddr,
  shiftFormula,
  toExcelFormula,
  XlError,
  type Val,
} from "@/lib/formula";
import { baseName, clamp, downloadBlob, escapeHtml, lsGet, lsSet, pickFile, printHtml, uid } from "@/lib/files";
import type { Incoming } from "@/App";

/* ───────────── Типы ───────────── */
type Fmt = "gen" | "num" | "int" | "pct" | "cur" | "date" | "text";
interface Style {
  b?: 1;
  i?: 1;
  u?: 1;
  al?: "l" | "c" | "r";
  color?: string;
  bg?: string;
  fmt?: Fmt;
  dec?: number;
  bd?: 1;
}
interface Cell {
  v: string;
  s?: Style;
}
interface Sheet {
  id: string;
  name: string;
  cells: Record<string, Cell>;
  colW: Record<number, number>;
  rows: number;
  cols: number;
}
interface Book {
  sheets: Sheet[];
}
interface Sel {
  ar: number;
  ac: number;
  fr: number;
  fc: number;
}
interface Edit {
  r: number;
  c: number;
  value: string;
  mode: "enter" | "edit";
  from: "cell" | "bar";
}

const ROW_H = 24;
const HEAD_H = 26;
const RH_W = 52;
const DEF_W = 104;
const MAX_ROWS = 10000;
const MAX_COLS = 200;
const LS_KEY = "office.sheet.v1";

const key = (r: number, c: number) => `${r},${c}`;
const colWOf = (s: Sheet, c: number) => s.colW[c] ?? DEF_W;

/* ───────────── Начальные данные ───────────── */
function demoBook(): Book {
  const cells: Record<string, Cell> = {};
  const head: Style = { b: 1, bg: "#dbeafe", al: "c", bd: 1 };
  ["Товар", "Кол-во", "Цена", "Сумма"].forEach((t, c) => (cells[key(0, c)] = { v: t, s: head }));
  const rows: [string, number, number][] = [
    ["Ноутбук", 5, 65000],
    ["Монитор", 12, 18500],
    ["Клавиатура", 30, 2400],
    ["Мышь", 45, 950],
    ["Наушники", 20, 3200],
  ];
  rows.forEach(([n, q, p], i) => {
    const r = i + 1;
    cells[key(r, 0)] = { v: n };
    cells[key(r, 1)] = { v: String(q) };
    cells[key(r, 2)] = { v: String(p), s: { fmt: "cur", dec: 0 } };
    cells[key(r, 3)] = { v: `=B${r + 1}*C${r + 1}`, s: { fmt: "cur", dec: 0 } };
  });
  cells[key(6, 0)] = { v: "Итого", s: { b: 1 } };
  cells[key(6, 1)] = { v: "=SUM(B2:B6)", s: { b: 1 } };
  cells[key(6, 3)] = { v: "=SUM(D2:D6)", s: { b: 1, fmt: "cur", dec: 0, bg: "#fef9c3" } };
  cells[key(8, 0)] = { v: "Подсказка: формулы начинаются с «=», например =СУММ(A1:A5) или =ЕСЛИ(B2>10;\"много\";\"мало\")", s: { color: "#64748b", i: 1 } };
  return { sheets: [{ id: uid(), name: "Лист1", cells, colW: { 0: 140 }, rows: 100, cols: 26 }] };
}
const blankSheet = (name: string): Sheet => ({ id: uid(), name, cells: {}, colW: {}, rows: 100, cols: 26 });

function loadInitial(): { book: Book; title: string } {
  const saved = lsGet<{ book: Book; title: string } | null>(LS_KEY, null);
  if (saved?.book?.sheets?.length) return saved;
  return { book: demoBook(), title: "Таблица" };
}

/* ───────────── Чистые функции ───────────── */
function applyCells(s: Sheet, ch: { r: number; c: number; cell?: Cell }[]): Sheet {
  const cells = { ...s.cells };
  let rows = s.rows;
  let cols = s.cols;
  for (const { r, c, cell } of ch) {
    if (r < 0 || c < 0 || r >= MAX_ROWS || c >= MAX_COLS) continue;
    const k = key(r, c);
    if (!cell || (!cell.v && !cell.s)) delete cells[k];
    else cells[k] = cell;
    if (r + 1 > rows) rows = r + 1;
    if (c + 1 > cols) cols = c + 1;
  }
  return { ...s, cells, rows, cols };
}

const shiftIdx = (i: number, at: number, n: number): number | null =>
  n > 0 ? (i >= at ? i + n : i) : i < at ? i : i < at - n ? null : i + n;

function transformBook(book: Book, si: number, kind: "row" | "col", at: number, n: number): Book {
  const target = book.sheets[si];
  const sheets = book.sheets.map((s, i) => {
    const cells: Record<string, Cell> = {};
    for (const [k, cell] of Object.entries(s.cells)) {
      let [r, c] = k.split(",").map(Number);
      let v = cell.v;
      if (v[0] === "=")
        v = mapRefs(v, (ref) => {
          const rs = ref.sheet ?? s.name;
          if (rs.toLowerCase() !== target.name.toLowerCase()) return { r: ref.r, c: ref.c };
          if (kind === "row") {
            const nr = shiftIdx(ref.r, at, n);
            return nr === null ? null : { r: nr, c: ref.c };
          }
          const nc = shiftIdx(ref.c, at, n);
          return nc === null ? null : { r: ref.r, c: nc };
        });
      if (i === si) {
        if (kind === "row") {
          const nr = shiftIdx(r, at, n);
          if (nr === null) continue;
          r = nr;
        } else {
          const nc = shiftIdx(c, at, n);
          if (nc === null) continue;
          c = nc;
        }
      }
      cells[key(r, c)] = v === cell.v ? cell : { ...cell, v };
    }
    if (i !== si) return { ...s, cells };
    let colW = s.colW;
    if (kind === "col") {
      colW = {};
      for (const [k, w] of Object.entries(s.colW)) {
        const nc = shiftIdx(Number(k), at, n);
        if (nc !== null) colW[nc] = w;
      }
    }
    return {
      ...s,
      cells,
      colW,
      rows: kind === "row" ? clamp(s.rows + n, 20, MAX_ROWS) : s.rows,
      cols: kind === "col" ? clamp(s.cols + n, 5, MAX_COLS) : s.cols,
    };
  });
  return { sheets };
}

function fmtVal(v: Val, st?: Style): string {
  if (v === null) return "";
  if (v instanceof XlError) return v.code;
  if (typeof v === "boolean") return v ? "ИСТИНА" : "ЛОЖЬ";
  if (typeof v === "string") return v;
  const nf = (x: number, d: number) =>
    x.toLocaleString("ru-RU", { minimumFractionDigits: d, maximumFractionDigits: d, useGrouping: true });
  switch (st?.fmt ?? "gen") {
    case "num":
      return nf(v, st?.dec ?? 2);
    case "int":
      return nf(v, 0);
    case "pct":
      return nf(v * 100, st?.dec ?? 0) + "%";
    case "cur":
      return nf(v, st?.dec ?? 2) + " ₽";
    case "date":
      return fmtDate(v);
    case "text":
      return fmtGeneral(v);
    default:
      return st?.dec !== undefined ? nf(v, st.dec) : fmtGeneral(v);
  }
}

const numFmtCode = (st?: Style) => {
  const d = st?.dec;
  switch (st?.fmt) {
    case "num":
      return "#,##0" + ((d ?? 2) > 0 ? "." + "0".repeat(d ?? 2) : "");
    case "int":
      return "#,##0";
    case "pct":
      return "0" + ((d ?? 0) > 0 ? "." + "0".repeat(d ?? 0) : "") + "%";
    case "cur":
      return "#,##0" + ((d ?? 2) > 0 ? "." + "0".repeat(d ?? 2) : "") + ' "₽"';
    case "date":
      return "dd.mm.yyyy";
    case "text":
      return "@";
    default:
      return d !== undefined ? "0" + (d > 0 ? "." + "0".repeat(d) : "") : undefined;
  }
};

/* ───────────── Импорт / экспорт ───────────── */
async function importFile(file: File): Promise<Book> {
  const XLSX: any = await import("xlsx-js-style");
  const ext = file.name.split(".").pop()?.toLowerCase();
  const wb =
    ext === "csv" || ext === "tsv"
      ? XLSX.read(await file.text(), { type: "string" })
      : XLSX.read(await file.arrayBuffer(), { type: "array", cellNF: true, cellStyles: true });
  const sheets: Sheet[] = wb.SheetNames.map((name: string) => {
    const ws = wb.Sheets[name];
    const cells: Record<string, Cell> = {};
    let rows = 100;
    let cols = 26;
    if (ws["!ref"]) {
      const rg = XLSX.utils.decode_range(ws["!ref"]);
      rows = clamp(Math.max(rows, rg.e.r + 21), 1, MAX_ROWS);
      cols = clamp(Math.max(cols, rg.e.c + 2), 1, MAX_COLS);
      for (let R = rg.s.r; R <= Math.min(rg.e.r, MAX_ROWS - 1); R++)
        for (let C = rg.s.c; C <= Math.min(rg.e.c, MAX_COLS - 1); C++) {
          const x = ws[XLSX.utils.encode_cell({ r: R, c: C })];
          if (!x) continue;
          let v = "";
          const st: Style = {};
          if (x.f) v = "=" + x.f;
          else if (x.t === "n") v = String(x.v);
          else if (x.t === "b") v = x.v ? "TRUE" : "FALSE";
          else if (x.t === "e") v = "'" + (x.w ?? "#ERR");
          else if (x.v !== undefined && x.v !== null) {
            const t = String(x.v);
            v = literalOf(t) !== t || t[0] === "=" || t[0] === "'" ? "'" + t : t;
          }
          if (x.t === "n" || x.f) {
            const z: string = x.z ?? "";
            if (/[dmyгд]{1,4}[./-]/i.test(z) || /yy/i.test(z)) st.fmt = "date";
            else if (z.includes("%")) {
              st.fmt = "pct";
              st.dec = (/\.(0+)/.exec(z)?.[1].length ?? 0) as number;
            } else if (/₽|руб|\$|€/.test(z)) {
              st.fmt = "cur";
              st.dec = /\.(0+)/.exec(z)?.[1].length ?? 0;
            } else if (/^[#,0]*0\.0+$/.test(z) || /^0\.0+$/.test(z)) {
              st.fmt = "num";
              st.dec = /\.(0+)/.exec(z)![1].length;
            }
          }
          const sx = x.s;
          if (sx) {
            if (sx.font?.bold) st.b = 1;
            if (sx.font?.italic) st.i = 1;
            if (sx.font?.underline) st.u = 1;
            const fc = sx.font?.color?.rgb;
            if (typeof fc === "string" && /^[0-9a-f]{6}$/i.test(fc.slice(-6))) st.color = "#" + fc.slice(-6);
            const bg = sx.fill?.fgColor?.rgb;
            if (sx.fill?.patternType === "solid" && typeof bg === "string" && /^[0-9a-f]{6}$/i.test(bg.slice(-6))) st.bg = "#" + bg.slice(-6);
            const h = sx.alignment?.horizontal;
            if (h === "center") st.al = "c";
            else if (h === "right") st.al = "r";
            else if (h === "left") st.al = "l";
          }
          if (v || Object.keys(st).length) cells[key(R, C)] = Object.keys(st).length ? { v, s: st } : { v };
        }
    }
    const colW: Record<number, number> = {};
    (ws["!cols"] ?? []).forEach((cw: any, i: number) => {
      if (cw?.wpx) colW[i] = clamp(Math.round(cw.wpx), 30, 600);
      else if (cw?.wch) colW[i] = clamp(Math.round(cw.wch * 7 + 8), 30, 600);
    });
    return { id: uid(), name: name.slice(0, 31), cells, colW, rows, cols };
  });
  if (!sheets.length) sheets.push(blankSheet("Лист1"));
  return { sheets };
}

async function exportXlsx(book: Book, title: string) {
  const XLSX: any = await import("xlsx-js-style");
  const engine = createEngine(book.sheets);
  const wb = XLSX.utils.book_new();
  const hex = (c?: string) => (c && /^#[0-9a-f]{6}$/i.test(c) ? c.slice(1).toUpperCase() : undefined);
  book.sheets.forEach((sh, si) => {
    const ws: any = {};
    let maxR = 0;
    let maxC = 0;
    for (const [k, cell] of Object.entries(sh.cells)) {
      const [r, c] = k.split(",").map(Number);
      const st = cell.s;
      if (!cell.v && !st) continue;
      const out: any = {};
      const val = engine.get(si, r, c);
      if (cell.v[0] === "=" && cell.v.length > 1) {
        out.f = toExcelFormula(cell.v.slice(1));
        if (typeof val === "number") {
          out.t = "n";
          out.v = val;
        } else if (typeof val === "boolean") {
          out.t = "b";
          out.v = val;
        } else {
          out.t = "s";
          out.v = val instanceof XlError ? val.code : String(val ?? "");
        }
      } else if (cell.v === "") {
        out.t = "s";
        out.v = "";
      } else if (typeof val === "number") {
        out.t = "n";
        out.v = val;
      } else if (typeof val === "boolean") {
        out.t = "b";
        out.v = val;
      } else {
        out.t = "s";
        out.v = String(val ?? "");
      }
      if (st) {
        const s: any = {};
        if (st.b || st.i || st.u || st.color)
          s.font = { bold: !!st.b, italic: !!st.i, underline: !!st.u, ...(hex(st.color) ? { color: { rgb: hex(st.color) } } : {}) };
        if (hex(st.bg)) s.fill = { patternType: "solid", fgColor: { rgb: hex(st.bg) } };
        if (st.al) s.alignment = { horizontal: { l: "left", c: "center", r: "right" }[st.al] };
        if (st.bd) {
          const b = { style: "thin", color: { rgb: "000000" } };
          s.border = { top: b, bottom: b, left: b, right: b };
        }
        const nf = numFmtCode(st);
        if (nf) s.numFmt = nf;
        if (Object.keys(s).length) out.s = s;
      }
      ws[XLSX.utils.encode_cell({ r, c })] = out;
      maxR = Math.max(maxR, r);
      maxC = Math.max(maxC, c);
    }
    ws["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxR, c: maxC } });
    ws["!cols"] = Array.from({ length: maxC + 1 }, (_, c) => ({ wpx: colWOf(sh, c) }));
    XLSX.utils.book_append_sheet(wb, ws, sh.name.replace(/[\\/?*[\]:]/g, "_").slice(0, 31) || "Лист");
  });
  const out = XLSX.write(wb, { bookType: "xlsx", type: "array" });
  downloadBlob(
    new Blob([out], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }),
    (title || "Таблица") + ".xlsx"
  );
}

function usedRange(sh: Sheet, engine: ReturnType<typeof createEngine>, si: number) {
  let R = -1;
  let C = -1;
  for (const [k, cell] of Object.entries(sh.cells)) {
    if (!cell.v) continue;
    const [r, c] = k.split(",").map(Number);
    R = Math.max(R, r);
    C = Math.max(C, c);
  }
  void engine;
  void si;
  return { R, C };
}

/* ───────────── Поле ввода в ячейке ───────────── */
function CellInput({
  value,
  onChange,
  onKeyDown,
  align,
}: {
  value: string;
  onChange: (v: string) => void;
  onKeyDown: (e: React.KeyboardEvent<HTMLInputElement>) => void;
  align: string;
}) {
  const ref = useRef<HTMLInputElement>(null);
  useEffect(() => {
    const el = ref.current;
    if (!el) return;
    el.focus();
    el.setSelectionRange(el.value.length, el.value.length);
  }, []);
  return (
    <input
      ref={ref}
      value={value}
      onChange={(e) => onChange(e.target.value)}
      onKeyDown={onKeyDown}
      spellCheck={false}
      className="absolute inset-0 z-10 h-full w-full bg-white px-1 text-[13px] outline-none"
      style={{ textAlign: align as "left", boxShadow: "inset 0 0 0 2px #2563eb" }}
    />
  );
}

/* ───────────── Главный компонент ───────────── */
export default function SheetEditor({ incoming }: { incoming: Incoming | null }) {
  const init = useMemo(loadInitial, []);
  const undo = useUndo<Book>(init.book);
  const book = undo.state;
  const [title, setTitle] = useState(init.title);
  const [si, setSi] = useState(0);
  const [sel, setSel] = useState<Sel>({ ar: 0, ac: 0, fr: 0, fc: 0 });
  const [edit, setEditState] = useState<Edit | null>(null);
  const editRef = useRef<Edit | null>(null);
  const setEdit = (v: Edit | null | ((x: Edit | null) => Edit | null)) => {
    const nv = typeof v === "function" ? v(editRef.current) : v;
    editRef.current = nv;
    setEditState(nv);
  };
  const [scroll, setScroll] = useState({ top: 0, left: 0 });
  const [view, setView] = useState({ w: 900, h: 600 });
  const [nameBox, setNameBox] = useState("A1");
  const [chart, setChart] = useState<ChartData | null>(null);
  const [busy, setBusy] = useState(false);
  const toast = useToast();

  const gridRef = useRef<HTMLDivElement>(null);
  const drag = useRef<null | "cell" | "col" | "row">(null);
  const clip = useRef<{ text: string; rows: (Cell | undefined)[][]; r0: number; c0: number } | null>(null);
  const handled = useRef<number>(-1);

  const sheet = book.sheets[Math.min(si, book.sheets.length - 1)];
  const sIdx = Math.min(si, book.sheets.length - 1);
  const engine = useMemo(() => createEngine(book.sheets), [book]);

  const box = {
    r1: Math.min(sel.ar, sel.fr),
    r2: Math.max(sel.ar, sel.fr),
    c1: Math.min(sel.ac, sel.fc),
    c2: Math.max(sel.ac, sel.fc),
  };
  const activeCell = sheet.cells[key(sel.ar, sel.ac)];

  /* автосохранение */
  useEffect(() => {
    const t = setTimeout(() => lsSet(LS_KEY, { book, title }), 600);
    return () => clearTimeout(t);
  }, [book, title]);

  /* размер области */
  useEffect(() => {
    const el = gridRef.current;
    if (!el) return;
    const ro = new ResizeObserver(() => setView({ w: el.clientWidth, h: el.clientHeight }));
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  useEffect(() => {
    const up = () => (drag.current = null);
    window.addEventListener("mouseup", up);
    return () => window.removeEventListener("mouseup", up);
  }, []);

  /* поле имени */
  useEffect(() => {
    const single = box.r1 === box.r2 && box.c1 === box.c2;
    setNameBox(single ? addr(sel.ar, sel.ac) : `${addr(box.r1, box.c1)}:${addr(box.r2, box.c2)}`);
  }, [sel.ar, sel.ac, sel.fr, sel.fc]); // eslint-disable-line react-hooks/exhaustive-deps

  /* прокрутка к активной ячейке */
  useEffect(() => {
    const el = gridRef.current;
    if (!el || drag.current) return;
    const r = sel.fr;
    const c = sel.fc;
    const vh = el.clientHeight - HEAD_H;
    if (r * ROW_H < el.scrollTop) el.scrollTop = r * ROW_H;
    else if ((r + 1) * ROW_H > el.scrollTop + vh) el.scrollTop = (r + 1) * ROW_H - vh;
    let left = 0;
    for (let i = 0; i < c; i++) left += colWOf(sheet, i);
    const right = left + colWOf(sheet, c);
    const vw = el.clientWidth - RH_W;
    if (left < el.scrollLeft) el.scrollLeft = left;
    else if (right > el.scrollLeft + vw) el.scrollLeft = right - vw;
  }, [sel.fr, sel.fc]); // eslint-disable-line react-hooks/exhaustive-deps

  /* ───── обновление данных ───── */
  const updateSheet = useCallback(
    (fn: (s: Sheet) => Sheet, record = true) =>
      undo.set((b) => ({ sheets: b.sheets.map((s, i) => (i === sIdx ? fn(s) : s)) }), record),
    [undo, sIdx]
  );

  const commit = (r: number, c: number, raw: string) => {
    const old = sheet.cells[key(r, c)];
    let s = old?.s;
    const t = raw.trim();
    if (/^[+-]?\d+([.,]\d+)?%$/.test(t) && !s?.fmt) s = { ...s, fmt: "pct", dec: /[.,](\d+)%$/.exec(t)?.[1].length ?? 0 };
    if (old && old.v === raw && old.s === s) return;
    if (!old && raw === "") return;
    updateSheet((sh) => applyCells(sh, [{ r, c, cell: { v: raw, ...(s ? { s } : {}) } }]));
  };


  const startEdit = (r: number, c: number, initial: string | null, mode: "enter" | "edit", from: "cell" | "bar" = "cell") => {
    setEdit({ r, c, value: initial ?? sheet.cells[key(r, c)]?.v ?? "", mode, from });
  };

  const moveSel = (dr: number, dc: number, extend = false) => {
    const nr = clamp((extend ? sel.fr : sel.ar) + dr, 0, MAX_ROWS - 1);
    const nc = clamp((extend ? sel.fc : sel.ac) + dc, 0, MAX_COLS - 1);
    if (nr >= sheet.rows || nc >= sheet.cols)
      updateSheet((s) => ({ ...s, rows: Math.max(s.rows, Math.min(MAX_ROWS, nr + 30)), cols: Math.max(s.cols, nc + 1) }), false);
    setSel(extend ? { ...sel, fr: nr, fc: nc } : { ar: nr, ac: nc, fr: nr, fc: nc });
  };

  const finishEdit = (save: boolean, move?: [number, number]) => {
    const ed = editRef.current;
    if (!ed) return;
    gridRef.current?.focus();
    if (save) commit(ed.r, ed.c, ed.value);
    setEdit(null);
    if (move) moveSel(move[0], move[1]);
  };

  const has = (r: number, c: number) => !!sheet.cells[key(r, c)]?.v;
  const jump = (dr: number, dc: number, extend: boolean) => {
    let r = extend ? sel.fr : sel.ar;
    let c = extend ? sel.fc : sel.ac;
    const inb = (a: number, b: number) => a >= 0 && b >= 0 && a < sheet.rows && b < sheet.cols;
    if (has(r, c) && inb(r + dr, c + dc) && has(r + dr, c + dc)) {
      while (inb(r + dr, c + dc) && has(r + dr, c + dc)) {
        r += dr;
        c += dc;
      }
    } else {
      r += dr;
      c += dc;
      while (inb(r, c) && !has(r, c) && inb(r + dr, c + dc)) {
        r += dr;
        c += dc;
      }
    }
    r = clamp(r, 0, sheet.rows - 1);
    c = clamp(c, 0, sheet.cols - 1);
    setSel(extend ? { ...sel, fr: r, fc: c } : { ar: r, ac: c, fr: r, fc: c });
  };

  /* ───── применение стилей ───── */
  const applyStyle = (patch: Partial<Style>) => {
    const count = (box.r2 - box.r1 + 1) * (box.c2 - box.c1 + 1);
    if (count > 200000) return toast.show("Слишком большая область");
    updateSheet((sh) => {
      const ch: { r: number; c: number; cell?: Cell }[] = [];
      for (let r = box.r1; r <= box.r2; r++)
        for (let c = box.c1; c <= box.c2; c++) {
          const old = sh.cells[key(r, c)];
          const s: Style = { ...old?.s, ...patch };
          (Object.keys(s) as (keyof Style)[]).forEach((k) => s[k] === undefined && delete s[k]);
          ch.push({ r, c, cell: { v: old?.v ?? "", ...(Object.keys(s).length ? { s } : {}) } });
        }
      return applyCells(sh, ch);
    });
  };
  const toggle = (k: "b" | "i" | "u" | "bd") => applyStyle({ [k]: activeCell?.s?.[k] ? undefined : 1 });

  const clearSel = () => {
    updateSheet((sh) => {
      const ch: { r: number; c: number; cell?: Cell }[] = [];
      for (let r = box.r1; r <= box.r2; r++)
        for (let c = box.c1; c <= box.c2; c++) {
          const old = sh.cells[key(r, c)];
          if (old) ch.push({ r, c, cell: old.s ? { v: "", s: old.s } : undefined });
        }
      return applyCells(sh, ch);
    });
  };

  const fill = (dir: "down" | "right") => {
    updateSheet((sh) => {
      const ch: { r: number; c: number; cell?: Cell }[] = [];
      const single = dir === "down" ? box.r1 === box.r2 : box.c1 === box.c2;
      if (dir === "down") {
        for (let c = box.c1; c <= box.c2; c++) {
          const sr = single ? box.r1 - 1 : box.r1;
          if (sr < 0) continue;
          const src = sh.cells[key(sr, c)];
          for (let r = single ? box.r1 : box.r1 + 1; r <= box.r2; r++)
            ch.push({ r, c, cell: src ? { ...src, v: shiftFormula(src.v, r - sr, 0) } : undefined });
        }
      } else {
        for (let r = box.r1; r <= box.r2; r++) {
          const sc = single ? box.c1 - 1 : box.c1;
          if (sc < 0) continue;
          const src = sh.cells[key(r, sc)];
          for (let c = single ? box.c1 : box.c1 + 1; c <= box.c2; c++)
            ch.push({ r, c, cell: src ? { ...src, v: shiftFormula(src.v, 0, c - sc) } : undefined });
        }
      }
      return applyCells(sh, ch);
    });
  };

  /* ───── буфер обмена ───── */
  const copyText = () => {
    const lines: string[] = [];
    for (let r = box.r1; r <= box.r2; r++) {
      const row: string[] = [];
      for (let c = box.c1; c <= box.c2; c++) row.push(fmtVal(engine.get(sIdx, r, c), sheet.cells[key(r, c)]?.s));
      lines.push(row.join("\t"));
    }
    return lines.join("\n");
  };
  const onCopy = (e: React.ClipboardEvent, cut = false) => {
    if (edit) return;
    e.preventDefault();
    const text = copyText();
    e.clipboardData.setData("text/plain", text);
    const rows: (Cell | undefined)[][] = [];
    for (let r = box.r1; r <= box.r2; r++) {
      const row: (Cell | undefined)[] = [];
      for (let c = box.c1; c <= box.c2; c++) row.push(sheet.cells[key(r, c)]);
      rows.push(row);
    }
    clip.current = { text, rows, r0: box.r1, c0: box.c1 };
    if (cut) clearSel();
    toast.show(cut ? "Вырезано" : "Скопировано");
  };
  const onPaste = (e: React.ClipboardEvent) => {
    if (edit) return;
    e.preventDefault();
    const text = e.clipboardData.getData("text/plain");
    const ch: { r: number; c: number; cell?: Cell }[] = [];
    const ic = clip.current;
    if (ic && ic.text === text.replace(/\r/g, "")) {
      const h = ic.rows.length;
      const w = ic.rows[0]?.length ?? 0;
      const tr = box.r2 - box.r1 + 1;
      const tc = box.c2 - box.c1 + 1;
      const nr = tr > h && tr % h === 0 ? tr : h;
      const nc = tc > w && tc % w === 0 ? tc : w;
      for (let i = 0; i < nr; i++)
        for (let j = 0; j < nc; j++) {
          const src = ic.rows[i % h][j % w];
          const r = box.r1 + i;
          const c = box.c1 + j;
          ch.push({ r, c, cell: src ? { ...src, v: shiftFormula(src.v, r - (ic.r0 + (i % h)), c - (ic.c0 + (j % w))) } : undefined });
        }
      setSel({ ar: box.r1, ac: box.c1, fr: box.r1 + nr - 1, fc: box.c1 + nc - 1 });
    } else {
      const lines = text.replace(/\r/g, "").replace(/\n$/, "").split("\n").map((l) => l.split("\t"));
      if (lines.length === 1 && lines[0].length === 1) {
        for (let r = box.r1; r <= box.r2; r++)
          for (let c = box.c1; c <= box.c2; c++) {
            const old = sheet.cells[key(r, c)];
            ch.push({ r, c, cell: { v: lines[0][0], ...(old?.s ? { s: old.s } : {}) } });
          }
      } else {
        lines.forEach((row, i) =>
          row.forEach((v, j) => {
            const r = sel.ar + i;
            const c = sel.ac + j;
            const old = sheet.cells[key(r, c)];
            const val = v.trim() !== "" && literalOf(v) === v && /^[=']/.test(v) ? "'" + v : v;
            ch.push({ r, c, cell: { v: val, ...(old?.s ? { s: old.s } : {}) } });
          })
        );
        setSel({ ar: sel.ar, ac: sel.ac, fr: sel.ar + lines.length - 1, fc: sel.ac + Math.max(...lines.map((l) => l.length)) - 1 });
      }
    }
    updateSheet((sh) => applyCells(sh, ch));
  };

  /* ───── клавиатура ───── */
  const onGridKey = (e: React.KeyboardEvent) => {
    const ed = editRef.current;
    if (ed) {
      // поле ввода ещё не получило фокус — не теряем быстро набранные символы
      if (ed.from === "cell" && e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
        e.preventDefault();
        setEdit((x) => (x ? { ...x, value: x.value + e.key } : x));
      } else if (e.key === "Enter") {
        e.preventDefault();
        finishEdit(true, [e.shiftKey ? -1 : 1, 0]);
      } else if (e.key === "Tab") {
        e.preventDefault();
        finishEdit(true, [0, e.shiftKey ? -1 : 1]);
      } else if (e.key === "Escape") finishEdit(false);
      return;
    }
    const ctrl = e.ctrlKey || e.metaKey;
    const k = e.key;
    const arrows: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
    if (ctrl) {
      const lk = k.toLowerCase();
      if (arrows[k]) {
        e.preventDefault();
        jump(arrows[k][0], arrows[k][1], e.shiftKey);
        return;
      }
      if (lk === "z" || lk === "я") {
        e.preventDefault();
        e.shiftKey ? undo.redo() : undo.undo();
      } else if (lk === "y" || lk === "н") {
        e.preventDefault();
        undo.redo();
      } else if (lk === "b" || lk === "и") {
        e.preventDefault();
        toggle("b");
      } else if (lk === "i" || lk === "ш") {
        e.preventDefault();
        toggle("i");
      } else if (lk === "u" || lk === "г") {
        e.preventDefault();
        toggle("u");
      } else if (lk === "a" || lk === "ф") {
        e.preventDefault();
        setSel({ ar: 0, ac: 0, fr: sheet.rows - 1, fc: sheet.cols - 1 });
      } else if (lk === "d" || lk === "в") {
        e.preventDefault();
        fill("down");
      } else if (lk === "r" || lk === "к") {
        e.preventDefault();
        fill("right");
      } else if (k === "Home") {
        e.preventDefault();
        setSel({ ar: 0, ac: 0, fr: 0, fc: 0 });
      }
      return;
    }
    if (arrows[k]) {
      e.preventDefault();
      moveSel(arrows[k][0], arrows[k][1], e.shiftKey);
      return;
    }
    switch (k) {
      case "Enter":
        e.preventDefault();
        moveSel(e.shiftKey ? -1 : 1, 0);
        break;
      case "Tab":
        e.preventDefault();
        moveSel(0, e.shiftKey ? -1 : 1);
        break;
      case "F2":
        e.preventDefault();
        startEdit(sel.ar, sel.ac, null, "edit");
        break;
      case "Delete":
      case "Backspace":
        e.preventDefault();
        clearSel();
        break;
      case "PageDown":
        e.preventDefault();
        moveSel(20, 0, e.shiftKey);
        break;
      case "PageUp":
        e.preventDefault();
        moveSel(-20, 0, e.shiftKey);
        break;
      case "Home":
        e.preventDefault();
        setSel({ ar: sel.ar, ac: 0, fr: sel.ar, fc: 0 });
        break;
      default:
        if (k.length === 1 && !e.altKey) {
          e.preventDefault();
          startEdit(sel.ar, sel.ac, k, "enter");
        }
    }
  };

  const onInputKey = (e: React.KeyboardEvent<HTMLInputElement>) => {
    e.stopPropagation();
    if (!edit) return;
    const arrows: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
    if (e.key === "Enter") {
      e.preventDefault();
      finishEdit(true, [e.shiftKey ? -1 : 1, 0]);
    } else if (e.key === "Tab") {
      e.preventDefault();
      finishEdit(true, [0, e.shiftKey ? -1 : 1]);
    } else if (e.key === "Escape") {
      e.preventDefault();
      finishEdit(false);
    } else if (edit.mode === "enter" && arrows[e.key] && !e.shiftKey) {
      e.preventDefault();
      finishEdit(true, arrows[e.key]);
    }
  };

  /* ───── мышь ───── */
  const onTableDown = (e: React.MouseEvent) => {
    if (e.button !== 0) return;
    const t = e.target as HTMLElement;
    if (t.tagName === "INPUT" || t.closest("[data-resize]")) return;
    const cellEl = t.closest("[data-r]") as HTMLElement | null;
    const colEl = t.closest("[data-hc]") as HTMLElement | null;
    const rowEl = t.closest("[data-hr]") as HTMLElement | null;
    const corner = t.closest("[data-corner]");
    if (cellEl) {
      const r = +cellEl.dataset.r!;
      const c = +cellEl.dataset.c!;
      if (edit && edit.value.startsWith("=") && /[=+\-*/^&(,;<>:]$/.test(edit.value)) {
        e.preventDefault();
        setEdit({ ...edit, value: edit.value + addr(r, c) });
        return;
      }
      if (edit) finishEdit(true);
      e.preventDefault();
      gridRef.current?.focus();
      setSel(e.shiftKey ? { ...sel, fr: r, fc: c } : { ar: r, ac: c, fr: r, fc: c });
      drag.current = "cell";
    } else if (colEl) {
      if (edit) finishEdit(true);
      e.preventDefault();
      gridRef.current?.focus();
      const c = +colEl.dataset.hc!;
      setSel(e.shiftKey ? { ...sel, fr: sheet.rows - 1, fc: c } : { ar: 0, ac: c, fr: sheet.rows - 1, fc: c });
      drag.current = "col";
    } else if (rowEl) {
      if (edit) finishEdit(true);
      e.preventDefault();
      gridRef.current?.focus();
      const r = +rowEl.dataset.hr!;
      setSel(e.shiftKey ? { ...sel, fr: r, fc: sheet.cols - 1 } : { ar: r, ac: 0, fr: r, fc: sheet.cols - 1 });
      drag.current = "row";
    } else if (corner) {
      e.preventDefault();
      setSel({ ar: 0, ac: 0, fr: sheet.rows - 1, fc: sheet.cols - 1 });
    }
  };
  const onTableOver = (e: React.MouseEvent) => {
    if (!drag.current) return;
    const t = e.target as HTMLElement;
    if (drag.current === "cell") {
      const el = t.closest("[data-r]") as HTMLElement | null;
      if (el) setSel((s) => ({ ...s, fr: +el.dataset.r!, fc: +el.dataset.c! }));
    } else if (drag.current === "col") {
      const el = t.closest("[data-hc]") as HTMLElement | null;
      if (el) setSel((s) => ({ ...s, fc: +el.dataset.hc! }));
    } else {
      const el = t.closest("[data-hr]") as HTMLElement | null;
      if (el) setSel((s) => ({ ...s, fr: +el.dataset.hr! }));
    }
  };
  const onDbl = (e: React.MouseEvent) => {
    const el = (e.target as HTMLElement).closest("[data-r]") as HTMLElement | null;
    if (el) startEdit(+el.dataset.r!, +el.dataset.c!, null, "edit");
  };

  const startResize = (c: number, e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    const x0 = e.clientX;
    const w0 = colWOf(sheet, c);
    const mv = (ev: MouseEvent) => {
      const w = clamp(w0 + ev.clientX - x0, 30, 700);
      undo.set((b) => ({ sheets: b.sheets.map((s, i) => (i === sIdx ? { ...s, colW: { ...s.colW, [c]: w } } : s)) }), false);
    };
    const up = () => {
      window.removeEventListener("mousemove", mv);
      window.removeEventListener("mouseup", up);
    };
    window.addEventListener("mousemove", mv);
    window.addEventListener("mouseup", up);
  };

  /* ───── структурные операции ───── */
  const structural = (kind: "row" | "col", at: number, n: number) => {
    setEdit(null);
    undo.set((b) => transformBook(b, sIdx, kind, at, n));
    if (n < 0) setSel(kind === "row" ? { ar: at, ac: 0, fr: at, fc: 0 } : { ar: 0, ac: at, fr: 0, fc: at });
  };
  const nRows = box.r2 - box.r1 + 1;
  const nCols = box.c2 - box.c1 + 1;

  const sortBy = (asc: boolean) => {
    const single = box.r1 === box.r2 && box.c1 === box.c2;
    const { R, C } = usedRange(sheet, engine, sIdx);
    const r1 = single ? 0 : box.r1;
    const r2 = single ? R : box.r2;
    const c1 = single ? 0 : box.c1;
    const c2 = single ? C : box.c2;
    const col = sel.ac;
    if (R < 0 || col < c1 || col > c2) return toast.show("Выберите диапазон с данными");
    const idx = Array.from({ length: r2 - r1 + 1 }, (_, i) => r1 + i);
    const rank = (r: number) => {
      const v = engine.get(sIdx, r, col);
      return v === null || v === "" ? 2 : typeof v === "number" ? 0 : 1;
    };
    idx.sort((a, b) => {
      const ra = rank(a);
      const rb = rank(b);
      if (ra === 2 || rb === 2) return ra - rb;
      if (ra !== rb) return ra - rb;
      const va = engine.get(sIdx, a, col);
      const vb = engine.get(sIdx, b, col);
      const cmp = typeof va === "number" ? va - (vb as number) : String(va).localeCompare(String(vb), "ru");
      return asc ? cmp : -cmp;
    });
    updateSheet((sh) => {
      const ch: { r: number; c: number; cell?: Cell }[] = [];
      idx.forEach((oldR, i) => {
        const newR = r1 + i;
        for (let c = c1; c <= c2; c++) {
          const src = sh.cells[key(oldR, c)];
          ch.push({ r: newR, c, cell: src ? { ...src, v: shiftFormula(src.v, newR - oldR, 0) } : undefined });
        }
      });
      return applyCells(sh, ch);
    });
    toast.show("Отсортировано");
  };

  const autoSum = () => {
    const single = box.r1 === box.r2 && box.c1 === box.c2;
    const isNum = (r: number, c: number) => typeof engine.get(sIdx, r, c) === "number";
    const ch: { r: number; c: number; cell?: Cell }[] = [];
    if (single) {
      let r = sel.ar - 1;
      while (r >= 0 && isNum(r, sel.ac)) r--;
      if (r < sel.ar - 1) ch.push({ r: sel.ar, c: sel.ac, cell: { v: `=SUM(${addr(r + 1, sel.ac)}:${addr(sel.ar - 1, sel.ac)})` } });
      else {
        let c = sel.ac - 1;
        while (c >= 0 && isNum(sel.ar, c)) c--;
        if (c < sel.ac - 1) ch.push({ r: sel.ar, c: sel.ac, cell: { v: `=SUM(${addr(sel.ar, c + 1)}:${addr(sel.ar, sel.ac - 1)})` } });
        else return toast.show("Нет чисел для суммирования");
      }
    } else {
      for (let c = box.c1; c <= box.c2; c++)
        ch.push({ r: box.r2 + 1, c, cell: { v: `=SUM(${addr(box.r1, c)}:${addr(box.r2, c)})`, s: { b: 1 } } });
    }
    updateSheet((sh) => applyCells(sh, ch));
  };

  const makeChart = () => {
    const rows: Val[][] = [];
    for (let r = box.r1; r <= box.r2; r++) {
      const row: Val[] = [];
      for (let c = box.c1; c <= box.c2; c++) row.push(engine.get(sIdx, r, c));
      rows.push(row);
    }
    if (rows.length < 1 || (rows.length === 1 && rows[0].length === 1)) return toast.show("Выделите диапазон с данными");
    const w = rows[0].length;
    const firstColText = rows.slice(1).some((r) => typeof r[0] === "string") || (w > 1 && rows.every((r) => typeof r[0] !== "number"));
    const headerRow = rows[0].slice(firstColText ? 1 : 0).some((v) => typeof v === "string");
    const body = headerRow ? rows.slice(1) : rows;
    const startC = firstColText ? 1 : 0;
    const labels = body.map((r, i) => (firstColText ? fmtVal(r[0]) : String(i + 1)));
    const series = [];
    for (let c = startC; c < w; c++)
      series.push({
        name: headerRow ? fmtVal(rows[0][c]) : `Ряд ${c - startC + 1}`,
        values: body.map((r) => (typeof r[c] === "number" ? (r[c] as number) : 0)),
      });
    if (!series.length) return toast.show("В диапазоне нет числовых данных");
    setChart({ labels, series });
  };

  /* ───── файлы ───── */
  const openFile = useCallback(
    async (file: File) => {
      setBusy(true);
      try {
        const b = await importFile(file);
        undo.reset(b);
        setSi(0);
        setSel({ ar: 0, ac: 0, fr: 0, fc: 0 });
        setTitle(baseName(file.name));
        toast.show(`Открыт файл «${file.name}»`);
      } catch (err) {
        console.error(err);
        toast.show("Не удалось открыть файл");
      } finally {
        setBusy(false);
      }
    },
    [undo] // eslint-disable-line react-hooks/exhaustive-deps
  );

  useEffect(() => {
    if (!incoming || incoming.kind !== "excel" || handled.current === incoming.id) return;
    handled.current = incoming.id;
    if (incoming.file) openFile(incoming.file);
    else if (incoming.create) newBook();
  }, [incoming]); // eslint-disable-line react-hooks/exhaustive-deps

  const newBook = () => {
    undo.reset({ sheets: [blankSheet("Лист1")] });
    setSi(0);
    setSel({ ar: 0, ac: 0, fr: 0, fc: 0 });
    setTitle("Новая таблица");
  };

  const exportCsv = () => {
    const { R, C } = usedRange(sheet, engine, sIdx);
    const lines: string[] = [];
    for (let r = 0; r <= R; r++) {
      const row: string[] = [];
      for (let c = 0; c <= C; c++) {
        const t = fmtVal(engine.get(sIdx, r, c), sheet.cells[key(r, c)]?.s);
        row.push(/[;"\n]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t);
      }
      lines.push(row.join(";"));
    }
    downloadBlob(new Blob(["\ufeff" + lines.join("\r\n")], { type: "text/csv;charset=utf-8" }), `${title}.csv`);
  };

  const print = () => {
    const { R, C } = usedRange(sheet, engine, sIdx);
    let h = `<html><head><meta charset="utf-8"><title>${escapeHtml(title)}</title><style>body{font:12px Arial}table{border-collapse:collapse}td{border:1px solid #bbb;padding:3px 6px;white-space:nowrap}</style></head><body><table>`;
    for (let r = 0; r <= R; r++) {
      h += "<tr>";
      for (let c = 0; c <= C; c++) {
        const st = sheet.cells[key(r, c)]?.s;
        const v = engine.get(sIdx, r, c);
        const css = `${st?.b ? "font-weight:bold;" : ""}${st?.i ? "font-style:italic;" : ""}${st?.u ? "text-decoration:underline;" : ""}${st?.color ? `color:${st.color};` : ""}${st?.bg ? `background:${st.bg};` : ""}text-align:${st?.al === "c" ? "center" : st?.al === "r" || (!st?.al && typeof v === "number") ? "right" : "left"}`;
        h += `<td style="${css}">${escapeHtml(fmtVal(v, st))}</td>`;
      }
      h += "</tr>";
    }
    printHtml(h + "</table></body></html>");
  };

  /* ───── листы ───── */
  const addSheet = () => {
    let n = book.sheets.length + 1;
    while (book.sheets.some((s) => s.name === `Лист${n}`)) n++;
    undo.set((b) => ({ sheets: [...b.sheets, blankSheet(`Лист${n}`)] }));
    setSi(book.sheets.length);
    setSel({ ar: 0, ac: 0, fr: 0, fc: 0 });
  };
  const renameSheet = (i: number) => {
    const name = prompt("Название листа:", book.sheets[i].name)?.trim().slice(0, 31);
    if (!name || name === book.sheets[i].name) return;
    if (book.sheets.some((s, j) => j !== i && s.name.toLowerCase() === name.toLowerCase())) return toast.show("Лист с таким именем уже есть");
    const old = book.sheets[i].name;
    undo.set((b) => ({
      sheets: b.sheets.map((s, j) => {
        const cells: Record<string, Cell> = {};
        for (const [k, c] of Object.entries(s.cells))
          cells[k] = c.v[0] === "=" && c.v.includes("!") ? { ...c, v: c.v.replace(new RegExp(`(^|[^A-Za-z0-9_])'?${old.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}'?!`, "g"), (_m, p) => `${p}${/^[A-Za-z0-9_А-Яа-яЁё]+$/.test(name) ? name : `'${name}'`}!`) } : c;
        return j === i ? { ...s, name, cells } : { ...s, cells };
      }),
    }));
  };
  const deleteSheet = (i: number) => {
    if (book.sheets.length < 2) return;
    if (!confirm(`Удалить лист «${book.sheets[i].name}»?`)) return;
    undo.set((b) => ({ sheets: b.sheets.filter((_, j) => j !== i) }));
    setSi(Math.max(0, i - 1));
  };

  /* ───── статистика ───── */
  const stats = useMemo(() => {
    const count = (box.r2 - box.r1 + 1) * (box.c2 - box.c1 + 1);
    if (count < 2 || count > 100000) return null;
    let sum = 0;
    let n = 0;
    let cnt = 0;
    for (let r = box.r1; r <= box.r2; r++)
      for (let c = box.c1; c <= box.c2; c++) {
        const v = engine.get(sIdx, r, c);
        if (v !== null && v !== "") cnt++;
        if (typeof v === "number") {
          sum += v;
          n++;
        }
      }
    return { sum, n, cnt, avg: n ? sum / n : 0 };
  }, [engine, sIdx, box.r1, box.r2, box.c1, box.c2]);

  /* ───── отрисовка ───── */
  const rowStart = Math.max(0, Math.floor(scroll.top / ROW_H) - 4);
  const rowEnd = Math.min(sheet.rows, Math.ceil((scroll.top + view.h) / ROW_H) + 4);
  const colsArr = Array.from({ length: sheet.cols }, (_, i) => i);
  const totalW = RH_W + colsArr.reduce((a, c) => a + colWOf(sheet, c), 0);
  const curStyle = activeCell?.s;
  const barValue = edit ? edit.value : activeCell?.v ?? "";
  const colSel = (c: number) => c >= box.c1 && c <= box.c2;
  const rowSel = (r: number) => r >= box.r1 && r <= box.r2;

  const curDec = () => {
    const m = /,(\d+)/.exec(fmtVal(engine.get(sIdx, sel.ar, sel.ac), curStyle));
    return m ? m[1].length : 0;
  };

  const rowsEls = [];
  for (let r = rowStart; r < rowEnd; r++) {
    rowsEls.push(
      <tr key={r} style={{ height: ROW_H }}>
        <td
          data-hr={r}
          className={`sticky left-0 z-10 cursor-pointer select-none border-b border-r border-slate-300 text-center text-xs ${rowSel(r) ? "bg-blue-100 font-semibold text-blue-700" : "bg-slate-50 text-slate-500"}`}
          style={{ height: ROW_H }}
        >
          {r + 1}
        </td>
        {colsArr.map((c) => {
          const cell = sheet.cells[key(r, c)];
          const st = cell?.s;
          const v = engine.get(sIdx, r, c);
          const isActive = r === sel.ar && c === sel.ac;
          const inRange = rowSel(r) && colSel(c);
          const editing = edit && edit.r === r && edit.c === c;
          const align =
            st?.al === "l" ? "left" : st?.al === "c" ? "center" : st?.al === "r" ? "right" : typeof v === "number" ? "right" : typeof v === "boolean" || v instanceof XlError ? "center" : "left";
          const spill = typeof v === "string" && v !== "" && align === "left" && !editing && !sheet.cells[key(r, c + 1)]?.v;
          let avail = colWOf(sheet, c);
          if (spill) for (let k = c + 1; k < Math.min(sheet.cols, c + 40) && !sheet.cells[key(r, k)]?.v; k++) avail += colWOf(sheet, k);
          const shadow = isActive ? "inset 0 0 0 2px #2563eb" : st?.bd ? "inset 0 0 0 1px #0f172a" : undefined;
          return (
            <td
              key={c}
              data-r={r}
              data-c={c}
              className="relative border-b border-r border-slate-200 px-1 text-[13px] leading-none"
              style={{
                height: ROW_H,
                maxWidth: colWOf(sheet, c),
                textAlign: align as "left",
                fontWeight: st?.b ? 700 : undefined,
                fontStyle: st?.i ? "italic" : undefined,
                textDecoration: st?.u ? "underline" : undefined,
                color: v instanceof XlError ? "#dc2626" : st?.color,
                background: inRange && !isActive ? (st?.bg ? `color-mix(in srgb, ${st.bg} 80%, #3b82f6 20%)` : "rgba(59,130,246,0.12)") : st?.bg,
                boxShadow: shadow,
                whiteSpace: "nowrap",
                overflow: spill ? "visible" : "hidden",
                textOverflow: spill ? "clip" : "ellipsis",
                zIndex: spill ? 1 : undefined,
              }}
            >
              {editing && edit.from === "cell" ? (
                <CellInput value={edit.value} onChange={(val) => setEdit({ ...edit, value: val })} onKeyDown={onInputKey} align={align} />
              ) : editing ? (
                edit.value
              ) : spill ? (
                <div style={{ width: avail - 10, overflow: "hidden" }}>{fmtVal(v, st)}</div>
              ) : (
                fmtVal(v, st)
              )}
            </td>
          );
        })}
      </tr>
    );
  }

  return (
    <div className="flex h-full min-h-0 flex-col bg-white">
      {/* Верхняя панель */}
      <div className="flex flex-wrap items-center gap-x-1 gap-y-1 border-b border-slate-200 bg-slate-50 px-3 py-1.5">
        <FileSpreadsheet size={20} className="mr-1 text-emerald-600" />
        <input
          value={title}
          onChange={(e) => setTitle(e.target.value)}
          className="mr-2 h-8 w-44 rounded-md border border-transparent bg-transparent px-2 text-sm font-medium text-slate-800 outline-none hover:border-slate-300 focus:border-emerald-500 focus:bg-white"
        />
        <Dropdown
          trigger={(_o, t) => (
            <TBtn title="Файл" onClick={t} text="Файл" icon={ChevronDown} className="flex-row-reverse font-medium" />
          )}
        >
          {(close) => (
            <>
              <MenuItem icon={FilePlus2} label="Новая таблица" onClick={() => (close(), confirm("Создать новую таблицу? Несохранённые изменения будут потеряны.") && newBook())} />
              <MenuItem
                icon={FolderOpen}
                label="Открыть (xlsx, xls, csv, ods)…"
                onClick={async () => {
                  close();
                  const [f] = await pickFile(".xlsx,.xls,.csv,.tsv,.ods");
                  if (f) openFile(f);
                }}
              />
              <MenuSep />
              <MenuItem icon={Download} label="Сохранить как .xlsx" onClick={() => (close(), exportXlsx(book, title).then(() => toast.show("Файл сохранён")).catch((e) => (console.error(e), toast.show("Ошибка при сохранении .xlsx"))))} />
              <MenuItem icon={Download} label="Экспорт в .csv" onClick={() => (close(), exportCsv())} />
              <MenuItem icon={Printer} label="Печать" onClick={() => (close(), print())} />
            </>
          )}
        </Dropdown>
        <Sep />
        <TBtn icon={Undo2} title="Отменить (Ctrl+Z)" onClick={undo.undo} disabled={!undo.canUndo} />
        <TBtn icon={Redo2} title="Повторить (Ctrl+Y)" onClick={undo.redo} disabled={!undo.canRedo} />
        <Sep />
        <TBtn icon={Bold} title="Жирный (Ctrl+B)" active={!!curStyle?.b} onClick={() => toggle("b")} />
        <TBtn icon={Italic} title="Курсив (Ctrl+I)" active={!!curStyle?.i} onClick={() => toggle("i")} />
        <TBtn icon={Underline} title="Подчёркнутый (Ctrl+U)" active={!!curStyle?.u} onClick={() => toggle("u")} />
        <ColorMenu icon={Baseline} title="Цвет текста" value={curStyle?.color ?? "#000000"} onChange={(c) => applyStyle({ color: c || undefined })} allowNone />
        <ColorMenu icon={PaintBucket} title="Цвет заливки" value={curStyle?.bg} onChange={(c) => applyStyle({ bg: c || undefined })} allowNone />
        <TBtn icon={Grid3x3} title="Границы" active={!!curStyle?.bd} onClick={() => toggle("bd")} />
        <Sep />
        <TBtn icon={AlignLeft} title="По левому краю" active={curStyle?.al === "l"} onClick={() => applyStyle({ al: curStyle?.al === "l" ? undefined : "l" })} />
        <TBtn icon={AlignCenter} title="По центру" active={curStyle?.al === "c"} onClick={() => applyStyle({ al: curStyle?.al === "c" ? undefined : "c" })} />
        <TBtn icon={AlignRight} title="По правому краю" active={curStyle?.al === "r"} onClick={() => applyStyle({ al: curStyle?.al === "r" ? undefined : "r" })} />
        <Sep />
        <Select
          title="Формат числа"
          value={curStyle?.fmt ?? "gen"}
          onChange={(v) => applyStyle({ fmt: v === "gen" ? undefined : (v as Fmt), dec: undefined })}
          options={[
            { value: "gen", label: "Общий" },
            { value: "num", label: "Числовой" },
            { value: "int", label: "Целый" },
            { value: "pct", label: "Процентный" },
            { value: "cur", label: "Денежный ₽" },
            { value: "date", label: "Дата" },
            { value: "text", label: "Текст" },
          ]}
        />
        <TBtn title="Уменьшить разрядность" text=".0←" onClick={() => applyStyle({ dec: Math.max(0, curDec() - 1) })} />
        <TBtn title="Увеличить разрядность" text=".00→" onClick={() => applyStyle({ dec: Math.min(10, curDec() + 1) })} />
        <Sep />
        <TBtn icon={Sigma} title="Автосумма" onClick={autoSum} />
        <TBtn icon={ArrowDownAZ} title="Сортировка А→Я по активному столбцу" onClick={() => sortBy(true)} />
        <TBtn icon={ArrowUpZA} title="Сортировка Я→А по активному столбцу" onClick={() => sortBy(false)} />
        <TBtn icon={ChartColumn} title="Построить диаграмму" onClick={makeChart} />
        <Dropdown trigger={(_o, t) => <TBtn icon={Plus} title="Вставить / удалить" onClick={t} text="Ячейки" />}>
          {(close) => (
            <>
              <MenuItem icon={Plus} label="Вставить строку выше" onClick={() => (close(), structural("row", box.r1, nRows))} />
              <MenuItem icon={Plus} label="Вставить строку ниже" onClick={() => (close(), structural("row", box.r2 + 1, nRows))} />
              <MenuItem icon={Plus} label="Вставить столбец слева" onClick={() => (close(), structural("col", box.c1, nCols))} />
              <MenuItem icon={Plus} label="Вставить столбец справа" onClick={() => (close(), structural("col", box.c2 + 1, nCols))} />
              <MenuSep />
              <MenuItem icon={Trash2} danger label={`Удалить строк: ${nRows}`} onClick={() => (close(), structural("row", box.r1, -nRows))} />
              <MenuItem icon={Trash2} danger label={`Удалить столбцов: ${nCols}`} onClick={() => (close(), structural("col", box.c1, -nCols))} />
              <MenuSep />
              <MenuItem icon={X} label="Очистить содержимое" hint="Del" onClick={() => (close(), clearSel())} />
            </>
          )}
        </Dropdown>
      </div>

      {/* Строка формул */}
      <div className="flex items-center gap-2 border-b border-slate-200 bg-white px-3 py-1.5">
        <input
          value={nameBox}
          onChange={(e) => setNameBox(e.target.value)}
          onKeyDown={(e) => {
            if (e.key !== "Enter") return;
            const [a, b] = nameBox.split(":");
            const p = parseAddr(a);
            const q = b ? parseAddr(b) : p;
            if (p && q) setSel({ ar: p.r, ac: p.c, fr: q.r, fc: q.c });
            gridRef.current?.focus();
          }}
          className="h-7 w-28 rounded border border-slate-300 px-2 text-center text-[13px] font-medium text-slate-700 outline-none focus:border-emerald-500"
        />
        <span className="select-none text-sm font-semibold italic text-slate-400">fx</span>
        <input
          value={barValue}
          spellCheck={false}
          onFocus={() => !edit && startEdit(sel.ar, sel.ac, null, "edit", "bar")}
          onChange={(e) => (edit ? setEdit({ ...edit, value: e.target.value }) : startEdit(sel.ar, sel.ac, e.target.value, "edit", "bar"))}
          onKeyDown={(e) => {
            if (e.key === "Enter") {
              e.preventDefault();
              finishEdit(true, [1, 0]);
            } else if (e.key === "Escape") finishEdit(false);
          }}
          className="h-7 flex-1 rounded border border-slate-300 px-2 text-[13px] outline-none focus:border-emerald-500"
          placeholder="Введите значение или формулу, например =СУММ(A1:A5)"
        />
        {busy && <span className="text-xs text-slate-500">Загрузка…</span>}
      </div>

      {/* Сетка */}
      <div
        ref={gridRef}
        tabIndex={0}
        onKeyDown={onGridKey}
        onCopy={(e) => onCopy(e)}
        onCut={(e) => onCopy(e, true)}
        onPaste={onPaste}
        onScroll={(e) => setScroll({ top: e.currentTarget.scrollTop, left: e.currentTarget.scrollLeft })}
        className="relative min-h-0 flex-1 overflow-auto bg-white outline-none"
      >
        <table
          onMouseDown={onTableDown}
          onMouseOver={onTableOver}
          onDoubleClick={onDbl}
          style={{ borderCollapse: "separate", borderSpacing: 0, tableLayout: "fixed", width: totalW }}
        >
          <colgroup>
            <col style={{ width: RH_W }} />
            {colsArr.map((c) => (
              <col key={c} style={{ width: colWOf(sheet, c) }} />
            ))}
          </colgroup>
          <thead>
            <tr style={{ height: HEAD_H }}>
              <th data-corner className="sticky left-0 top-0 z-30 cursor-pointer border-b border-r border-slate-300 bg-slate-100" style={{ height: HEAD_H }} />
              {colsArr.map((c) => (
                <th
                  key={c}
                  data-hc={c}
                  className={`sticky top-0 z-20 cursor-pointer select-none border-b border-r border-slate-300 text-xs font-medium ${colSel(c) ? "bg-blue-100 text-blue-700" : "bg-slate-100 text-slate-600"}`}
                  style={{ height: HEAD_H }}
                >
                  {colName(c)}
                  <div data-resize onMouseDown={(e) => startResize(c, e)} className="absolute right-0 top-0 z-10 h-full w-1.5 cursor-col-resize hover:bg-emerald-400/60" />
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {rowStart > 0 && (
              <tr style={{ height: rowStart * ROW_H }}>
                <td colSpan={sheet.cols + 1} />
              </tr>
            )}
            {rowsEls}
            {rowEnd < sheet.rows && (
              <tr style={{ height: (sheet.rows - rowEnd) * ROW_H }}>
                <td colSpan={sheet.cols + 1} />
              </tr>
            )}
          </tbody>
        </table>
      </div>

      {/* Листы и статус */}
      <div className="flex items-center gap-2 border-t border-slate-200 bg-slate-50 px-2 text-xs text-slate-600">
        <div className="flex min-w-0 flex-1 items-center overflow-x-auto">
          {book.sheets.map((s, i) => (
            <div
              key={s.id}
              onClick={() => {
                if (edit) finishEdit(true);
                setSi(i);
                setSel({ ar: 0, ac: 0, fr: 0, fc: 0 });
              }}
              onDoubleClick={() => renameSheet(i)}
              title="Двойной клик — переименовать"
              className={`group flex h-8 shrink-0 cursor-pointer items-center gap-1 border-x border-transparent px-3 text-[13px] ${i === sIdx ? "border-t-2 border-t-emerald-600 bg-white font-semibold text-emerald-700" : "hover:bg-slate-200/70"}`}
            >
              {s.name}
              {i === sIdx && book.sheets.length > 1 && (
                <button
                  onClick={(e) => {
                    e.stopPropagation();
                    deleteSheet(i);
                  }}
                  className="rounded p-0.5 text-slate-400 hover:bg-red-100 hover:text-red-600"
                  title="Удалить лист"
                >
                  <X size={12} />
                </button>
              )}
            </div>
          ))}
          <button onClick={addSheet} title="Добавить лист" className="ml-1 rounded p-1.5 text-slate-500 hover:bg-slate-200">
            <Plus size={16} />
          </button>
        </div>
        {stats && (
          <div className="flex shrink-0 gap-4 pr-2 text-[12px]">
            <span>Количество: <b>{stats.cnt}</b></span>
            {stats.n > 0 && (
              <>
                <span>Сумма: <b>{fmtGeneral(stats.sum)}</b></span>
                <span>Среднее: <b>{fmtGeneral(stats.avg)}</b></span>
              </>
            )}
          </div>
        )}
      </div>
      {chart && <ChartModal data={chart} onClose={() => setChart(null)} />}
      <Toast msg={toast.msg} />
    </div>
  );
}
