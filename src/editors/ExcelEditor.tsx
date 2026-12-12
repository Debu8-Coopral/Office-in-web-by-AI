import { memo, useEffect, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDownAZ,
  ArrowUpAZ,
  BarChart3,
  Bold,
  Download,
  FileSpreadsheet,
  FolderOpen,
  Italic,
  Minus,
  PaintBucket,
  Plus,
  Redo2,
  Type,
  Underline,
  Undo2,
  X,
} from "lucide-react";
import { Btn, ColorPick, PrimaryBtn, Select, Sep, Toast } from "../components/ui";
import { useHistory } from "../lib/history";
import { FErr, colName, formatValue, makeEvaluator, parseInput, parseRef, ref, shiftFormula, type Val } from "../lib/formula";
import { baseName, download, pickFile } from "../lib/util";
import { cn } from "../utils/cn";

interface Style {
  b?: boolean;
  i?: boolean;
  u?: boolean;
  al?: "left" | "center" | "right";
  bg?: string;
  fg?: string;
  fmt?: string;
}
interface Sheet {
  name: string;
  cells: Record<string, string>;
  styles: Record<string, Style>;
  rows: number;
  cols: number;
  colW: Record<number, number>;
}
interface WB {
  sheets: Sheet[];
  active: number;
}
interface Sel {
  ar: number;
  ac: number;
  fr: number;
  fc: number;
}

const ROW_H = 26;
const HEAD_W = 46;
const STORE = "office.excel.v1";

function sampleSheet(): Sheet {
  const cells: Record<string, string> = {
    A1: "Статья расходов",
    B1: "Q1",
    C1: "Q2",
    D1: "Q3",
    E1: "Q4",
    F1: "Итого",
    A2: "Аренда",
    B2: "120000",
    C2: "120000",
    D2: "125000",
    E2: "125000",
    A3: "Зарплата",
    B3: "540000",
    C3: "560000",
    D3: "560000",
    E3: "610000",
    A4: "Маркетинг",
    B4: "80000",
    C4: "95000",
    D4: "70000",
    E4: "130000",
    A5: "Прочее",
    B5: "35000",
    C5: "28000",
    D5: "41000",
    E5: "39000",
    A6: "Всего",
    A8: "Средний расход за квартал",
    B8: "=AVERAGE(F2:F5)",
    A9: "Максимум по статье",
    B9: "=MAX(F2:F5)",
    A10: "Доля маркетинга",
    B10: "=F4/F6",
  };
  const styles: Record<string, Style> = {};
  for (let c = 0; c < 6; c++) styles[ref(0, c)] = { b: true, bg: "#1d6f42", fg: "#ffffff", al: c ? "center" : "left" };
  for (let r = 1; r <= 4; r++) cells["F" + (r + 1)] = `=SUM(B${r + 1}:E${r + 1})`;
  for (const col of "BCDEF") cells[col + "6"] = `=SUM(${col}2:${col}5)`;
  for (const k of ["A6", "B6", "C6", "D6", "E6", "F6"]) styles[k] = { b: true, bg: "#e2efda" };
  for (let r = 1; r <= 5; r++) for (let c = 1; c <= 5; c++) styles[ref(r, c)] = { ...(styles[ref(r, c)] || {}), fmt: "int" };
  styles.B8 = { fmt: "int" };
  styles.B9 = { fmt: "int" };
  styles.B10 = { fmt: "percent" };
  return { name: "Лист1", cells, styles, rows: 100, cols: 26, colW: { 0: 190 } };
}
const emptySheet = (n: number): Sheet => ({ name: "Лист" + n, cells: {}, styles: {}, rows: 100, cols: 26, colW: {} });

function loadInitial(): WB {
  try {
    const s = JSON.parse(localStorage.getItem(STORE) || "null");
    if (s?.sheets?.length) return s;
  } catch {
    /* ignore */
  }
  return { sheets: [sampleSheet()], active: 0 };
}

const FMTS = [
  { value: "", label: "Общий" },
  { value: "num2", label: "Число 0,00" },
  { value: "int", label: "Целое 1 000" },
  { value: "percent", label: "Процент" },
  { value: "money", label: "Валюта ₽" },
  { value: "sci", label: "Научный" },
];
const NUMFMT: Record<string, string> = { num2: "#,##0.00", int: "#,##0", percent: "0.00%", money: '#,##0.00 "₽"' };

const CellView = memo(function CellView({
  text,
  style,
  isNum,
  inRange,
  active,
  r,
  c,
  editing,
  editText,
  onEditChange,
  onEditKey,
  onEditBlur,
}: {
  text: string;
  style?: Style;
  isNum: boolean;
  inRange: boolean;
  active: boolean;
  r: number;
  c: number;
  editing: boolean;
  editText: string;
  onEditChange: (v: string) => void;
  onEditKey: (e: React.KeyboardEvent<HTMLInputElement>) => void;
  onEditBlur: () => void;
}) {
  const st: React.CSSProperties = {
    background: style?.bg,
    color: style?.fg,
    fontWeight: style?.b ? 700 : undefined,
    fontStyle: style?.i ? "italic" : undefined,
    textDecoration: style?.u ? "underline" : undefined,
    textAlign: style?.al || (isNum ? "right" : "left"),
    height: ROW_H,
  };
  if (inRange && !active) st.backgroundImage = "linear-gradient(rgba(37,99,235,.14),rgba(37,99,235,.14))";
  if (active) st.boxShadow = "inset 0 0 0 2px #1d6f42";
  const isErr = text.startsWith("#") && /^#[A-Z/0!?]+$/.test(text);
  return (
    <td data-r={r} data-c={c} style={st} className={cn("px-1.5 text-[13px] overflow-hidden whitespace-nowrap text-ellipsis relative", isErr && "text-red-600")}>
      {editing ? (
        <input
          autoFocus
          value={editText}
          onChange={(e) => onEditChange(e.target.value)}
          onKeyDown={onEditKey}
          onBlur={onEditBlur}
          onFocus={(e) => e.target.setSelectionRange(e.target.value.length, e.target.value.length)}
          className="absolute inset-0 w-full h-full px-1.5 text-[13px] bg-white outline-none shadow-[inset_0_0_0_2px_#1d6f42]"
        />
      ) : (
        text
      )}
    </td>
  );
});

export default function ExcelEditor() {
  const h = useHistory<WB>(loadInitial);
  const wb = h.state;
  const sheet = wb.sheets[wb.active];
  const [sel, setSel] = useState<Sel>({ ar: 0, ac: 0, fr: 0, fc: 0 });
  const [edit, setEditState] = useState<string | null>(null);
  const [editSrc, setEditSrc] = useState<"cell" | "bar">("cell");
  const editRef = useRef<string | null>(null);
  const editSrcRef = useRef<"cell" | "bar">("cell");
  const dragging = useRef(false);
  const box = useRef<HTMLDivElement>(null);
  const [toast, setToast] = useState<string | null>(null);
  const [chart, setChart] = useState<null | "bar" | "line" | "pie">(null);
  const [renaming, setRenaming] = useState<number | null>(null);
  const [fileName, setFileName] = useState("Таблица");

  const setEdit = (v: string | null, src: "cell" | "bar" = "cell") => {
    editRef.current = v;
    editSrcRef.current = src;
    setEditState(v);
    setEditSrc(src);
  };
  const say = (m: string) => {
    setToast(m);
    setTimeout(() => setToast(null), 2200);
  };

  const ev = useMemo(() => makeEvaluator(sheet.cells), [sheet.cells]);

  useEffect(() => {
    const t = setTimeout(() => {
      try {
        localStorage.setItem(STORE, JSON.stringify(wb));
      } catch {
        /* ignore */
      }
    }, 600);
    return () => clearTimeout(t);
  }, [wb]);

  useEffect(() => {
    const up = () => (dragging.current = false);
    window.addEventListener("mouseup", up);
    return () => window.removeEventListener("mouseup", up);
  }, []);

  useEffect(() => {
    box.current?.querySelector(`td[data-r="${sel.fr}"][data-c="${sel.fc}"]`)?.scrollIntoView({ block: "nearest", inline: "nearest" });
  }, [sel.fr, sel.fc]);

  const rg = {
    r1: Math.min(sel.ar, sel.fr),
    r2: Math.max(sel.ar, sel.fr),
    c1: Math.min(sel.ac, sel.fc),
    c2: Math.max(sel.ac, sel.fc),
  };
  const activeKey = ref(sel.ar, sel.ac);

  const upd = (f: (s: Sheet) => Sheet, record = true) =>
    h.set((w) => ({ ...w, sheets: w.sheets.map((s, i) => (i === w.active ? f(s) : s)) }), record);

  const setCells = (entries: [string, string][]) =>
    upd((s) => {
      const cells = { ...s.cells };
      for (const [k, v] of entries) {
        if (v === "") delete cells[k];
        else cells[k] = v;
      }
      return { ...s, cells };
    });

  const patchStyle = (p: (o: Style) => Style) =>
    upd((s) => {
      const styles = { ...s.styles };
      for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) styles[ref(r, c)] = p(styles[ref(r, c)] || {});
      return { ...s, styles };
    });

  const curStyle = sheet.styles[activeKey] || {};

  // ----- editing -----
  const commit = (move: "down" | "right" | "left" | "up" | "none") => {
    const v = editRef.current;
    if (v === null) return;
    setEdit(null);
    const old = sheet.cells[activeKey] ?? "";
    if (v !== old) setCells([[activeKey, v]]);
    if (move !== "none") moveSel(move === "down" ? 1 : move === "up" ? -1 : 0, move === "right" ? 1 : move === "left" ? -1 : 0, false);
    box.current?.focus();
  };
  const cancelEdit = () => {
    setEdit(null);
    box.current?.focus();
  };
  const startEdit = (init?: string) => setEdit(init ?? sheet.cells[activeKey] ?? "", "cell");

  const moveSel = (dr: number, dc: number, extend: boolean) =>
    setSel((s) => {
      const fr = Math.max(0, Math.min(sheet.rows - 1, s.fr + dr));
      const fc = Math.max(0, Math.min(sheet.cols - 1, s.fc + dc));
      return extend ? { ...s, fr, fc } : { ar: fr, ac: fc, fr, fc };
    });

  const onEditKey = (e: React.KeyboardEvent<HTMLInputElement>) => {
    e.stopPropagation();
    if (e.key === "Enter") {
      e.preventDefault();
      commit(e.shiftKey ? "up" : "down");
    } else if (e.key === "Tab") {
      e.preventDefault();
      commit(e.shiftKey ? "left" : "right");
    } else if (e.key === "Escape") cancelEdit();
  };

  const clearRange = () => {
    const entries: [string, string][] = [];
    for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) entries.push([ref(r, c), ""]);
    setCells(entries);
  };

  const rangeTSV = (raw = true) => {
    const rows: string[] = [];
    for (let r = rg.r1; r <= rg.r2; r++) {
      const row: string[] = [];
      for (let c = rg.c1; c <= rg.c2; c++) {
        const k = ref(r, c);
        row.push(raw ? sheet.cells[k] ?? "" : formatValue(ev.value(k), sheet.styles[k]?.fmt));
      }
      rows.push(row.join("\t"));
    }
    return rows.join("\n");
  };

  const onKeyDown = (e: React.KeyboardEvent) => {
    if (editRef.current !== null) return;
    const mod = e.ctrlKey || e.metaKey;
    const k = e.key;
    if (mod) {
      const l = k.toLowerCase();
      if (l === "z") { e.preventDefault(); e.shiftKey ? h.redo() : h.undo(); }
      else if (l === "y") { e.preventDefault(); h.redo(); }
      else if (l === "b") { e.preventDefault(); patchStyle((o) => ({ ...o, b: !curStyle.b })); }
      else if (l === "i") { e.preventDefault(); patchStyle((o) => ({ ...o, i: !curStyle.i })); }
      else if (l === "u") { e.preventDefault(); patchStyle((o) => ({ ...o, u: !curStyle.u })); }
      else if (l === "a") { e.preventDefault(); setSel({ ar: 0, ac: 0, fr: sheet.rows - 1, fc: sheet.cols - 1 }); }
      return;
    }
    if (k === "ArrowDown") { e.preventDefault(); moveSel(1, 0, e.shiftKey); }
    else if (k === "ArrowUp") { e.preventDefault(); moveSel(-1, 0, e.shiftKey); }
    else if (k === "ArrowLeft") { e.preventDefault(); moveSel(0, -1, e.shiftKey); }
    else if (k === "ArrowRight") { e.preventDefault(); moveSel(0, 1, e.shiftKey); }
    else if (k === "Tab") { e.preventDefault(); moveSel(0, e.shiftKey ? -1 : 1, false); }
    else if (k === "PageDown") { e.preventDefault(); moveSel(15, 0, e.shiftKey); }
    else if (k === "PageUp") { e.preventDefault(); moveSel(-15, 0, e.shiftKey); }
    else if (k === "Enter" || k === "F2") { e.preventDefault(); startEdit(); }
    else if (k === "Delete" || k === "Backspace") { e.preventDefault(); clearRange(); }
    else if (k.length === 1) { e.preventDefault(); startEdit(k); }
  };

  const onCopy = (e: React.ClipboardEvent) => {
    if (editRef.current !== null) return;
    e.preventDefault();
    e.clipboardData.setData("text/plain", rangeTSV());
  };
  const onCut = (e: React.ClipboardEvent) => {
    if (editRef.current !== null) return;
    onCopy(e);
    clearRange();
  };
  const onPaste = (e: React.ClipboardEvent) => {
    if (editRef.current !== null) return;
    e.preventDefault();
    const text = e.clipboardData.getData("text/plain").replace(/\r/g, "").replace(/\n$/, "");
    if (!text) return;
    const rows = text.split("\n").map((l) => l.split("\t"));
    const entries: [string, string][] = [];
    rows.forEach((row, i) => row.forEach((v, j) => {
      const r = rg.r1 + i, c = rg.c1 + j;
      if (r < sheet.rows && c < sheet.cols) entries.push([ref(r, c), v]);
    }));
    setCells(entries);
    setSel({ ar: rg.r1, ac: rg.c1, fr: Math.min(sheet.rows - 1, rg.r1 + rows.length - 1), fc: Math.min(sheet.cols - 1, rg.c1 + Math.max(...rows.map((r) => r.length)) - 1) });
  };

  // ----- mouse -----
  const tdOf = (t: EventTarget) => (t as HTMLElement).closest?.("td[data-r]") as HTMLElement | null;
  const onMouseDown = (e: React.MouseEvent) => {
    const td = tdOf(e.target);
    if (!td) return;
    if (editRef.current !== null && (e.target as HTMLElement).tagName === "INPUT") return;
    if (editRef.current !== null) commit("none");
    const r = +td.dataset.r!, c = +td.dataset.c!;
    dragging.current = true;
    setSel((s) => (e.shiftKey ? { ...s, fr: r, fc: c } : { ar: r, ac: c, fr: r, fc: c }));
    setTimeout(() => box.current?.focus(), 0);
  };
  const onMouseOver = (e: React.MouseEvent) => {
    if (!dragging.current) return;
    const td = tdOf(e.target);
    if (!td) return;
    const r = +td.dataset.r!, c = +td.dataset.c!;
    setSel((s) => (s.fr === r && s.fc === c ? s : { ...s, fr: r, fc: c }));
  };
  const onDoubleClick = (e: React.MouseEvent) => {
    if (tdOf(e.target)) startEdit();
  };

  const startResize = (e: React.MouseEvent, c: number) => {
    e.preventDefault();
    e.stopPropagation();
    const x0 = e.clientX;
    const w0 = sheet.colW[c] ?? 100;
    const mv = (ev2: MouseEvent) => upd((s) => ({ ...s, colW: { ...s.colW, [c]: Math.max(30, w0 + ev2.clientX - x0) } }), false);
    const up = () => {
      window.removeEventListener("mousemove", mv);
      window.removeEventListener("mouseup", up);
    };
    window.addEventListener("mousemove", mv);
    window.addEventListener("mouseup", up);
  };

  // ----- structure -----
  const shift = (axis: "r" | "c", at: number, delta: number) =>
    upd((s) => {
      const cells: Record<string, string> = {};
      const styles: Record<string, Style> = {};
      const move = (k: string): string | null => {
        const p = parseRef(k)!;
        let { r, c } = p;
        const v = axis === "r" ? r : c;
        if (v >= at) {
          if (delta < 0 && v < at - delta) return null;
          if (axis === "r") r += delta; else c += delta;
        }
        return ref(r, c);
      };
      for (const k of Object.keys(s.cells)) {
        const nk = move(k);
        if (!nk) continue;
        const raw = s.cells[k];
        cells[nk] = raw[0] === "=" ? "=" + shiftFormula(raw.slice(1), axis, at, delta) : raw;
      }
      for (const k of Object.keys(s.styles)) {
        const nk = move(k);
        if (nk) styles[nk] = s.styles[k];
      }
      // formulas that moved are processed above; refs inside non-moved cells too
      return axis === "r" ? { ...s, cells, styles, rows: s.rows + delta } : { ...s, cells, styles, cols: s.cols + delta };
    });

  const sortSel = (dir: 1 | -1) => {
    const rows: { raw: string[]; key: Val }[] = [];
    for (let r = rg.r1; r <= rg.r2; r++) {
      const raw: string[] = [];
      for (let c = rg.c1; c <= rg.c2; c++) raw.push(sheet.cells[ref(r, c)] ?? "");
      rows.push({ raw, key: ev.value(ref(r, sel.ac)) });
    }
    const rank = (v: Val) => (v === null || v === "" ? 2 : typeof v === "number" ? 0 : 1);
    rows.sort((a, b) => {
      const ra = rank(a.key), rb = rank(b.key);
      if (ra !== rb) return ra - rb;
      if (typeof a.key === "number" && typeof b.key === "number") return dir * (a.key - b.key);
      return dir * String(a.key instanceof FErr ? a.key.code : a.key).localeCompare(String(b.key instanceof FErr ? b.key.code : b.key), "ru");
    });
    const entries: [string, string][] = [];
    rows.forEach((row, i) => row.raw.forEach((v, j) => entries.push([ref(rg.r1 + i, rg.c1 + j), v])));
    setCells(entries);
  };

  // ----- files -----
  const openFile = async () => {
    const [f] = await pickFile(".xlsx,.xls,.csv,.ods,.tsv");
    if (!f) return;
    try {
      const isCsv = /\.(csv|tsv)$/i.test(f.name);
      const book = isCsv ? XLSX.read(await f.text(), { type: "string" }) : XLSX.read(await f.arrayBuffer(), { type: "array" });
      const sheets: Sheet[] = book.SheetNames.map((nm) => {
        const ws = book.Sheets[nm];
        const cells: Record<string, string> = {};
        const styles: Record<string, Style> = {};
        let rows = 100, cols = 26;
        if (ws["!ref"]) {
          const d = XLSX.utils.decode_range(ws["!ref"]);
          rows = Math.max(rows, d.e.r + 21);
          cols = Math.max(cols, d.e.c + 3);
        }
        for (const k of Object.keys(ws)) {
          if (k[0] === "!") continue;
          const cell = ws[k] as XLSX.CellObject;
          let v: string;
          const zf = typeof cell.z === "string" ? cell.z : "";
          if (cell.f) v = "=" + cell.f;
          else if (cell.t === "n") {
            v = zf && /[dmyhs]/i.test(zf) && !/0\.0|#/.test(zf) && cell.w ? cell.w : String(cell.v);
          } else if (cell.t === "b") v = cell.v ? "TRUE" : "FALSE";
          else v = String(cell.v ?? "");
          if (v !== "") cells[k] = v;
          if (cell.t === "n" && zf) {
            const z = zf;
            if (z.includes("%")) styles[k] = { fmt: "percent" };
            else if (/0\.00/.test(z)) styles[k] = { fmt: "num2" };
          }
        }
        const colW: Record<number, number> = {};
        (ws["!cols"] || []).forEach((cw, i) => {
          if (cw?.wpx) colW[i] = cw.wpx;
          else if (cw?.wch) colW[i] = Math.round(cw.wch * 7.5);
        });
        return { name: nm, cells, styles, rows, cols, colW };
      });
      h.reset({ sheets, active: 0 });
      setSel({ ar: 0, ac: 0, fr: 0, fc: 0 });
      setFileName(baseName(f.name));
      say(`Открыт файл «${f.name}»`);
    } catch (e) {
      say("Не удалось открыть файл: " + (e as Error).message);
    }
  };

  const saveXlsx = () => {
    const book = XLSX.utils.book_new();
    wb.sheets.forEach((s) => {
      const evl = makeEvaluator(s.cells);
      const ws: XLSX.WorkSheet = {};
      let maxR = 0, maxC = 0;
      for (const k of Object.keys(s.cells)) {
        const p = parseRef(k);
        if (!p) continue;
        maxR = Math.max(maxR, p.r);
        maxC = Math.max(maxC, p.c);
        const raw = s.cells[k];
        let cell: XLSX.CellObject;
        if (raw[0] === "=") {
          const v = evl.value(k);
          cell = { f: raw.slice(1), t: typeof v === "number" ? "n" : typeof v === "boolean" ? "b" : v instanceof FErr ? "e" : "s", v: v instanceof FErr ? 0 : (v as never) ?? "" };
          if (v instanceof FErr) cell = { f: raw.slice(1), t: "s", v: v.code };
        } else {
          const v = parseInput(raw);
          cell = typeof v === "number" ? { t: "n", v } : typeof v === "boolean" ? { t: "b", v } : { t: "s", v: raw };
        }
        const z = NUMFMT[s.styles[k]?.fmt || ""];
        if (z) cell.z = z;
        ws[k] = cell;
      }
      ws["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxR, c: maxC } });
      ws["!cols"] = Array.from({ length: maxC + 1 }, (_, i) => ({ wpx: s.colW[i] ?? 100 }));
      XLSX.utils.book_append_sheet(book, ws, s.name.slice(0, 31) || "Лист");
    });
    XLSX.writeFile(book, (fileName || "Таблица") + ".xlsx");
    say("Книга сохранена в формате XLSX");
  };

  const saveCsv = () => {
    let maxR = 0, maxC = 0;
    for (const k of Object.keys(sheet.cells)) {
      const p = parseRef(k);
      if (p) { maxR = Math.max(maxR, p.r); maxC = Math.max(maxC, p.c); }
    }
    const lines: string[] = [];
    for (let r = 0; r <= maxR; r++) {
      const row: string[] = [];
      for (let c = 0; c <= maxC; c++) {
        const k = ref(r, c);
        const t = formatValue(ev.value(k), sheet.styles[k]?.fmt);
        row.push(/[";\n,]/.test(t) ? '"' + t.replace(/"/g, '""') + '"' : t);
      }
      lines.push(row.join(";"));
    }
    download("\ufeff" + lines.join("\r\n"), (fileName || "Таблица") + ".csv", "text/csv;charset=utf-8");
  };

  // ----- sheets -----
  const addSheet = () => {
    h.set((w) => ({ sheets: [...w.sheets, emptySheet(w.sheets.length + 1)], active: w.sheets.length }));
    setSel({ ar: 0, ac: 0, fr: 0, fc: 0 });
  };
  const switchSheet = (i: number) => {
    if (editRef.current !== null) commit("none");
    h.set((w) => ({ ...w, active: i }), false);
    setSel({ ar: 0, ac: 0, fr: 0, fc: 0 });
  };
  const delSheet = (i: number) => {
    if (wb.sheets.length < 2 || !confirm(`Удалить лист «${wb.sheets[i].name}»?`)) return;
    h.set((w) => ({ sheets: w.sheets.filter((_, j) => j !== i), active: Math.max(0, Math.min(w.active, w.sheets.length - 2)) }));
  };
  const rename = (i: number, name: string) =>
    h.set((w) => ({ ...w, sheets: w.sheets.map((s, j) => (j === i ? { ...s, name: name || s.name } : s)) }));

  // ----- stats -----
  const stats = useMemo(() => {
    const nums: number[] = [];
    let count = 0;
    for (let r = rg.r1; r <= rg.r2; r++)
      for (let c = rg.c1; c <= rg.c2; c++) {
        const v = ev.value(ref(r, c));
        if (v !== null && v !== "") count++;
        if (typeof v === "number") nums.push(v);
      }
    const sum = nums.reduce((a, b) => a + b, 0);
    return { count, n: nums.length, sum, avg: nums.length ? sum / nums.length : 0 };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [ev, sel]);

  const barText = edit !== null ? edit : sheet.cells[activeKey] ?? "";
  const single = rg.r1 === rg.r2 && rg.c1 === rg.c2;
  const rangeName = single ? activeKey : `${ref(rg.r1, rg.c1)}:${ref(rg.r2, rg.c2)}`;
  const totalW = HEAD_W + Array.from({ length: sheet.cols }, (_, c) => sheet.colW[c] ?? 100).reduce((a, b) => a + b, 0);

  const hRef = useRef({ key: onEditKey, blur: () => editSrcRef.current === "cell" && commit("none"), change: (x: string) => setEdit(x, "cell") });
  hRef.current = { key: onEditKey, blur: () => editSrcRef.current === "cell" && commit("none"), change: (x: string) => setEdit(x, "cell") };
  const stable = useMemo(
    () => ({
      key: (ev2: React.KeyboardEvent<HTMLInputElement>) => hRef.current.key(ev2),
      blur: () => hRef.current.blur(),
      change: (x: string) => hRef.current.change(x),
    }),
    []
  );

  const rowsEls = [];
  for (let r = 0; r < sheet.rows; r++) {
    const tds = [];
    const rowIn = r >= rg.r1 && r <= rg.r2;
    for (let c = 0; c < sheet.cols; c++) {
      const k = ref(r, c);
      const isActive = r === sel.ar && c === sel.ac;
      const editing = isActive && edit !== null && editSrc === "cell";
      const raw = sheet.cells[k];
      const v = isActive && edit !== null && editSrc === "bar" ? parseInput(edit) : raw === undefined ? null : ev.value(k);
      const st = sheet.styles[k];
      tds.push(
        <CellView
          key={c}
          r={r}
          c={c}
          text={raw === undefined && !(isActive && edit !== null && editSrc === "bar") ? "" : formatValue(v as Val, st?.fmt)}
          style={st}
          isNum={typeof v === "number"}
          inRange={rowIn && c >= rg.c1 && c <= rg.c2}
          active={isActive}
          editing={editing}
          editText={editing ? edit! : ""}
          onEditChange={stable.change}
          onEditKey={stable.key}
          onEditBlur={stable.blur}
        />
      );
    }
    rowsEls.push(
      <tr key={r}>
        <th
          onMouseDown={(e) => {
            e.preventDefault();
            if (editRef.current !== null) commit("none");
            setSel({ ar: r, ac: 0, fr: r, fc: sheet.cols - 1 });
            box.current?.focus();
          }}
          className={cn("sticky left-0 z-10 text-[11px] font-normal text-slate-600 border-r border-b border-slate-300 select-none cursor-pointer", rowIn ? "bg-emerald-100 text-emerald-800" : "bg-slate-100")}
          style={{ width: HEAD_W, height: ROW_H }}
        >
          {r + 1}
        </th>
        {tds}
      </tr>
    );
  }

  return (
    <div className="h-full flex flex-col bg-white">
      <div className="bg-white border-b border-slate-200 px-4 py-2 flex flex-wrap items-center gap-2">
        <div className="h-9 w-9 rounded-lg bg-emerald-600 text-white flex items-center justify-center">
          <FileSpreadsheet size={20} />
        </div>
        <input value={fileName} onChange={(e) => setFileName(e.target.value)} className="text-base font-semibold text-slate-800 bg-transparent border border-transparent hover:border-slate-300 focus:border-emerald-400 rounded px-2 h-8 w-56 outline-none" />
        <div className="flex-1" />
        <Btn title="Открыть XLSX / CSV" onClick={openFile}>
          <FolderOpen size={16} /> Открыть
        </Btn>
        <Btn title="Сохранить лист как CSV" onClick={saveCsv}>CSV</Btn>
        <PrimaryBtn color="bg-emerald-600 hover:bg-emerald-700" onClick={saveXlsx}>
          <Download size={16} /> Скачать XLSX
        </PrimaryBtn>
      </div>

      <div className="bg-slate-50 border-b border-slate-200 px-3 py-1.5 flex flex-wrap items-center gap-0.5">
        <Btn title="Отменить (Ctrl+Z)" disabled={!h.canUndo} onClick={h.undo}><Undo2 size={16} /></Btn>
        <Btn title="Повторить (Ctrl+Y)" disabled={!h.canRedo} onClick={h.redo}><Redo2 size={16} /></Btn>
        <Sep />
        <Btn title="Жирный" accent="green" active={curStyle.b} onClick={() => patchStyle((o) => ({ ...o, b: !curStyle.b }))}><Bold size={16} /></Btn>
        <Btn title="Курсив" accent="green" active={curStyle.i} onClick={() => patchStyle((o) => ({ ...o, i: !curStyle.i }))}><Italic size={16} /></Btn>
        <Btn title="Подчёркивание" accent="green" active={curStyle.u} onClick={() => patchStyle((o) => ({ ...o, u: !curStyle.u }))}><Underline size={16} /></Btn>
        <ColorPick title="Цвет заливки" value={curStyle.bg || "#fff2cc"} onChange={(v) => patchStyle((o) => ({ ...o, bg: v }))} icon={<PaintBucket size={15} />} />
        <ColorPick title="Цвет текста" value={curStyle.fg || "#c00000"} onChange={(v) => patchStyle((o) => ({ ...o, fg: v }))} icon={<Type size={15} />} />
        <Btn title="Сбросить форматирование" onClick={() => patchStyle(() => ({}))}><X size={14} /></Btn>
        <Sep />
        <Btn title="По левому краю" accent="green" active={curStyle.al === "left"} onClick={() => patchStyle((o) => ({ ...o, al: "left" }))}><AlignLeft size={16} /></Btn>
        <Btn title="По центру" accent="green" active={curStyle.al === "center"} onClick={() => patchStyle((o) => ({ ...o, al: "center" }))}><AlignCenter size={16} /></Btn>
        <Btn title="По правому краю" accent="green" active={curStyle.al === "right"} onClick={() => patchStyle((o) => ({ ...o, al: "right" }))}><AlignRight size={16} /></Btn>
        <Select title="Формат числа" width="w-32" value={curStyle.fmt || ""} onChange={(v) => patchStyle((o) => ({ ...o, fmt: v }))} options={FMTS} />
        <Sep />
        <Btn title="Вставить строку выше" onClick={() => shift("r", rg.r1, rg.r2 - rg.r1 + 1)}><Plus size={14} />Строка</Btn>
        <Btn title="Удалить выбранные строки" onClick={() => shift("r", rg.r1, -(rg.r2 - rg.r1 + 1))}><Minus size={14} />Строка</Btn>
        <Btn title="Вставить столбец слева" onClick={() => shift("c", rg.c1, rg.c2 - rg.c1 + 1)}><Plus size={14} />Столбец</Btn>
        <Btn title="Удалить выбранные столбцы" onClick={() => shift("c", rg.c1, -(rg.c2 - rg.c1 + 1))}><Minus size={14} />Столбец</Btn>
        <Sep />
        <Btn title="Сортировка А→Я по столбцу активной ячейки" onClick={() => sortSel(1)}><ArrowDownAZ size={16} /></Btn>
        <Btn title="Сортировка Я→А" onClick={() => sortSel(-1)}><ArrowUpAZ size={16} /></Btn>
        <Btn title="Построить диаграмму по выделенному диапазону" onClick={() => (single ? say("Выделите диапазон с данными") : setChart("bar"))}>
          <BarChart3 size={16} /> Диаграмма
        </Btn>
      </div>

      <div className="flex items-center border-b border-slate-200 bg-white h-8 text-sm">
        <div className="w-24 text-center font-medium text-slate-700 border-r border-slate-200 h-full flex items-center justify-center">{rangeName}</div>
        <div className="px-3 italic text-slate-400 font-serif">fx</div>
        <input
          value={barText}
          onFocus={() => editRef.current === null && setEdit(sheet.cells[activeKey] ?? "", "bar")}
          onChange={(e) => setEdit(e.target.value, "bar")}
          onKeyDown={(e) => {
            if (e.key === "Enter") { e.preventDefault(); commit("down"); }
            else if (e.key === "Escape") cancelEdit();
          }}
          onBlur={() => editSrcRef.current === "bar" && commit("none")}
          className="flex-1 h-full px-2 outline-none focus:bg-emerald-50/50"
          placeholder="Введите значение или формулу, например =SUM(A1:A5)"
        />
      </div>

      <div
        ref={box}
        tabIndex={0}
        onKeyDown={onKeyDown}
        onCopy={onCopy}
        onCut={onCut}
        onPaste={onPaste}
        onMouseDown={onMouseDown}
        onMouseOver={onMouseOver}
        onDoubleClick={onDoubleClick}
        className="flex-1 overflow-auto outline-none bg-white select-none"
      >
        <table className="sheet-grid" style={{ width: totalW, tableLayout: "fixed", borderCollapse: "separate", borderSpacing: 0 }}>
          <colgroup>
            <col style={{ width: HEAD_W }} />
            {Array.from({ length: sheet.cols }, (_, c) => (
              <col key={c} style={{ width: sheet.colW[c] ?? 100 }} />
            ))}
          </colgroup>
          <thead>
            <tr>
              <th className="sticky top-0 left-0 z-20 bg-slate-100 border-r border-b border-slate-300" style={{ height: 24 }} />
              {Array.from({ length: sheet.cols }, (_, c) => {
                const on = c >= rg.c1 && c <= rg.c2;
                return (
                  <th
                    key={c}
                    onMouseDown={(e) => {
                      e.preventDefault();
                      if (editRef.current !== null) commit("none");
                      setSel(e.shiftKey ? { ...sel, fc: c } : { ar: 0, ac: c, fr: sheet.rows - 1, fc: c });
                      box.current?.focus();
                    }}
                    className={cn("sticky top-0 z-10 relative text-[11px] font-normal border-r border-b border-slate-300 select-none cursor-pointer", on ? "bg-emerald-100 text-emerald-800" : "bg-slate-100 text-slate-600")}
                    style={{ height: 24 }}
                  >
                    {colName(c)}
                    <span onMouseDown={(e) => startResize(e, c)} className="absolute right-0 top-0 h-full w-1.5 cursor-col-resize hover:bg-emerald-500/60" />
                  </th>
                );
              })}
            </tr>
          </thead>
          <tbody>{rowsEls}</tbody>
        </table>
        <div className="p-2 flex gap-2">
          <Btn onClick={() => upd((s) => ({ ...s, rows: s.rows + 100 }))}><Plus size={14} /> Добавить 100 строк</Btn>
          <Btn onClick={() => upd((s) => ({ ...s, cols: s.cols + 10 }))}><Plus size={14} /> Добавить 10 столбцов</Btn>
        </div>
      </div>

      <div className="border-t border-slate-200 bg-slate-50 flex items-center h-9 text-sm">
        <div className="flex items-center overflow-x-auto flex-1">
          {wb.sheets.map((s, i) => (
            <div
              key={i}
              onClick={() => i !== wb.active && switchSheet(i)}
              onDoubleClick={() => setRenaming(i)}
              className={cn("px-3 h-9 flex items-center gap-1.5 cursor-pointer border-r border-slate-200 shrink-0", i === wb.active ? "bg-white text-emerald-700 font-medium border-t-2 border-t-emerald-600" : "text-slate-600 hover:bg-slate-100")}
            >
              {renaming === i ? (
                <input
                  autoFocus
                  defaultValue={s.name}
                  className="w-24 h-6 border border-emerald-400 rounded px-1 outline-none"
                  onBlur={(e) => { rename(i, e.target.value); setRenaming(null); }}
                  onKeyDown={(e) => e.key === "Enter" && (e.target as HTMLInputElement).blur()}
                />
              ) : (
                s.name
              )}
              {i === wb.active && wb.sheets.length > 1 && (
                <button title="Удалить лист" onClick={(e) => { e.stopPropagation(); delSheet(i); }} className="text-slate-400 hover:text-red-600"><X size={12} /></button>
              )}
            </div>
          ))}
          <button onClick={addSheet} title="Добавить лист" className="h-9 w-9 flex items-center justify-center text-slate-600 hover:bg-slate-200 shrink-0"><Plus size={16} /></button>
        </div>
        <div className="px-4 text-xs text-slate-600 flex gap-4 shrink-0">
          {stats.count > 0 && <span>Значений: {stats.count}</span>}
          {stats.n > 0 && <span>Сумма: <b>{stats.sum.toLocaleString("ru-RU", { maximumFractionDigits: 6 })}</b></span>}
          {stats.n > 1 && <span>Среднее: <b>{stats.avg.toLocaleString("ru-RU", { maximumFractionDigits: 4 })}</b></span>}
        </div>
      </div>

      {chart && <ChartModal kind={chart} setKind={setChart} sheet={sheet} ev={ev} rg={rg} onClose={() => setChart(null)} />}
      <Toast msg={toast} />
    </div>
  );
}

const COLORS = ["#2563eb", "#16a34a", "#f59e0b", "#dc2626", "#7c3aed", "#0891b2", "#db2777", "#65a30d"];

function ChartModal({
  kind,
  setKind,
  sheet,
  ev,
  rg,
  onClose,
}: {
  kind: "bar" | "line" | "pie";
  setKind: (k: "bar" | "line" | "pie") => void;
  sheet: Sheet;
  ev: ReturnType<typeof makeEvaluator>;
  rg: { r1: number; r2: number; c1: number; c2: number };
  onClose: () => void;
}) {
  void sheet;
  const grid: Val[][] = [];
  for (let r = rg.r1; r <= rg.r2; r++) {
    const row: Val[] = [];
    for (let c = rg.c1; c <= rg.c2; c++) row.push(ev.value(ref(r, c)));
    grid.push(row);
  }
  const isNum = (v: Val) => typeof v === "number";
  const headerRow = grid.length > 1 && grid[0].slice(1).some((v) => typeof v === "string") && grid[0].slice(1).every((v) => !isNum(v));
  const hasLabels = grid[0].length > 1 && grid.slice(headerRow ? 1 : 0).every((r) => !isNum(r[0]));
  const body = grid.slice(headerRow ? 1 : 0);
  const firstSeries = hasLabels ? 1 : 0;
  const labels = body.map((r, i) => (hasLabels ? String(r[0] ?? "") : String(i + 1)));
  const series = [];
  for (let c = firstSeries; c < grid[0].length; c++)
    series.push({ name: headerRow ? String(grid[0][c] ?? "") : `Ряд ${c - firstSeries + 1}`, data: body.map((r) => (typeof r[c] === "number" ? (r[c] as number) : 0)) });

  const W = 640, H = 340, L = 56, B = 40, T = 20, Rr = 20;
  const all = series.flatMap((s) => s.data);
  const max = Math.max(1, ...all);
  const min = Math.min(0, ...all);
  const y = (v: number) => T + (H - T - B) * (1 - (v - min) / (max - min || 1));
  const n = labels.length;
  const gw = (W - L - Rr) / Math.max(n, 1);
  const ticks = Array.from({ length: 5 }, (_, i) => min + ((max - min) * i) / 4);
  const total = (series[0]?.data || []).reduce((a, b) => a + Math.max(0, b), 0) || 1;

  return (
    <div className="fixed inset-0 bg-black/40 z-40 flex items-center justify-center p-4" onClick={onClose}>
      <div className="bg-white rounded-xl shadow-2xl p-5 w-[720px] max-w-full fade-in" onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center gap-2 mb-3">
          <h3 className="font-semibold text-slate-800 mr-auto">Диаграмма</h3>
          {(["bar", "line", "pie"] as const).map((k) => (
            <Btn key={k} accent="green" active={kind === k} onClick={() => setKind(k)}>
              {k === "bar" ? "Столбцы" : k === "line" ? "Линии" : "Круговая"}
            </Btn>
          ))}
          <Btn onClick={onClose}><X size={16} /></Btn>
        </div>
        <svg viewBox={`0 0 ${W} ${H}`} className="w-full bg-slate-50 rounded-lg border border-slate-200">
          {kind !== "pie" && (
            <>
              {ticks.map((t, i) => (
                <g key={i}>
                  <line x1={L} x2={W - Rr} y1={y(t)} y2={y(t)} stroke="#e2e8f0" />
                  <text x={L - 6} y={y(t) + 4} fontSize="10" textAnchor="end" fill="#64748b">{Math.round(t * 100) / 100}</text>
                </g>
              ))}
              {labels.map((l, i) => (
                <text key={i} x={L + gw * i + gw / 2} y={H - B + 16} fontSize="10" textAnchor="middle" fill="#64748b">{l.slice(0, 12)}</text>
              ))}
              {kind === "bar" &&
                series.map((s, si) =>
                  s.data.map((v, i) => {
                    const bw = (gw * 0.7) / series.length;
                    return <rect key={si + "-" + i} x={L + gw * i + gw * 0.15 + bw * si} y={Math.min(y(v), y(0))} width={bw} height={Math.abs(y(v) - y(0))} fill={COLORS[si % COLORS.length]} rx="2" />;
                  })
                )}
              {kind === "line" &&
                series.map((s, si) => (
                  <g key={si}>
                    <polyline fill="none" stroke={COLORS[si % COLORS.length]} strokeWidth="2.5" points={s.data.map((v, i) => `${L + gw * i + gw / 2},${y(v)}`).join(" ")} />
                    {s.data.map((v, i) => <circle key={i} cx={L + gw * i + gw / 2} cy={y(v)} r="3.5" fill={COLORS[si % COLORS.length]} />)}
                  </g>
                ))}
            </>
          )}
          {kind === "pie" &&
            (() => {
              let a0 = -Math.PI / 2;
              const cx = 220, cy = H / 2, rad = 130;
              return (
                <g>
                  {(series[0]?.data || []).map((v, i) => {
                    const a1 = a0 + (Math.max(0, v) / total) * Math.PI * 2;
                    const large = a1 - a0 > Math.PI ? 1 : 0;
                    const d = `M${cx},${cy} L${cx + rad * Math.cos(a0)},${cy + rad * Math.sin(a0)} A${rad},${rad} 0 ${large} 1 ${cx + rad * Math.cos(a1)},${cy + rad * Math.sin(a1)} Z`;
                    a0 = a1;
                    return (
                      <g key={i}>
                        <path d={d} fill={COLORS[i % COLORS.length]} stroke="#fff" strokeWidth="2" />
                        <rect x={400} y={40 + i * 22} width="12" height="12" fill={COLORS[i % COLORS.length]} />
                        <text x={418} y={50 + i * 22} fontSize="12" fill="#334155">{labels[i]} — {Math.round((Math.max(0, v) / total) * 100)}%</text>
                      </g>
                    );
                  })}
                </g>
              );
            })()}
        </svg>
        {kind !== "pie" && series.length > 0 && (
          <div className="flex flex-wrap gap-3 mt-3 text-xs text-slate-600">
            {series.map((s, i) => (
              <span key={i} className="flex items-center gap-1.5"><i className="w-3 h-3 rounded-sm inline-block" style={{ background: COLORS[i % COLORS.length] }} />{s.name}</span>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}
