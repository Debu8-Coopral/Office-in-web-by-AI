import { memo, useCallback, useEffect, useMemo, useRef, useState } from "react";
import type { PDFDocumentProxy, RenderTask } from "pdfjs-dist";
import type { PDFDocument } from "pdf-lib";
import {
  ArrowDown,
  ArrowUp,
  Baseline,
  Bold,
  ChevronDown,
  Circle,
  Copy,
  Download,
  Eraser,
  FileText,
  FilePlus,
  FilePlus2,
  FolderOpen,
  Highlighter,
  ImagePlus,
  Italic,
  Maximize2,
  Minus,
  MousePointer2,
  MoveUpRight,
  PaintBucket,
  Pencil,
  PenLine,
  Printer,
  Redo2,
  RotateCcw,
  RotateCw,
  Square,
  TextCursorInput,
  Trash2,
  Type,
  Undo2,
  ZoomIn,
  ZoomOut,
} from "lucide-react";
import { Btn, ColorMenu, Dropdown, MenuItem, MenuSep, Modal, Select, Sep, TBtn, Toast, useToast } from "@/components/ui";
import { useUndo } from "@/lib/useUndo";
import { baseName, clamp, downloadBlob, imageFileToDataURL, lsGet, lsSet, pickFile, uid } from "@/lib/files";
import { BASELINE, bakeAnnots, ensureFonts, getPdfjs, LINE_H, loadPdf, PDF_FONT, textBox, type Annot } from "@/lib/pdf";
import type { Incoming } from "@/App";

type Tool = "select" | "edittext" | "text" | "highlight" | "whiteout" | "rect" | "ellipse" | "line" | "arrow" | "pen";
interface PState {
  bytes: Uint8Array | null;
  annots: Annot[];
}
interface PageSize {
  w: number;
  h: number;
}
interface TItem {
  str: string;
  x: number;
  base: number;
  w: number;
  size: number;
}
interface Defaults {
  color: string;
  fill: string;
  width: number;
  size: number;
  bold: boolean;
  italic: boolean;
  hl: string;
}

const GAP = 16;
const A4: [number, number] = [595.28, 841.89];

/* ───────────── Геометрия аннотаций ───────────── */
function bboxOf(a: Annot) {
  switch (a.type) {
    case "text":
      return textBox(a);
    case "line":
    case "arrow":
      return { x: Math.min(a.x1, a.x2), y: Math.min(a.y1, a.y2), w: Math.abs(a.x2 - a.x1), h: Math.abs(a.y2 - a.y1) };
    case "pen": {
      const xs = a.pts.map((p) => p[0]);
      const ys = a.pts.map((p) => p[1]);
      const x = Math.min(...xs);
      const y = Math.min(...ys);
      return { x, y, w: Math.max(...xs) - x, h: Math.max(...ys) - y };
    }
    default:
      return { x: a.x, y: a.y, w: a.w, h: a.h };
  }
}

function translate(a: Annot, dx: number, dy: number): Annot {
  switch (a.type) {
    case "line":
    case "arrow":
      return { ...a, x1: a.x1 + dx, y1: a.y1 + dy, x2: a.x2 + dx, y2: a.y2 + dy };
    case "pen":
      return { ...a, pts: a.pts.map(([x, y]) => [x + dx, y + dy] as [number, number]) };
    default:
      return { ...a, x: a.x + dx, y: a.y + dy };
  }
}

const colorOf = (a: Annot) => (a.type === "text" ? a.color : a.type === "highlight" ? a.fill : a.type === "image" || a.type === "whiteout" ? "" : a.stroke);

/* ───────────── SVG аннотаций ───────────── */
function AnnotSvg({ a, on }: { a: Annot; on: boolean }) {
  const pe = on ? "visiblePainted" : "none";
  switch (a.type) {
    case "rect":
      return <rect data-aid={a.id} pointerEvents={pe} x={a.x} y={a.y} width={a.w} height={a.h} fill={a.fill || "transparent"} stroke={a.sw > 0 ? a.stroke : "none"} strokeWidth={a.sw} />;
    case "ellipse":
      return <ellipse data-aid={a.id} pointerEvents={pe} cx={a.x + a.w / 2} cy={a.y + a.h / 2} rx={a.w / 2} ry={a.h / 2} fill={a.fill || "transparent"} stroke={a.sw > 0 ? a.stroke : "none"} strokeWidth={a.sw} />;
    case "highlight":
      return <rect data-aid={a.id} pointerEvents={pe} x={a.x} y={a.y} width={a.w} height={a.h} fill={a.fill} opacity={0.4} />;
    case "whiteout":
      return <rect data-aid={a.id} pointerEvents={pe} x={a.x} y={a.y} width={a.w} height={a.h} fill="#ffffff" />;
    case "image":
      return <image data-aid={a.id} pointerEvents={pe} href={a.src} x={a.x} y={a.y} width={a.w} height={a.h} preserveAspectRatio="none" />;
    case "line":
    case "arrow": {
      const ang = Math.atan2(a.y2 - a.y1, a.x2 - a.x1);
      const hl = Math.max(10, a.sw * 4.5);
      const h1 = [a.x2 - hl * Math.cos(ang - Math.PI / 6), a.y2 - hl * Math.sin(ang - Math.PI / 6)];
      const h2 = [a.x2 - hl * Math.cos(ang + Math.PI / 6), a.y2 - hl * Math.sin(ang + Math.PI / 6)];
      return (
        <g data-aid={a.id} pointerEvents={pe}>
          <line x1={a.x1} y1={a.y1} x2={a.x2} y2={a.y2} stroke="transparent" strokeWidth={Math.max(a.sw, 12)} />
          <g stroke={a.stroke} strokeWidth={a.sw} strokeLinecap="round" fill="none">
            <line x1={a.x1} y1={a.y1} x2={a.x2} y2={a.y2} />
            {a.type === "arrow" && <polyline points={`${h1[0]},${h1[1]} ${a.x2},${a.y2} ${h2[0]},${h2[1]}`} />}
          </g>
        </g>
      );
    }
    case "pen": {
      const pts = a.pts.map((p) => p.join(",")).join(" ");
      return (
        <g data-aid={a.id} pointerEvents={pe}>
          <polyline points={pts} fill="none" stroke="transparent" strokeWidth={Math.max(a.sw, 12)} strokeLinecap="round" strokeLinejoin="round" />
          {a.pts.length === 1 ? (
            <circle cx={a.pts[0][0]} cy={a.pts[0][1]} r={a.sw / 2} fill={a.stroke} />
          ) : (
            <polyline points={pts} fill="none" stroke={a.stroke} strokeWidth={a.sw} strokeLinecap="round" strokeLinejoin="round" />
          )}
        </g>
      );
    }
    default:
      return null;
  }
}

/* ───────────── Редактор текста ───────────── */
function PdfTextEditor({ a, onCommit }: { a: Extract<Annot, { type: "text" }>; onCommit: (t: string) => void }) {
  const [v, setV] = useState(a.text);
  const ref = useRef<HTMLTextAreaElement>(null);
  useEffect(() => {
    ref.current?.focus();
    ref.current?.select();
  }, []);
  const lines = v.split("\n");
  const b = textBox({ ...a, text: v });
  return (
    <textarea
      ref={ref}
      value={v}
      wrap="off"
      spellCheck={false}
      onChange={(e) => setV(e.target.value)}
      onBlur={() => onCommit(v)}
      onPointerDown={(e) => e.stopPropagation()}
      onKeyDown={(e) => {
        e.stopPropagation();
        if (e.key === "Escape") onCommit(v);
      }}
      style={{
        position: "absolute",
        left: a.x,
        top: a.y,
        width: b.w + a.size * 2,
        height: lines.length * a.size * LINE_H + 2,
        fontSize: a.size,
        lineHeight: LINE_H,
        fontFamily: `${PDF_FONT}, Arial, sans-serif`,
        fontWeight: a.bold ? 700 : 400,
        fontStyle: a.italic ? "italic" : "normal",
        color: a.color,
        whiteSpace: "pre",
        fontKerning: "none",
        background: "rgba(255,255,255,0.85)",
        outline: "1.5px solid #2563eb",
        border: 0,
        padding: 0,
        margin: 0,
        resize: "none",
        overflow: "hidden",
      }}
    />
  );
}

/* ───────────── Страница ───────────── */
interface PageProps {
  doc: PDFDocumentProxy;
  idx: number;
  size: PageSize;
  zoom: number;
  annots: Annot[];
  draft: Annot | null;
  selId: string | null;
  editId: string | null;
  tool: Tool;
  tick: number;
  onDown: (idx: number, e: React.PointerEvent) => void;
  onDbl: (idx: number, e: React.MouseEvent) => void;
  onItem: (idx: number, it: TItem) => void;
  onCommit: (id: string, text: string) => void;
  reg: (idx: number, el: HTMLDivElement | null) => void;
}

const PageView = memo(
  function PageView(p: PageProps) {
    const { doc, idx, size, zoom, annots, draft, selId, editId, tool } = p;
    const box = useRef<HTMLDivElement>(null);
    const canvas = useRef<HTMLCanvasElement>(null);
    const [visible, setVisible] = useState(idx < 2);
    const [items, setItems] = useState<TItem[]>([]);

    useEffect(() => {
      const el = box.current;
      if (!el) return;
      p.reg(idx, el);
      const io = new IntersectionObserver(([e]) => setVisible(e.isIntersecting), { rootMargin: "700px 0px" });
      io.observe(el);
      return () => {
        io.disconnect();
        p.reg(idx, null);
      };
    }, [idx]); // eslint-disable-line react-hooks/exhaustive-deps

    useEffect(() => {
      const c = canvas.current;
      if (!c) return;
      if (!visible) {
        c.width = 1;
        c.height = 1;
        return;
      }
      let task: RenderTask | null = null;
      let dead = false;
      (async () => {
        const page = await doc.getPage(idx + 1);
        const dpr = Math.min(window.devicePixelRatio || 1, 2);
        const vp = page.getViewport({ scale: zoom * dpr });
        if (dead) return;
        c.width = Math.floor(vp.width);
        c.height = Math.floor(vp.height);
        task = page.render({ canvasContext: c.getContext("2d")!, viewport: vp });
        await task.promise;
      })().catch(() => undefined);
      return () => {
        dead = true;
        task?.cancel();
      };
    }, [doc, idx, zoom, visible]);

    useEffect(() => {
      if (tool !== "edittext" || !visible) return;
      let dead = false;
      (async () => {
        const page = await doc.getPage(idx + 1);
        const tc = await page.getTextContent();
        const vp = page.getViewport({ scale: 1 });
        const util = getPdfjs().Util;
        const out: TItem[] = [];
        for (const it of tc.items as unknown as { str?: string; transform: number[]; width: number }[]) {
          if (!it.str || !it.str.trim()) continue;
          const tx = util.transform(vp.transform, it.transform);
          const sz = Math.hypot(tx[2], tx[3]);
          if (sz < 2 || Math.abs(tx[1]) > sz * 0.05) continue;
          out.push({ str: it.str, x: tx[4], base: tx[5], w: it.width, size: sz });
        }
        if (!dead) setItems(out);
      })().catch(() => undefined);
      return () => {
        dead = true;
      };
    }, [doc, idx, tool, visible]);

    const interactive = tool === "select";
    const sel = annots.find((a) => a.id === selId);
    const shapes = annots.filter((a) => a.type !== "text");
    const texts = annots.filter((a): a is Extract<Annot, { type: "text" }> => a.type === "text");
    const hs = 10 / zoom;
    const bw = 1.5 / zoom;

    const handles: [string, number, number, string][] = [];
    if (sel && !editId) {
      const b = bboxOf(sel);
      if (sel.type === "text") handles.push(["se", b.x + b.w, b.y + b.h, "nwse-resize"]);
      else if (sel.type === "line" || sel.type === "arrow") {
        handles.push(["p1", sel.x1, sel.y1, "move"], ["p2", sel.x2, sel.y2, "move"]);
      } else if (sel.type !== "pen") {
        handles.push(["nw", b.x, b.y, "nwse-resize"], ["ne", b.x + b.w, b.y, "nesw-resize"], ["se", b.x + b.w, b.y + b.h, "nwse-resize"], ["sw", b.x, b.y + b.h, "nesw-resize"]);
      }
    }
    const sb = sel ? bboxOf(sel) : null;

    return (
      <div
        ref={box}
        data-page={idx}
        className="relative shrink-0 bg-white shadow-[0_2px_10px_rgba(15,23,42,0.25)]"
        style={{ width: size.w * zoom, height: size.h * zoom }}
      >
        <canvas ref={canvas} className="absolute left-0 top-0" style={{ width: size.w * zoom, height: size.h * zoom }} />
        <div
          onPointerDown={(e) => p.onDown(idx, e)}
          onDoubleClick={(e) => p.onDbl(idx, e)}
          style={{
            position: "absolute",
            left: 0,
            top: 0,
            width: size.w,
            height: size.h,
            transform: `scale(${zoom})`,
            transformOrigin: "0 0",
            cursor: tool === "select" ? "default" : tool === "text" || tool === "edittext" ? "text" : "crosshair",
            touchAction: "none",
          }}
        >
          <svg width={size.w} height={size.h} style={{ position: "absolute", left: 0, top: 0, overflow: "visible", pointerEvents: "none" }}>
            {shapes.map((a) => (
              <AnnotSvg key={a.id} a={a} on={interactive} />
            ))}
            {draft && <AnnotSvg a={draft} on={false} />}
          </svg>
          {texts.map((a) =>
            editId === a.id ? (
              <PdfTextEditor key={a.id} a={a} onCommit={(t) => p.onCommit(a.id, t)} />
            ) : (
              <div
                key={a.id}
                data-aid={a.id}
                style={{
                  position: "absolute",
                  left: a.x,
                  top: a.y,
                  fontSize: a.size,
                  lineHeight: LINE_H,
                  fontFamily: `${PDF_FONT}, Arial, sans-serif`,
                  fontWeight: a.bold ? 700 : 400,
                  fontStyle: a.italic ? "italic" : "normal",
                  color: a.color,
                  whiteSpace: "pre",
                  fontKerning: "none",
                  pointerEvents: interactive ? "auto" : "none",
                  cursor: interactive ? "move" : undefined,
                  minWidth: 6,
                  minHeight: a.size * LINE_H,
                }}
              >
                {a.text}
              </div>
            )
          )}
          {tool === "edittext" &&
            items.map((it, i) => (
              <div
                key={i}
                title="Нажмите, чтобы изменить текст"
                onPointerDown={(e) => e.stopPropagation()}
                onClick={() => p.onItem(idx, it)}
                className="absolute cursor-text rounded-[2px] outline-1 outline-transparent transition hover:bg-blue-400/20 hover:outline-blue-500"
                style={{ left: it.x - 1, top: it.base - it.size * 0.98, width: it.w + 2, height: it.size * 1.28 }}
              />
            ))}
          {sel && sb && !editId && (
            <div
              style={{
                position: "absolute",
                left: sb.x - 2,
                top: sb.y - 2,
                width: sb.w + 4,
                height: sb.h + 4,
                outline: `${bw}px dashed #2563eb`,
                pointerEvents: "none",
              }}
            />
          )}
          {handles.map(([k, x, y, cur]) => (
            <div
              key={k}
              data-h={k}
              style={{
                position: "absolute",
                left: x - hs / 2,
                top: y - hs / 2,
                width: hs,
                height: hs,
                background: "#fff",
                border: `${bw}px solid #2563eb`,
                borderRadius: k.startsWith("p") ? "50%" : 2 / zoom,
                cursor: cur,
              }}
            />
          ))}
        </div>
      </div>
    );
  },
  (a, b) => {
    for (const k of Object.keys(a) as (keyof PageProps)[]) {
      if (k === "annots") continue;
      if (a[k] !== b[k]) return false;
    }
    return a.annots.length === b.annots.length && a.annots.every((x, i) => x === b.annots[i]);
  }
);

/* ───────────── Миниатюра ───────────── */
const Thumb = memo(function Thumb({ doc, idx, size, active, onClick, onDragStart, onDrop }: { doc: PDFDocumentProxy; idx: number; size: PageSize; active: boolean; onClick: () => void; onDragStart: () => void; onDrop: () => void }) {
  const box = useRef<HTMLDivElement>(null);
  const cv = useRef<HTMLCanvasElement>(null);
  const [vis, setVis] = useState(false);
  const [over, setOver] = useState(false);
  const W = 120;
  const H = (size.h / size.w) * W;
  useEffect(() => {
    const el = box.current;
    if (!el) return;
    const io = new IntersectionObserver(([e]) => setVis(e.isIntersecting), { rootMargin: "300px 0px" });
    io.observe(el);
    return () => io.disconnect();
  }, []);
  useEffect(() => {
    const c = cv.current;
    if (!c || !vis) return;
    let task: RenderTask | null = null;
    let dead = false;
    (async () => {
      const page = await doc.getPage(idx + 1);
      const vp = page.getViewport({ scale: (W / size.w) * 1.5 });
      if (dead) return;
      c.width = Math.floor(vp.width);
      c.height = Math.floor(vp.height);
      task = page.render({ canvasContext: c.getContext("2d")!, viewport: vp });
      await task.promise;
    })().catch(() => undefined);
    return () => {
      dead = true;
      task?.cancel();
    };
  }, [doc, idx, vis, size.w]);
  return (
    <div
      ref={box}
      draggable
      onDragStart={onDragStart}
      onDragOver={(e) => (e.preventDefault(), setOver(true))}
      onDragLeave={() => setOver(false)}
      onDrop={() => (setOver(false), onDrop())}
      onClick={onClick}
      className={`mx-auto flex w-[132px] cursor-pointer flex-col items-center gap-1 rounded-lg p-1.5 ${active ? "bg-red-50" : "hover:bg-slate-100"} ${over ? "ring-2 ring-red-400" : ""}`}
    >
      <div className={`overflow-hidden bg-white shadow ring-2 ${active ? "ring-red-500" : "ring-slate-200"}`} style={{ width: W, height: H }}>
        <canvas ref={cv} style={{ width: W, height: H }} />
      </div>
      <span className={`text-[11px] ${active ? "font-bold text-red-600" : "text-slate-500"}`}>{idx + 1}</span>
    </div>
  );
});

/* ───────────── Подпись ───────────── */
function SignatureModal({ onClose, onDone }: { onClose: () => void; onDone: (src: string, w: number, h: number) => void }) {
  const cv = useRef<HTMLCanvasElement>(null);
  const drawing = useRef(false);
  const [color, setColor] = useState("#111827");
  const [empty, setEmpty] = useState(true);
  const saved = useMemo(() => lsGet<{ src: string; w: number; h: number } | null>("office.pdf.sig", null), []);
  const pos = (e: React.PointerEvent) => {
    const r = cv.current!.getBoundingClientRect();
    return { x: ((e.clientX - r.left) / r.width) * 560, y: ((e.clientY - r.top) / r.height) * 220 };
  };
  const down = (e: React.PointerEvent) => {
    const ctx = cv.current!.getContext("2d")!;
    drawing.current = true;
    cv.current!.setPointerCapture(e.pointerId);
    const p = pos(e);
    ctx.strokeStyle = color;
    ctx.lineWidth = 3;
    ctx.lineCap = "round";
    ctx.lineJoin = "round";
    ctx.beginPath();
    ctx.moveTo(p.x, p.y);
    ctx.lineTo(p.x + 0.01, p.y);
    ctx.stroke();
    setEmpty(false);
  };
  const move = (e: React.PointerEvent) => {
    if (!drawing.current) return;
    const ctx = cv.current!.getContext("2d")!;
    const p = pos(e);
    ctx.lineTo(p.x, p.y);
    ctx.stroke();
  };
  const done = () => {
    const c = cv.current!;
    const ctx = c.getContext("2d")!;
    const d = ctx.getImageData(0, 0, c.width, c.height).data;
    let x1 = c.width, y1 = c.height, x2 = 0, y2 = 0;
    for (let y = 0; y < c.height; y++)
      for (let x = 0; x < c.width; x++)
        if (d[(y * c.width + x) * 4 + 3] > 10) {
          x1 = Math.min(x1, x);
          y1 = Math.min(y1, y);
          x2 = Math.max(x2, x);
          y2 = Math.max(y2, y);
        }
    if (x2 <= x1) return;
    const pad = 4;
    const w = x2 - x1 + pad * 2;
    const h = y2 - y1 + pad * 2;
    const out = document.createElement("canvas");
    out.width = w;
    out.height = h;
    out.getContext("2d")!.drawImage(c, x1 - pad, y1 - pad, w, h, 0, 0, w, h);
    const src = out.toDataURL("image/png");
    lsSet("office.pdf.sig", { src, w, h });
    onDone(src, w, h);
  };
  return (
    <Modal title="Нарисуйте подпись" onClose={onClose} width={620}>
      <canvas
        ref={cv}
        width={560}
        height={220}
        onPointerDown={down}
        onPointerMove={move}
        onPointerUp={() => (drawing.current = false)}
        className="w-full cursor-crosshair rounded-lg border-2 border-dashed border-slate-300 bg-slate-50"
        style={{ touchAction: "none" }}
      />
      <div className="mt-3 flex flex-wrap items-center gap-2">
        <span className="text-sm text-slate-500">Цвет:</span>
        {["#111827", "#1d4ed8", "#dc2626"].map((c) => (
          <button key={c} onClick={() => setColor(c)} className={`h-6 w-6 rounded-full border-2 ${color === c ? "border-slate-800" : "border-white ring-1 ring-slate-300"}`} style={{ background: c }} />
        ))}
        <div className="ml-auto flex gap-2">
          {saved && (
            <Btn onClick={() => onDone(saved.src, saved.w, saved.h)}>Сохранённая</Btn>
          )}
          <Btn onClick={() => (cv.current!.getContext("2d")!.clearRect(0, 0, 560, 220), setEmpty(true))}>Очистить</Btn>
          <Btn variant="primary" disabled={empty} onClick={done}>Вставить</Btn>
        </div>
      </div>
    </Modal>
  );
}

/* ───────────── Главный компонент ───────────── */
export default function PdfEditor({ incoming }: { incoming: Incoming | null }) {
  const hist = useUndo<PState>({ bytes: null, annots: [] });
  const st = hist.state;
  const [name, setName] = useState("document");
  const [doc, setDoc] = useState<PDFDocumentProxy | null>(null);
  const [sizes, setSizes] = useState<PageSize[]>([]);
  const [zoom, setZoom] = useState(1);
  const [cur, setCur] = useState(0);
  const [tool, setTool] = useState<Tool>("select");
  const [selId, setSelId] = useState<string | null>(null);
  const [editId, setEditId] = useState<string | null>(null);
  const [draft, setDraft] = useState<Annot | null>(null);
  const [busy, setBusy] = useState(false);
  const [sigOpen, setSigOpen] = useState(false);
  const [tick, setTick] = useState(0);
  const [def, setDef] = useState<Defaults>({ color: "#dc2626", fill: "", width: 3, size: 18, bold: false, italic: false, hl: "#fde047" });
  const toast = useToast();

  const scrollRef = useRef<HTMLDivElement>(null);
  const pageEls = useRef<(HTMLDivElement | null)[]>([]);
  const draftRef = useRef<Annot | null>(null);
  const editNew = useRef(false);
  const fitPending = useRef(false);
  const pendingScroll = useRef<number | null>(null);
  const handled = useRef(-1);
  const dragFrom = useRef(0);

  const sel = st.annots.find((a) => a.id === selId) ?? null;
  const pageCount = sizes.length;
  const curIdx = clamp(cur, 0, Math.max(0, pageCount - 1));

  useEffect(() => {
    ensureFonts().then(() => setTick((t) => t + 1));
  }, []);

  /* загрузка документа */
  useEffect(() => {
    if (!st.bytes) {
      setDoc(null);
      setSizes([]);
      return;
    }
    let dead = false;
    setBusy(true);
    (async () => {
      const d = await loadPdf(st.bytes!);
      const sz: PageSize[] = [];
      for (let i = 1; i <= d.numPages; i++) {
        const p = await d.getPage(i);
        const v = p.getViewport({ scale: 1 });
        sz.push({ w: v.width, h: v.height });
      }
      if (dead) {
        d.destroy();
        return;
      }
      setDoc((prev) => {
        if (prev) setTimeout(() => prev.destroy(), 800);
        return d;
      });
      setSizes(sz);
      setBusy(false);
    })().catch((e) => {
      if (dead) return;
      console.error(e);
      setBusy(false);
      toast.show("Не удалось открыть PDF-файл");
      hist.reset({ bytes: null, annots: [] });
    });
    return () => {
      dead = true;
    };
  }, [st.bytes]); // eslint-disable-line react-hooks/exhaustive-deps

  const tops = useMemo(() => {
    const t: number[] = [];
    let y = GAP;
    for (const s of sizes) {
      t.push(y);
      y += s.h * zoom + GAP;
    }
    return t;
  }, [sizes, zoom]);

  const fitWidth = useCallback(
    (max = 3) => {
      const el = scrollRef.current;
      if (!el || !sizes.length) return;
      setZoom(clamp(Math.round(((el.clientWidth - 64) / sizes[0].w) * 20) / 20, 0.3, max));
    },
    [sizes]
  );

  useEffect(() => {
    if (fitPending.current && sizes.length) {
      fitPending.current = false;
      fitWidth(1.4);
    }
  }, [sizes, fitWidth]);

  useEffect(() => {
    if (pendingScroll.current !== null && tops.length) {
      const i = clamp(pendingScroll.current, 0, tops.length - 1);
      pendingScroll.current = null;
      scrollRef.current?.scrollTo({ top: tops[i] - GAP / 2 });
      setCur(i);
    }
  }, [tops]);

  const onScroll = () => {
    const el = scrollRef.current;
    if (!el || !tops.length) return;
    const y = el.scrollTop + el.clientHeight / 3;
    let i = 0;
    while (i + 1 < tops.length && tops[i + 1] <= y) i++;
    setCur(i);
  };
  const goPage = (i: number) => {
    const j = clamp(i, 0, pageCount - 1);
    setCur(j);
    scrollRef.current?.scrollTo({ top: tops[j] - GAP / 2, behavior: "smooth" });
  };

  /* ───── аннотации ───── */
  const setAnnots = useCallback((fn: (a: Annot[]) => Annot[], record = true) => hist.set((s) => ({ ...s, annots: fn(s.annots) }), record), [hist]);
  const patchAnnot = (id: string, patch: Record<string, unknown>, record = true) =>
    setAnnots((l) => l.map((a) => (a.id === id ? ({ ...a, ...patch } as Annot) : a)), record);

  const pointOn = (e: { clientX: number; clientY: number }, idx: number) => {
    const r = pageEls.current[idx]!.getBoundingClientRect();
    return { x: (e.clientX - r.left) / zoom, y: (e.clientY - r.top) / zoom };
  };

  const startMove = (id: string, idx: number, e: React.PointerEvent) => {
    const a0 = st.annots.find((a) => a.id === id)!;
    const p0 = pointOn(e, idx);
    let first = true;
    const mv = (ev: PointerEvent) => {
      const p = pointOn(ev, idx);
      if (first && Math.abs(p.x - p0.x) + Math.abs(p.y - p0.y) < 3) return;
      setAnnots((l) => l.map((a) => (a.id === id ? translate(a0, p.x - p0.x, p.y - p0.y) : a)), first);
      first = false;
    };
    const up = () => {
      window.removeEventListener("pointermove", mv);
      window.removeEventListener("pointerup", up);
    };
    window.addEventListener("pointermove", mv);
    window.addEventListener("pointerup", up);
  };

  const startResize = (handle: string, idx: number, e: React.PointerEvent) => {
    if (!sel) return;
    const a0 = sel;
    const p0 = pointOn(e, idx);
    let first = true;
    const mv = (ev: PointerEvent) => {
      const p = pointOn(ev, idx);
      const dx = p.x - p0.x;
      const dy = p.y - p0.y;
      let patch: Record<string, unknown> | null = null;
      if (a0.type === "text") {
        const b = textBox(a0);
        patch = { size: clamp(Math.round(((a0.size * Math.max(10, b.w + dx)) / b.w) * 10) / 10, 6, 200) };
      } else if (a0.type === "line" || a0.type === "arrow") {
        patch = handle === "p1" ? { x1: p.x, y1: p.y } : { x2: p.x, y2: p.y };
      } else if (a0.type !== "pen") {
        let x1 = a0.x;
        let y1 = a0.y;
        let x2 = a0.x + a0.w;
        let y2 = a0.y + a0.h;
        if (handle.includes("w")) x1 += dx;
        else x2 += dx;
        if (handle.includes("n")) y1 += dy;
        else y2 += dy;
        let w = Math.max(6, Math.abs(x2 - x1));
        let h = Math.max(6, Math.abs(y2 - y1));
        if (a0.type === "image") {
          const ratio = a0.w / a0.h;
          h = w / ratio;
        }
        const x = handle.includes("w") ? a0.x + a0.w - w : a0.x;
        const y = handle.includes("n") ? a0.y + a0.h - h : a0.y;
        w = Math.round(w);
        h = Math.round(h);
        patch = { x, y, w, h };
      }
      if (patch) {
        patchAnnot(a0.id, patch, first);
        first = false;
      }
    };
    const up = () => {
      window.removeEventListener("pointermove", mv);
      window.removeEventListener("pointerup", up);
    };
    window.addEventListener("pointermove", mv);
    window.addEventListener("pointerup", up);
  };

  const startDraw = (idx: number, p: { x: number; y: number }) => {
    const base = { id: uid(), page: idx };
    let a: Annot;
    switch (tool) {
      case "rect":
      case "ellipse":
        a = { ...base, type: tool, x: p.x, y: p.y, w: 0, h: 0, stroke: def.color, fill: def.fill, sw: def.width };
        break;
      case "highlight":
        a = { ...base, type: "highlight", x: p.x, y: p.y, w: 0, h: 0, fill: def.hl };
        break;
      case "whiteout":
        a = { ...base, type: "whiteout", x: p.x, y: p.y, w: 0, h: 0, fill: "#ffffff" };
        break;
      case "line":
      case "arrow":
        a = { ...base, type: tool, x1: p.x, y1: p.y, x2: p.x, y2: p.y, stroke: def.color, sw: def.width };
        break;
      default:
        a = { ...base, type: "pen", pts: [[p.x, p.y]], stroke: def.color, sw: def.width };
    }
    draftRef.current = a;
    setDraft(a);
    const mv = (ev: PointerEvent) => {
      const q = pointOn(ev, idx);
      const prev = draftRef.current;
      if (!prev) return;
      let n: Annot = prev;
      if (prev.type === "pen") {
        const last = prev.pts[prev.pts.length - 1];
        if (Math.hypot(q.x - last[0], q.y - last[1]) < 1.5) return;
        n = { ...prev, pts: [...prev.pts, [q.x, q.y]] };
      } else if (prev.type === "line" || prev.type === "arrow") {
        let x2 = q.x;
        let y2 = q.y;
        if (ev.shiftKey) {
          const ang = Math.round(Math.atan2(q.y - p.y, q.x - p.x) / (Math.PI / 4)) * (Math.PI / 4);
          const len = Math.hypot(q.x - p.x, q.y - p.y);
          x2 = p.x + len * Math.cos(ang);
          y2 = p.y + len * Math.sin(ang);
        }
        n = { ...prev, x2, y2 };
      } else if ("w" in prev) {
        let w = Math.abs(q.x - p.x);
        let h = Math.abs(q.y - p.y);
        if (ev.shiftKey && (prev.type === "rect" || prev.type === "ellipse")) w = h = Math.max(w, h);
        n = { ...prev, x: q.x < p.x ? p.x - w : p.x, y: q.y < p.y ? p.y - h : p.y, w, h };
      }
      draftRef.current = n;
      setDraft(n);
    };
    const up = () => {
      window.removeEventListener("pointermove", mv);
      window.removeEventListener("pointerup", up);
      const d = draftRef.current;
      draftRef.current = null;
      setDraft(null);
      if (!d) return;
      const ok = d.type === "pen" ? true : d.type === "line" || d.type === "arrow" ? Math.hypot(d.x2 - d.x1, d.y2 - d.y1) > 3 : "w" in d && d.w > 3 && d.h > 3;
      if (!ok) return;
      setAnnots((l) => [...l, d]);
      if (d.type !== "pen" && d.type !== "highlight") {
        setSelId(d.id);
        setTool("select");
      }
    };
    window.addEventListener("pointermove", mv);
    window.addEventListener("pointerup", up);
  };

  const createText = (idx: number, p: { x: number; y: number }) => {
    const a: Annot = { id: uid(), page: idx, type: "text", x: p.x, y: p.y - def.size * 0.6, text: "", size: def.size, color: def.color, bold: def.bold, italic: def.italic };
    setAnnots((l) => [...l, a]);
    setSelId(a.id);
    editNew.current = true;
    setEditId(a.id);
    setTool("select");
  };

  const onDown = (idx: number, e: React.PointerEvent) => {
    if (e.button !== 0) return;
    setCur(idx);
    scrollRef.current?.focus({ preventScroll: true });
    const t = e.target as HTMLElement;
    const p = pointOn(e, idx);
    if (tool === "select") {
      const hnd = t.closest("[data-h]") as HTMLElement | null;
      if (hnd && sel) {
        e.preventDefault();
        return startResize(hnd.dataset.h!, idx, e);
      }
      const node = (t.closest("[data-aid]") ?? (t as unknown as SVGElement).closest?.("[data-aid]")) as HTMLElement | null;
      if (node) {
        e.preventDefault();
        const id = node.getAttribute("data-aid")!;
        setSelId(id);
        startMove(id, idx, e);
      } else setSelId(null);
      return;
    }
    if (tool === "edittext") return;
    e.preventDefault();
    setSelId(null);
    if (tool === "text") createText(idx, p);
    else startDraw(idx, p);
  };

  const onDbl = (_idx: number, e: React.MouseEvent) => {
    const node = (e.target as Element).closest("[data-aid]");
    const a = st.annots.find((x) => x.id === node?.getAttribute("data-aid"));
    if (a?.type === "text") {
      editNew.current = false;
      setSelId(a.id);
      setEditId(a.id);
    }
  };

  const onItem = (idx: number, it: TItem) => {
    const size = Math.round(it.size * 10) / 10;
    const cover: Annot = { id: uid(), page: idx, type: "whiteout", x: it.x - 1.5, y: it.base - size * 0.98, w: it.w + 3, h: size * 1.28, fill: "#ffffff" };
    const text: Annot = { id: uid(), page: idx, type: "text", x: it.x, y: it.base - size * BASELINE, text: it.str, size, color: "#000000" };
    setAnnots((l) => [...l, cover, text]);
    setSelId(text.id);
    editNew.current = true;
    setEditId(text.id);
    setTool("select");
  };

  const commitText = (id: string, text: string) => {
    setEditId((cur) => (cur === id ? null : cur));
    const isNew = editNew.current;
    editNew.current = false;
    if (!text.trim()) {
      setAnnots((l) => l.filter((a) => a.id !== id), !isNew);
      setSelId(null);
    } else patchAnnot(id, { text }, !isNew);
    scrollRef.current?.focus({ preventScroll: true });
  };

  // стабильные коллбэки для memo
  const cbs = useRef({ onDown, onDbl, onItem, commitText });
  cbs.current = { onDown, onDbl, onItem, commitText };
  const sDown = useCallback((i: number, e: React.PointerEvent) => cbs.current.onDown(i, e), []);
  const sDbl = useCallback((i: number, e: React.MouseEvent) => cbs.current.onDbl(i, e), []);
  const sItem = useCallback((i: number, it: TItem) => cbs.current.onItem(i, it), []);
  const sCommit = useCallback((id: string, t: string) => cbs.current.commitText(id, t), []);
  const reg = useCallback((i: number, el: HTMLDivElement | null) => {
    pageEls.current[i] = el;
  }, []);

  const delSel = () => {
    if (!sel) return;
    setAnnots((l) => l.filter((a) => a.id !== sel.id));
    setSelId(null);
  };
  const dupSel = () => {
    if (!sel) return;
    const c = { ...translate(sel, 14, 14), id: uid() } as Annot;
    setAnnots((l) => [...l, c]);
    setSelId(c.id);
  };

  const onKey = (e: React.KeyboardEvent) => {
    if (e.target !== e.currentTarget || editId) return;
    const ctrl = e.ctrlKey || e.metaKey;
    const k = e.key.toLowerCase();
    if (ctrl) {
      if (k === "z" || k === "я") {
        e.preventDefault();
        e.shiftKey ? hist.redo() : hist.undo();
      } else if (k === "y" || k === "н") {
        e.preventDefault();
        hist.redo();
      } else if (k === "d" || k === "в") {
        e.preventDefault();
        dupSel();
      } else if (k === "s" || k === "ы") {
        e.preventDefault();
        save();
      }
      return;
    }
    if (e.key === "Escape") {
      setTool("select");
      setSelId(null);
      return;
    }
    if (!sel) return;
    const d = e.shiftKey ? 10 : 1;
    const mv: Record<string, [number, number]> = { ArrowLeft: [-d, 0], ArrowRight: [d, 0], ArrowUp: [0, -d], ArrowDown: [0, d] };
    if (e.key === "Delete" || e.key === "Backspace") {
      e.preventDefault();
      delSel();
    } else if (mv[e.key]) {
      e.preventDefault();
      setAnnots((l) => l.map((a) => (a.id === sel.id ? translate(a, mv[e.key][0], mv[e.key][1]) : a)));
    } else if (e.key === "Enter" && sel.type === "text") {
      editNew.current = false;
      setEditId(sel.id);
    }
  };

  /* ───── файлы ───── */
  const openFile = useCallback(
    async (file: File) => {
      try {
        const bytes = new Uint8Array(await file.arrayBuffer());
        fitPending.current = true;
        pendingScroll.current = 0;
        hist.reset({ bytes, annots: [] });
        setName(baseName(file.name));
        setCur(0);
        setSelId(null);
        setEditId(null);
        setTool("select");
      } catch {
        toast.show("Не удалось прочитать файл");
      }
    },
    [hist] // eslint-disable-line react-hooks/exhaustive-deps
  );

  const newPdf = useCallback(async () => {
    const L = await import("pdf-lib");
    const pdf = await L.PDFDocument.create();
    pdf.addPage(A4);
    fitPending.current = true;
    hist.reset({ bytes: await pdf.save(), annots: [] });
    setName("Новый документ");
    setCur(0);
    setSelId(null);
  }, [hist]);

  useEffect(() => {
    if (!incoming || incoming.kind !== "pdf" || handled.current === incoming.id) return;
    handled.current = incoming.id;
    if (incoming.file) openFile(incoming.file);
    else if (incoming.create) newPdf();
  }, [incoming, openFile, newPdf]);

  const bake = async () => (st.bytes && doc ? bakeAnnots(st.bytes, st.annots, doc) : null);

  const save = async () => {
    setBusy(true);
    try {
      const out = await bake();
      if (!out) return;
      downloadBlob(new Blob([out as BlobPart], { type: "application/pdf" }), `${name}.pdf`);
      toast.show("PDF сохранён");
    } catch (e) {
      console.error(e);
      toast.show("Ошибка при сохранении PDF");
    } finally {
      setBusy(false);
    }
  };

  const print = async () => {
    const out = await bake();
    if (!out) return;
    const url = URL.createObjectURL(new Blob([out as BlobPart], { type: "application/pdf" }));
    const f = document.createElement("iframe");
    f.style.cssText = "position:fixed;right:0;bottom:0;width:0;height:0;border:0";
    f.src = url;
    f.onload = () => {
      f.contentWindow?.focus();
      f.contentWindow?.print();
      setTimeout(() => (f.remove(), URL.revokeObjectURL(url)), 60000);
    };
    document.body.appendChild(f);
  };

  /* ───── операции со страницами ───── */
  const pageOp = async (fn: (pdf: PDFDocument, L: typeof import("pdf-lib")) => Promise<number | void> | number | void) => {
    if (!st.bytes || !doc) return;
    setBusy(true);
    try {
      const baked = await bakeAnnots(st.bytes, st.annots, doc);
      const L = await import("pdf-lib");
      const pdf = await L.PDFDocument.load(baked, { ignoreEncryption: true });
      const next = await fn(pdf, L);
      const out = await pdf.save();
      pendingScroll.current = typeof next === "number" ? next : curIdx;
      hist.set({ bytes: out, annots: [] });
      setSelId(null);
      setEditId(null);
    } catch (e) {
      console.error(e);
      toast.show("Ошибка операции со страницами");
    } finally {
      setBusy(false);
    }
  };
  const rotate = (d: number) =>
    pageOp((pdf, L) => {
      const p = pdf.getPage(curIdx);
      p.setRotation(L.degrees((p.getRotation().angle + d + 360) % 360));
    });
  const delPage = () => {
    if (pageCount < 2) return toast.show("Нельзя удалить единственную страницу");
    if (!confirm(`Удалить страницу ${curIdx + 1}?`)) return;
    pageOp((pdf) => {
      pdf.removePage(curIdx);
      return Math.min(curIdx, pdf.getPageCount() - 1);
    });
  };
  const blankPage = () =>
    pageOp((pdf) => {
      const s = pdf.getPage(curIdx).getSize();
      pdf.insertPage(curIdx + 1, [s.width, s.height]);
      return curIdx + 1;
    });
  const dupPage = () =>
    pageOp(async (pdf) => {
      const [c] = await pdf.copyPages(pdf, [curIdx]);
      pdf.insertPage(curIdx + 1, c);
      return curIdx + 1;
    });
  const movePage = (from: number, to: number) => {
    if (from === to || to < 0 || to >= pageCount) return;
    pageOp(async (pdf) => {
      const [c] = await pdf.copyPages(pdf, [from]);
      pdf.insertPage(to > from ? to + 1 : to, c);
      pdf.removePage(to > from ? from : from + 1);
      return to;
    });
  };
  const mergePdf = async () => {
    const [f] = await pickFile(".pdf");
    if (!f) return;
    const bytes = new Uint8Array(await f.arrayBuffer());
    if (!st.bytes) return openFile(f);
    await pageOp(async (pdf, L) => {
      const other = await L.PDFDocument.load(bytes, { ignoreEncryption: true });
      const pages = await pdf.copyPages(other, other.getPageIndices());
      const first = pdf.getPageCount();
      pages.forEach((p) => pdf.addPage(p));
      return first;
    });
    toast.show("Страницы добавлены");
  };
  const imageAsPage = async () => {
    const [f] = await pickFile("image/*");
    if (!f) return;
    const img = await imageFileToDataURL(f, 3000);
    const bin = new Uint8Array(await (await fetch(img.src)).arrayBuffer());
    const addImg = async (pdf: PDFDocument) => {
      const k = Math.min(1, 842 / Math.max(img.w, img.h));
      const w = img.w * k;
      const h = img.h * k;
      const e = img.src.startsWith("data:image/jpeg") ? await pdf.embedJpg(bin) : await pdf.embedPng(bin);
      const pg = pdf.addPage([w, h]);
      pg.drawImage(e, { x: 0, y: 0, width: w, height: h });
    };
    if (!st.bytes) {
      const L = await import("pdf-lib");
      const pdf = await L.PDFDocument.create();
      await addImg(pdf);
      fitPending.current = true;
      hist.reset({ bytes: await pdf.save(), annots: [] });
      setName(baseName(f.name));
      return;
    }
    await pageOp(async (pdf) => {
      await addImg(pdf);
      return pdf.getPageCount() - 1;
    });
  };

  const placeImage = (src: string, w: number, h: number, maxW: number) => {
    if (!sizes.length) return;
    const ps = sizes[curIdx];
    const k = Math.min(1, maxW / w, (ps.h * 0.5) / h);
    const a: Annot = { id: uid(), page: curIdx, type: "image", src, w: w * k, h: h * k, x: (ps.w - w * k) / 2, y: (ps.h - h * k) / 2 };
    setAnnots((l) => [...l, a]);
    setSelId(a.id);
    setTool("select");
  };
  const addImage = async () => {
    const [f] = await pickFile("image/*");
    if (!f) return;
    const { src, w, h } = await imageFileToDataURL(f, 2000);
    placeImage(src, w, h, (sizes[curIdx]?.w ?? 600) * 0.6);
  };

  /* ───── свойства ───── */
  const setColor = (c: string) => {
    if (sel && sel.type !== "image" && sel.type !== "whiteout") {
      const key = sel.type === "text" ? "color" : sel.type === "highlight" ? "fill" : "stroke";
      patchAnnot(sel.id, { [key]: c });
    }
    setDef((d) => (tool === "highlight" || sel?.type === "highlight" ? { ...d, hl: c } : { ...d, color: c }));
  };
  const setFill = (c: string) => {
    if (sel && (sel.type === "rect" || sel.type === "ellipse")) patchAnnot(sel.id, { fill: c });
    setDef((d) => ({ ...d, fill: c }));
  };
  const setWidth = (w: number) => {
    if (sel && "sw" in sel) patchAnnot(sel.id, { sw: w });
    setDef((d) => ({ ...d, width: w }));
  };
  const setSize = (s: number) => {
    if (sel?.type === "text") patchAnnot(sel.id, { size: s });
    setDef((d) => ({ ...d, size: s }));
  };
  const toggleFont = (k: "bold" | "italic") => {
    const v = sel?.type === "text" ? !sel[k] : !def[k];
    if (sel?.type === "text") patchAnnot(sel.id, { [k]: v });
    setDef((d) => ({ ...d, [k]: v }));
  };

  const kind: string = sel?.type ?? tool;
  const showColor = ["text", "rect", "ellipse", "line", "arrow", "pen", "highlight"].includes(kind);
  const showFill = kind === "rect" || kind === "ellipse";
  const showWidth = ["rect", "ellipse", "line", "arrow", "pen"].includes(kind);
  const showText = kind === "text";
  const colorVal = sel ? colorOf(sel) : tool === "highlight" ? def.hl : def.color;
  const textSel = sel?.type === "text" ? sel : null;

  const tools: [Tool, string, typeof Type][] = [
    ["select", "Выбор / перемещение (V)", MousePointer2],
    ["edittext", "Изменить существующий текст", TextCursorInput],
    ["text", "Добавить текст", Type],
    ["highlight", "Маркер", Highlighter],
    ["whiteout", "Закрасить белым (скрыть)", Eraser],
    ["rect", "Прямоугольник", Square],
    ["ellipse", "Эллипс", Circle],
    ["line", "Линия", Minus],
    ["arrow", "Стрелка", MoveUpRight],
    ["pen", "Рисование", Pencil],
  ];

  const hasDoc = !!st.bytes;

  return (
    <div className="flex h-full min-h-0 flex-col bg-slate-100">
      {/* Панель */}
      <div className="flex flex-wrap items-center gap-x-0.5 gap-y-1 border-b border-slate-200 bg-white px-3 py-1.5">
        <FileText size={20} className="mr-1 text-red-600" />
        <input
          value={name}
          onChange={(e) => setName(e.target.value)}
          className="mr-2 h-8 w-44 rounded-md border border-transparent bg-transparent px-2 text-sm font-medium text-slate-800 outline-none hover:border-slate-300 focus:border-red-500 focus:bg-white"
        />
        <Dropdown trigger={(_o, t) => <TBtn title="Файл" onClick={t} text="Файл" icon={ChevronDown} className="flex-row-reverse font-medium" />}>
          {(close) => (
            <>
              <MenuItem
                icon={FolderOpen}
                label="Открыть PDF…"
                onClick={async () => {
                  close();
                  const [f] = await pickFile(".pdf");
                  if (f) openFile(f);
                }}
              />
              <MenuItem icon={FilePlus2} label="Новый пустой PDF" onClick={() => (close(), newPdf())} />
              <MenuSep />
              <MenuItem icon={FilePlus} label="Добавить страницы из PDF…" disabled={!hasDoc} onClick={() => (close(), mergePdf())} />
              <MenuItem icon={ImagePlus} label="Изображение как страница…" onClick={() => (close(), imageAsPage())} />
              <MenuSep />
              <MenuItem icon={Download} label="Сохранить PDF" hint="Ctrl+S" disabled={!hasDoc} onClick={() => (close(), save())} />
              <MenuItem icon={Printer} label="Печать" disabled={!hasDoc} onClick={() => (close(), print())} />
            </>
          )}
        </Dropdown>
        <Sep />
        <TBtn icon={Undo2} title="Отменить (Ctrl+Z)" onClick={hist.undo} disabled={!hist.canUndo} />
        <TBtn icon={Redo2} title="Повторить (Ctrl+Y)" onClick={hist.redo} disabled={!hist.canRedo} />
        <Sep />
        {tools.map(([t, title, Icon]) => (
          <TBtn key={t} icon={Icon} title={title} active={tool === t} disabled={!hasDoc} onClick={() => (setTool(t), t !== "select" && setSelId(null))} />
        ))}
        <TBtn icon={ImagePlus} title="Вставить изображение" disabled={!hasDoc} onClick={addImage} />
        <TBtn icon={PenLine} title="Подпись" disabled={!hasDoc} onClick={() => setSigOpen(true)} />
        <Sep />
        <TBtn icon={ZoomOut} title="Уменьшить" disabled={!hasDoc} onClick={() => setZoom((z) => clamp(Math.round((z - 0.1) * 10) / 10, 0.3, 4))} />
        <Select
          value={String(Math.round(zoom * 100))}
          onChange={(v) => setZoom(Number(v) / 100)}
          options={[...new Set([50, 75, 100, 125, 150, 200, 300, Math.round(zoom * 100)])].sort((a, b) => a - b).map((z) => ({ value: String(z), label: `${z}%` }))}
        />
        <TBtn icon={ZoomIn} title="Увеличить" disabled={!hasDoc} onClick={() => setZoom((z) => clamp(Math.round((z + 0.1) * 10) / 10, 0.3, 4))} />
        <TBtn icon={Maximize2} title="По ширине окна" disabled={!hasDoc} onClick={() => fitWidth()} />
        <Sep />
        <TBtn icon={RotateCcw} title="Повернуть страницу влево" disabled={!hasDoc} onClick={() => rotate(-90)} />
        <TBtn icon={RotateCw} title="Повернуть страницу вправо" disabled={!hasDoc} onClick={() => rotate(90)} />
        <TBtn icon={FilePlus2} title="Вставить пустую страницу после текущей" disabled={!hasDoc} onClick={blankPage} />
        <TBtn icon={Copy} title="Дублировать страницу" disabled={!hasDoc} onClick={dupPage} />
        <TBtn icon={ArrowUp} title="Переместить страницу вверх" disabled={!hasDoc || curIdx === 0} onClick={() => movePage(curIdx, curIdx - 1)} />
        <TBtn icon={ArrowDown} title="Переместить страницу вниз" disabled={!hasDoc || curIdx >= pageCount - 1} onClick={() => movePage(curIdx, curIdx + 1)} />
        <TBtn icon={Trash2} title="Удалить страницу" disabled={!hasDoc} onClick={delPage} className="text-red-600" />
        <button
          onClick={save}
          disabled={!hasDoc || busy}
          className="ml-auto inline-flex h-8 items-center gap-1.5 rounded-md bg-red-600 px-3 text-sm font-medium text-white hover:bg-red-700 disabled:opacity-40"
        >
          <Download size={15} /> Сохранить PDF
        </button>
      </div>

      {/* Контекстные свойства */}
      {hasDoc && (showColor || sel) && (
        <div className="flex flex-wrap items-center gap-2 border-b border-slate-200 bg-slate-50 px-3 py-1 text-xs text-slate-600">
          <span className="font-medium text-slate-500">{sel ? "Выбранный объект:" : "Параметры инструмента:"}</span>
          {showColor && (
            <div className="w-28">
              <ColorMenu icon={showText ? Baseline : PaintBucket} label={showText ? "Цвет текста" : kind === "highlight" ? "Цвет маркера" : "Цвет"} title="Цвет" value={colorVal} onChange={setColor} />
            </div>
          )}
          {showFill && (
            <div className="w-28">
              <ColorMenu icon={PaintBucket} label="Заливка" title="Заливка" value={sel && "fill" in sel ? sel.fill : def.fill} allowNone onChange={setFill} />
            </div>
          )}
          {showWidth && (
            <label className="flex items-center gap-1">
              Толщина
              <input type="number" min={0} max={40} value={sel && "sw" in sel ? sel.sw : def.width} onChange={(e) => setWidth(clamp(Number(e.target.value) || 0, 0, 40))} className="h-7 w-14 rounded border border-slate-300 px-1.5 text-[13px] outline-none focus:border-red-500" />
            </label>
          )}
          {showText && (
            <>
              <label className="flex items-center gap-1">
                Размер
                <input type="number" min={6} max={200} value={textSel ? textSel.size : def.size} onChange={(e) => setSize(clamp(Number(e.target.value) || 12, 6, 200))} className="h-7 w-14 rounded border border-slate-300 px-1.5 text-[13px] outline-none focus:border-red-500" />
              </label>
              <TBtn icon={Bold} title="Жирный" active={textSel ? !!textSel.bold : def.bold} onClick={() => toggleFont("bold")} />
              <TBtn icon={Italic} title="Курсив" active={textSel ? !!textSel.italic : def.italic} onClick={() => toggleFont("italic")} />
            </>
          )}
          {sel && (
            <div className="ml-auto flex items-center gap-1">
              {sel.type === "text" && <TBtn icon={Pencil} text="Править" title="Редактировать текст (Enter)" onClick={() => (editNew.current = false, setEditId(sel.id))} />}
              <TBtn icon={Copy} text="Копия" title="Дублировать (Ctrl+D)" onClick={dupSel} />
              <TBtn icon={Trash2} text="Удалить" title="Удалить (Del)" onClick={delSel} className="text-red-600" />
            </div>
          )}
        </div>
      )}

      <div className="flex min-h-0 flex-1">
        {/* Миниатюры */}
        {hasDoc && doc && (
          <div className="w-[156px] shrink-0 overflow-y-auto border-r border-slate-200 bg-white py-2">
            {sizes.map((s, i) => (
              <Thumb key={i + "-" + st.bytes!.length} doc={doc} idx={i} size={s} active={i === curIdx} onClick={() => goPage(i)} onDragStart={() => (dragFrom.current = i)} onDrop={() => movePage(dragFrom.current, i)} />
            ))}
          </div>
        )}

        {/* Страницы */}
        <div
          ref={scrollRef}
          tabIndex={0}
          onKeyDown={onKey}
          onScroll={onScroll}
          className="relative min-w-0 flex-1 overflow-auto bg-slate-300/60 outline-none"
        >
          {hasDoc && doc ? (
            <div className="flex w-fit min-w-full flex-col items-center px-8" style={{ gap: GAP, paddingTop: GAP, paddingBottom: GAP * 2 }}>
              {sizes.map((s, i) => (
                <PageView
                  key={i + "-" + st.bytes!.length}
                  doc={doc}
                  idx={i}
                  size={s}
                  zoom={zoom}
                  annots={st.annots.filter((a) => a.page === i)}
                  draft={draft && draft.page === i ? draft : null}
                  selId={sel && sel.page === i ? selId : null}
                  editId={sel && sel.page === i ? editId : null}
                  tool={tool}
                  tick={tick}
                  onDown={sDown}
                  onDbl={sDbl}
                  onItem={sItem}
                  onCommit={sCommit}
                  reg={reg}
                />
              ))}
            </div>
          ) : (
            <div className="flex h-full items-center justify-center p-6">
              <div className="w-full max-w-md rounded-2xl border-2 border-dashed border-slate-300 bg-white/70 p-8 text-center">
                <div className="mx-auto mb-4 flex h-14 w-14 items-center justify-center rounded-2xl bg-red-100 text-red-600">
                  <FileText size={28} />
                </div>
                <h3 className="text-lg font-semibold text-slate-800">Редактор PDF</h3>
                <p className="mt-1 text-sm text-slate-500">Откройте файл или перетащите PDF в это окно. Добавляйте текст, фигуры, подпись, правьте существующий текст и управляйте страницами.</p>
                <div className="mt-5 flex flex-wrap justify-center gap-2">
                  <Btn
                    variant="primary"
                    onClick={async () => {
                      const [f] = await pickFile(".pdf");
                      if (f) openFile(f);
                    }}
                  >
                    <FolderOpen size={16} /> Открыть PDF
                  </Btn>
                  <Btn onClick={newPdf}>
                    <FilePlus2 size={16} /> Пустой документ
                  </Btn>
                  <Btn onClick={imageAsPage}>
                    <ImagePlus size={16} /> Из изображения
                  </Btn>
                </div>
              </div>
            </div>
          )}
          {busy && (
            <div className="pointer-events-none fixed bottom-6 right-6 z-50 rounded-lg bg-slate-900/90 px-3 py-2 text-sm text-white shadow-lg">Обработка…</div>
          )}
        </div>
      </div>

      {/* Статус */}
      <div className="flex items-center justify-between border-t border-slate-200 bg-white px-4 py-1 text-xs text-slate-500">
        <span>
          {hasDoc ? (
            <>
              Страница{" "}
              <input
                type="number"
                min={1}
                max={pageCount}
                value={curIdx + 1}
                onChange={(e) => goPage((Number(e.target.value) || 1) - 1)}
                className="mx-1 h-5 w-12 rounded border border-slate-300 px-1 text-center"
              />
              из {pageCount}
            </>
          ) : (
            "Файл не открыт"
          )}
        </span>
        <span>
          {st.annots.length ? `Правок: ${st.annots.length} · ` : ""}
          Текст в PDF сохраняется шрифтом Roboto
        </span>
      </div>
      {sigOpen && (
        <SignatureModal
          onClose={() => setSigOpen(false)}
          onDone={(src, w, h) => {
            setSigOpen(false);
            placeImage(src, w, h, 200);
          }}
        />
      )}
      <Toast msg={toast.msg} />
    </div>
  );
}
