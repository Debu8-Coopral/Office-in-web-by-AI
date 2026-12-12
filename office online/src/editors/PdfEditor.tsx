import { memo, useCallback, useEffect, useMemo, useRef, useState } from "react";
import * as pdfjs from "pdfjs-dist";
import type { PDFDocumentProxy } from "pdfjs-dist";
import PdfWorker from "pdfjs-dist/build/pdf.worker.min.mjs?worker&inline";
import { LineCapStyle, PDFDocument, degrees, rgb } from "pdf-lib";
import {
  ArrowDown,
  ArrowUp,
  Circle,
  Download,
  Eraser,
  FilePlus2,
  FileSignature,
  FolderOpen,
  Highlighter,
  ImagePlus,
  Layers,
  MousePointer2,
  Pencil,
  Redo2,
  RotateCcw,
  RotateCw,
  Square,
  Trash2,
  Type,
  Undo2,
  ZoomIn,
  ZoomOut,
} from "lucide-react";
import { Btn, PrimaryBtn, Sep, Toast } from "../components/ui";
import { useHistory } from "../lib/history";
import { baseName, dataUrlToBytes, download, loadImage, pickFile, readAsDataURL, uid } from "../lib/util";
import { cn } from "../utils/cn";

pdfjs.GlobalWorkerOptions.workerPort = new PdfWorker();

type Tool = "select" | "text" | "pen" | "highlight" | "rect" | "ellipse" | "white";
interface Ann {
  id: string;
  page: number;
  type: Tool | "image";
  x: number;
  y: number;
  w: number;
  h: number;
  color: string;
  sw: number; // line width as fraction of page width
  fs: number; // font size as fraction of page width
  text: string;
  pts: [number, number][];
  src?: string;
}
const BASE = 800; // reference page width for size sliders
const FONT = "Arial, Helvetica, sans-serif";
const PX = 4 / 3;

const hexRgb = (h: string) => {
  const n = parseInt(h.slice(1), 16);
  return rgb(((n >> 16) & 255) / 255, ((n >> 8) & 255) / 255, (n & 255) / 255);
};

function bbox(a: Ann) {
  if (a.type === "pen" && a.pts.length) {
    const xs = a.pts.map((p) => p[0]), ys = a.pts.map((p) => p[1]);
    const pad = a.sw / 2;
    const x = Math.min(...xs) - pad, y = Math.min(...ys) - pad;
    return { x, y, w: Math.max(...xs) - x + pad, h: Math.max(...ys) - y + pad };
  }
  return { x: a.x, y: a.y, w: a.w, h: a.h };
}

function renderTextPng(text: string, fsPts: number, color: string, scale = 3) {
  const lines = text.split("\n");
  const c = document.createElement("canvas");
  const ctx = c.getContext("2d")!;
  const f = fsPts * scale;
  ctx.font = `${f}px ${FONT}`;
  const wMax = Math.max(1, ...lines.map((l) => ctx.measureText(l).width));
  c.width = Math.ceil(wMax + f * 0.2);
  c.height = Math.ceil(lines.length * f * 1.2 + f * 0.1);
  ctx.font = `${f}px ${FONT}`;
  ctx.fillStyle = color;
  ctx.textBaseline = "alphabetic";
  lines.forEach((l, i) => ctx.fillText(l, 0, i * f * 1.2 + f * 1.0));
  return { url: c.toDataURL("image/png"), w: c.width / scale, h: c.height / scale };
}

async function flatten(bytes: Uint8Array, anns: Ann[]): Promise<Uint8Array> {
  if (!anns.length) return bytes;
  const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
  const pages = doc.getPages();
  for (const a of anns) {
    const page = pages[a.page];
    if (!page) continue;
    const mb = page.getMediaBox();
    const { x: ox, y: oy, width: W, height: H } = mb;
    const rot = ((page.getRotation().angle % 360) + 360) % 360;
    const sw90 = rot === 90 || rot === 270;
    const vw = sw90 ? H : W, vh = sw90 ? W : H;
    const map = (fx: number, fy: number): [number, number] => {
      const vx = fx * vw, vy = fy * vh;
      const p: [number, number] = rot === 0 ? [vx, H - vy] : rot === 90 ? [vy, vx] : rot === 180 ? [W - vx, vy] : [W - vy, H - vx];
      return [p[0] + ox, p[1] + oy];
    };
    const col = hexRgb(a.color);
    if (["rect", "ellipse", "highlight", "white"].includes(a.type)) {
      const [x1, y1] = map(a.x, a.y), [x2, y2] = map(a.x + a.w, a.y + a.h);
      const bx = Math.min(x1, x2), by = Math.min(y1, y2), bw = Math.abs(x2 - x1), bh = Math.abs(y2 - y1);
      if (a.type === "rect") page.drawRectangle({ x: bx, y: by, width: bw, height: bh, borderColor: col, borderWidth: a.sw * vw });
      else if (a.type === "ellipse") page.drawEllipse({ x: bx + bw / 2, y: by + bh / 2, xScale: bw / 2, yScale: bh / 2, borderColor: col, borderWidth: a.sw * vw });
      else if (a.type === "highlight") page.drawRectangle({ x: bx, y: by, width: bw, height: bh, color: col, opacity: 0.4 });
      else page.drawRectangle({ x: bx, y: by, width: bw, height: bh, color: rgb(1, 1, 1) });
    } else if (a.type === "pen") {
      const pts = a.pts.map((p) => map(p[0], p[1]));
      if (pts.length === 1) pts.push([pts[0][0] + 0.01, pts[0][1]]);
      for (let i = 1; i < pts.length; i++)
        page.drawLine({ start: { x: pts[i - 1][0], y: pts[i - 1][1] }, end: { x: pts[i][0], y: pts[i][1] }, thickness: a.sw * vw, color: col, lineCap: LineCapStyle.Round });
    } else if (a.type === "text" && a.text.trim()) {
      const t = renderTextPng(a.text, a.fs * vw, a.color);
      const img = await doc.embedPng(dataUrlToBytes(t.url).bytes);
      const [px, py] = map(a.x, a.y + t.h / vh);
      page.drawImage(img, { x: px, y: py, width: t.w, height: t.h, rotate: degrees(rot) });
    } else if (a.type === "image" && a.src) {
      const { bytes, mime } = dataUrlToBytes(a.src);
      const img = mime.includes("jpeg") ? await doc.embedJpg(bytes) : await doc.embedPng(bytes);
      const [px, py] = map(a.x, a.y + a.h);
      page.drawImage(img, { x: px, y: py, width: a.w * vw, height: a.h * vh, rotate: degrees(rot) });
    }
  }
  return doc.save();
}

async function normalizeImage(file: File): Promise<{ src: string; w: number; h: number }> {
  const url = await readAsDataURL(file);
  const img = await loadImage(url);
  const k = Math.min(1, 2000 / Math.max(img.naturalWidth, img.naturalHeight));
  const c = document.createElement("canvas");
  c.width = Math.round(img.naturalWidth * k);
  c.height = Math.round(img.naturalHeight * k);
  const jpeg = file.type === "image/jpeg";
  const ctx = c.getContext("2d")!;
  if (jpeg) {
    ctx.fillStyle = "#fff";
    ctx.fillRect(0, 0, c.width, c.height);
  }
  ctx.drawImage(img, 0, 0, c.width, c.height);
  return { src: c.toDataURL(jpeg ? "image/jpeg" : "image/png", 0.92), w: c.width, h: c.height };
}

/* ------------------------------------------------------------------ */

function useVisible(margin = "800px") {
  const ref = useRef<HTMLDivElement>(null);
  const [vis, setVis] = useState(false);
  useEffect(() => {
    const el = ref.current;
    if (!el) return;
    const io = new IntersectionObserver(([e]) => setVis(e.isIntersecting), { rootMargin: margin });
    io.observe(el);
    return () => io.disconnect();
  }, [margin]);
  return [ref, vis] as const;
}

function usePageCanvas(pdf: PDFDocumentProxy, index: number, scale: number, enabled: boolean) {
  const canvas = useRef<HTMLCanvasElement>(null);
  useEffect(() => {
    if (!enabled) return;
    let cancelled = false;
    let task: { cancel: () => void; promise: Promise<unknown> } | null = null;
    (async () => {
      const page = await pdf.getPage(index + 1);
      if (cancelled || !canvas.current) return;
      const vp = page.getViewport({ scale: scale * Math.min(window.devicePixelRatio || 1, 2) });
      const c = canvas.current;
      c.width = Math.floor(vp.width);
      c.height = Math.floor(vp.height);
      const ctx = c.getContext("2d")!;
      task = page.render({ canvasContext: ctx, viewport: vp, canvas: c });
      try {
        await task.promise;
      } catch {
        /* cancelled */
      }
    })();
    return () => {
      cancelled = true;
      task?.cancel();
    };
  }, [pdf, index, scale, enabled]);
  return canvas;
}

const Thumb = memo(function Thumb({ pdf, index, size, current, onClick }: { pdf: PDFDocumentProxy; index: number; size: { w: number; h: number }; current: boolean; onClick: () => void }) {
  const [ref, vis] = useVisible("400px");
  const W = 120;
  const scale = W / size.w;
  const canvas = usePageCanvas(pdf, index, scale, vis);
  return (
    <div ref={ref} onClick={onClick} className="cursor-pointer flex flex-col items-center gap-1 py-2">
      <div className={cn("bg-white shadow rounded-sm overflow-hidden ring-2", current ? "ring-rose-500" : "ring-transparent hover:ring-slate-300")} style={{ width: W, height: size.h * scale }}>
        <canvas ref={canvas} style={{ width: "100%", height: "100%" }} />
      </div>
      <span className={cn("text-xs", current ? "text-rose-600 font-medium" : "text-slate-500")}>{index + 1}</span>
    </div>
  );
});

interface PageProps {
  pdf: PDFDocumentProxy;
  index: number;
  size: { w: number; h: number };
  scale: number;
  anns: Ann[];
  tool: Tool;
  color: string;
  fontSize: number;
  lineW: number;
  selId: string | null;
  editId: string | null;
  onCreate: (a: Ann) => void;
  onPatch: (id: string, p: Partial<Ann>, record?: boolean) => void;
  onMove: (id: string, dx: number, dy: number) => void;
  onBegin: () => void;
  onSelect: (id: string | null) => void;
  onEdit: (id: string | null, only?: string) => void;
  onRemove: (id: string) => void;
  onFocusPage: (i: number) => void;
}

function PageView(p: PageProps) {
  const [wrap, vis] = useVisible();
  const canvas = usePageCanvas(p.pdf, p.index, p.scale, vis);
  const W = p.size.w * p.scale, H = p.size.h * p.scale;
  const over = useRef<HTMLDivElement>(null);
  const drawing = useRef<{ id: string; x0: number; y0: number; type: Tool } | null>(null);
  const drag = useRef<{ id: string; x: number; y: number; mode: "move" | "resize" } | null>(null);

  const pos = (e: React.PointerEvent): [number, number] => {
    const r = over.current!.getBoundingClientRect();
    return [(e.clientX - r.left) / r.width, (e.clientY - r.top) / r.height];
  };

  const down = (e: React.PointerEvent) => {
    p.onFocusPage(p.index);
    if (e.target !== over.current) return;
    if (p.tool === "select") {
      p.onSelect(null);
      return;
    }
    e.preventDefault();
    const [x, y] = pos(e);
    const base: Ann = { id: uid(), page: p.index, type: p.tool, x, y, w: 0, h: 0, color: p.color, sw: p.lineW / BASE, fs: p.fontSize / BASE, text: "", pts: [] };
    if (p.tool === "text") {
      p.onCreate(base);
      p.onSelect(base.id);
      p.onEdit(base.id);
      return;
    }
    over.current!.setPointerCapture(e.pointerId);
    if (p.tool === "pen") p.onCreate({ ...base, pts: [[x, y]] });
    else p.onCreate({ ...base, color: p.tool === "white" ? "#ffffff" : p.color });
    p.onSelect(null);
    drawing.current = { id: base.id, x0: x, y0: y, type: p.tool };
  };
  const move = (e: React.PointerEvent) => {
    const d = drawing.current;
    if (d) {
      const [x, y] = pos(e);
      if (d.type === "pen") {
        const a = p.anns.find((q) => q.id === d.id);
        if (a) p.onPatch(d.id, { pts: [...a.pts, [x, y]] }, false);
      } else p.onPatch(d.id, { x: Math.min(d.x0, x), y: Math.min(d.y0, y), w: Math.abs(x - d.x0), h: Math.abs(y - d.y0) }, false);
      return;
    }
    const g = drag.current;
    if (g) {
      const [x, y] = pos(e);
      if (g.mode === "move") p.onMove(g.id, x - g.x, y - g.y);
      else {
        const a = p.anns.find((q) => q.id === g.id);
        if (a) p.onPatch(g.id, { w: Math.max(0.01, a.w + x - g.x), h: Math.max(0.01, a.h + y - g.y) }, false);
      }
      g.x = x;
      g.y = y;
    }
  };
  const up = () => {
    const d = drawing.current;
    if (d) {
      const a = p.anns.find((q) => q.id === d.id);
      if (a && d.type !== "pen" && a.w < 0.005 && a.h < 0.005) p.onRemove(d.id);
      drawing.current = null;
    }
    drag.current = null;
  };

  const startDrag = (e: React.PointerEvent, id: string, mode: "move" | "resize") => {
    if (p.tool !== "select") return;
    e.stopPropagation();
    p.onSelect(id);
    if (p.editId === id) return;
    p.onBegin();
    const [x, y] = pos(e);
    drag.current = { id, x, y, mode };
    over.current!.setPointerCapture(e.pointerId);
  };

  const pens = p.anns.filter((a) => a.type === "pen");

  return (
    <div ref={wrap} className="relative bg-white shadow-lg mx-auto my-4" style={{ width: W, height: H }} data-page={p.index}>
      <canvas ref={canvas} style={{ width: "100%", height: "100%" }} className="block" />
      <div
        ref={over}
        className="absolute inset-0"
        style={{ cursor: p.tool === "select" ? "default" : p.tool === "text" ? "text" : "crosshair", touchAction: p.tool === "select" ? "auto" : "none" }}
        onPointerDown={down}
        onPointerMove={move}
        onPointerUp={up}
        onPointerCancel={up}
      >
        <svg className="absolute inset-0 pointer-events-none" width={W} height={H}>
          {pens.map((a) => (
            <polyline key={a.id} fill="none" stroke={a.color} strokeWidth={a.sw * W} strokeLinecap="round" strokeLinejoin="round" points={a.pts.map((q) => `${q[0] * W},${q[1] * H}`).join(" ")} />
          ))}
        </svg>
        {p.anns.map((a) => {
          const b = bbox(a);
          const sel = p.selId === a.id;
          const common: React.CSSProperties = { left: b.x * W, top: b.y * H, width: b.w * W, height: b.h * H, pointerEvents: p.tool === "select" ? "auto" : "none" };
          const outline = sel ? "outline outline-2 outline-offset-2 outline-rose-500" : p.tool === "select" ? "hover:outline hover:outline-1 hover:outline-slate-400" : "";
          if (a.type === "text") {
            const editing = p.editId === a.id;
            const fs = a.fs * W;
            return (
              <div key={a.id} className={cn("absolute", outline, p.tool === "select" ? "cursor-move" : "")}
                style={{ left: a.x * W, top: a.y * H, pointerEvents: p.tool === "select" ? "auto" : "none", fontSize: fs, lineHeight: 1.2, fontFamily: FONT, color: a.color, whiteSpace: "pre", minWidth: fs * 0.5, minHeight: fs * 1.2 }}
                onPointerDown={(e) => startDrag(e, a.id, "move")}
                onDoubleClick={() => p.onEdit(a.id)}
              >
                {editing ? (
                  <textarea
                    autoFocus
                    value={a.text}
                    onChange={(e) => p.onPatch(a.id, { text: e.target.value }, false)}
                    onBlur={() => {
                      p.onEdit(null, a.id);
                      if (!a.text.trim()) p.onRemove(a.id);
                    }}
                    onKeyDown={(e) => e.key === "Escape" && (e.target as HTMLTextAreaElement).blur()}
                    onPointerDown={(e) => e.stopPropagation()}
                    rows={Math.max(1, a.text.split("\n").length)}
                    className="bg-rose-50/60 outline-none resize-none overflow-hidden p-0 m-0 border-0 [field-sizing:content] min-w-[30px]"
                    style={{ fontSize: fs, lineHeight: 1.2, fontFamily: FONT, color: a.color, pointerEvents: "auto" }}
                  />
                ) : (
                  a.text || "\u00a0"
                )}
              </div>
            );
          }
          const style: React.CSSProperties = { ...common };
          let cls = "absolute " + outline;
          if (a.type === "rect") { style.border = `${Math.max(1, a.sw * W)}px solid ${a.color}`; }
          if (a.type === "ellipse") { style.border = `${Math.max(1, a.sw * W)}px solid ${a.color}`; style.borderRadius = "50%"; }
          if (a.type === "highlight") { style.background = a.color; style.opacity = 0.4; }
          if (a.type === "white") { style.background = "#fff"; }
          if (a.type === "pen") { cls += " "; }
          return (
            <div key={a.id} className={cls} style={style} onPointerDown={(e) => startDrag(e, a.id, "move")}>
              {a.type === "image" && <img src={a.src} draggable={false} className="w-full h-full select-none pointer-events-none" />}
              {sel && a.type !== "pen" && (
                <span onPointerDown={(e) => startDrag(e, a.id, "resize")} className="absolute -right-2 -bottom-2 w-3.5 h-3.5 bg-rose-500 border-2 border-white rounded-sm cursor-nwse-resize" />
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
}

const COLORS = ["#000000", "#dc2626", "#2563eb", "#16a34a", "#f59e0b", "#facc15", "#7c3aed", "#ffffff"];

export default function PdfEditor({ active }: { active: boolean }) {
  const [bytes, setBytes] = useState<Uint8Array | null>(null);
  const [name, setName] = useState("Документ");
  const [pdf, setPdf] = useState<PDFDocumentProxy | null>(null);
  const [sizes, setSizes] = useState<{ w: number; h: number }[]>([]);
  const ah = useHistory<Ann[]>([]);
  const anns = ah.state;
  const [tool, setTool] = useState<Tool>("select");
  const [color, setColor] = useState("#dc2626");
  const [fontSize, setFontSize] = useState(20);
  const [lineW, setLineW] = useState(3);
  const [zoom, setZoom] = useState(100);
  const [selId, setSelId] = useState<string | null>(null);
  const [editId, setEditId] = useState<string | null>(null);
  const [cur, setCur] = useState(0);
  const [busy, setBusy] = useState(false);
  const [toast, setToast] = useState<string | null>(null);
  const scroller = useRef<HTMLDivElement>(null);
  const pdfRef = useRef<PDFDocumentProxy | null>(null);
  const [drop, setDrop] = useState(false);

  const say = (m: string) => {
    setToast(m);
    setTimeout(() => setToast(null), 2500);
  };

  // load pdf.js document whenever the bytes change
  useEffect(() => {
    if (!bytes) {
      setPdf(null);
      setSizes([]);
      return;
    }
    let dead = false;
    (async () => {
      try {
        const doc = await pdfjs.getDocument({ data: bytes.slice() }).promise;
        const s: { w: number; h: number }[] = [];
        for (let i = 1; i <= doc.numPages; i++) {
          const vp = (await doc.getPage(i)).getViewport({ scale: 1 });
          s.push({ w: vp.width, h: vp.height });
        }
        if (dead) {
          doc.destroy();
          return;
        }
        pdfRef.current?.destroy();
        pdfRef.current = doc;
        setSizes(s);
        setPdf(doc);
        setCur((c) => Math.min(c, s.length - 1));
      } catch (e) {
        say("Не удалось прочитать PDF: " + (e as Error).message);
      }
    })();
    return () => {
      dead = true;
    };
  }, [bytes]);

  const scale = (zoom / 100) * PX;

  const openBytes = (b: Uint8Array, nm: string) => {
    ah.reset([]);
    setSelId(null);
    setCur(0);
    setName(nm);
    setBytes(b);
  };

  const openFiles = async (files: File[]) => {
    const f = files[0];
    if (!f) return;
    try {
      if (f.type.startsWith("image/")) {
        const doc = await PDFDocument.create();
        for (const im of files.filter((x) => x.type.startsWith("image/"))) {
          const n = await normalizeImage(im);
          const img = n.src.startsWith("data:image/jpeg") ? await doc.embedJpg(dataUrlToBytes(n.src).bytes) : await doc.embedPng(dataUrlToBytes(n.src).bytes);
          const k = Math.min(1, 595 / img.width);
          const pg = doc.addPage([img.width * k, img.height * k]);
          pg.drawImage(img, { x: 0, y: 0, width: img.width * k, height: img.height * k });
        }
        openBytes(await doc.save(), baseName(f.name));
      } else openBytes(new Uint8Array(await f.arrayBuffer()), baseName(f.name));
    } catch (e) {
      say("Ошибка открытия: " + (e as Error).message);
    }
  };

  const newBlank = async () => {
    const doc = await PDFDocument.create();
    doc.addPage([595.28, 841.89]);
    openBytes(await doc.save(), "Новый документ");
  };

  // structural operations always bake current annotations first
  const mutate = async (fn: (doc: PDFDocument) => Promise<PDFDocument | void> | PDFDocument | void, msg?: string) => {
    if (!bytes) return;
    setBusy(true);
    try {
      const flat = await flatten(bytes, anns);
      const doc = await PDFDocument.load(flat, { ignoreEncryption: true });
      const res = (await fn(doc)) || doc;
      const out = await res.save();
      ah.reset([]);
      setSelId(null);
      setBytes(out);
      if (msg) say(msg);
    } catch (e) {
      say("Ошибка: " + (e as Error).message);
    }
    setBusy(false);
  };

  const reorder = async (doc: PDFDocument, order: number[]) => {
    const out = await PDFDocument.create();
    const pgs = await out.copyPages(doc, order);
    pgs.forEach((pg) => out.addPage(pg));
    return out;
  };
  const rotate = (d: number) =>
    mutate((doc) => {
      const pg = doc.getPage(cur);
      pg.setRotation(degrees((((pg.getRotation().angle + d) % 360) + 360) % 360));
    });
  const delPage = () => {
    if (sizes.length < 2) return say("Нельзя удалить единственную страницу");
    if (!confirm(`Удалить страницу ${cur + 1}?`)) return;
    mutate((doc) => reorder(doc, doc.getPageIndices().filter((i) => i !== cur)));
  };
  const movePage = (d: number) => {
    const j = cur + d;
    if (j < 0 || j >= sizes.length) return;
    mutate((doc) => {
      const o = doc.getPageIndices();
      [o[cur], o[j]] = [o[j], o[cur]];
      return reorder(doc, o);
    }).then(() => setCur(j));
  };
  const addBlank = () =>
    mutate((doc) => {
      const s = doc.getPage(cur).getSize();
      doc.insertPage(cur + 1, [s.width, s.height]);
    }, "Пустая страница добавлена");
  const merge = async () => {
    const files = await pickFile(".pdf", true);
    if (!files.length) return;
    mutate(async (doc) => {
      for (const f of files) {
        const src = await PDFDocument.load(await f.arrayBuffer(), { ignoreEncryption: true });
        (await doc.copyPages(src, src.getPageIndices())).forEach((pg) => doc.addPage(pg));
      }
    }, "Файлы объединены");
  };
  const addImage = async () => {
    const [f] = await pickFile("image/*");
    if (!f || !sizes[cur]) return;
    const n = await normalizeImage(f);
    const pw = 0.4;
    const ph = (pw * n.h * sizes[cur].w) / (n.w * sizes[cur].h);
    const a: Ann = { id: uid(), page: cur, type: "image", x: 0.3, y: 0.3, w: pw, h: ph, color: "#000", sw: 0, fs: 0, text: "", pts: [], src: n.src };
    ah.set((l) => [...l, a]);
    setTool("select");
    setSelId(a.id);
  };

  const save = async () => {
    if (!bytes) return;
    setBusy(true);
    try {
      const out = await flatten(bytes, anns);
      download(out, name + ".pdf", "application/pdf");
      say("PDF сохранён");
    } catch (e) {
      say("Ошибка сохранения: " + (e as Error).message);
    }
    setBusy(false);
  };

  // annotation callbacks
  const onCreate = useCallback((a: Ann) => ah.set((l) => [...l, a]), [ah]);
  const onPatch = useCallback((id: string, p: Partial<Ann>, record = true) => ah.set((l) => l.map((a) => (a.id === id ? { ...a, ...p } : a)), record), [ah]);
  const onMove = useCallback(
    (id: string, dx: number, dy: number) =>
      ah.set((l) => l.map((a) => (a.id !== id ? a : a.type === "pen" ? { ...a, pts: a.pts.map(([x, y]) => [x + dx, y + dy] as [number, number]) } : { ...a, x: a.x + dx, y: a.y + dy })), false),
    [ah]
  );
  const onBegin = useCallback(() => ah.set((l) => [...l]), [ah]);
  const onRemove = useCallback((id: string) => ah.set((l) => l.filter((a) => a.id !== id), false), [ah]);
  const onFocusPage = useCallback((i: number) => setCur(i), []);

  const selected = anns.find((a) => a.id === selId);
  const setColorBoth = (c: string) => {
    setColor(c);
    if (selected && selected.type !== "image" && selected.type !== "white") onPatch(selected.id, { color: c });
  };
  const setFontBoth = (v: number) => {
    setFontSize(v);
    if (selected?.type === "text") onPatch(selected.id, { fs: v / BASE });
  };
  const setLineBoth = (v: number) => {
    setLineW(v);
    if (selected && ["pen", "rect", "ellipse"].includes(selected.type)) onPatch(selected.id, { sw: v / BASE });
  };

  useEffect(() => {
    if (!active) return;
    const h = (e: KeyboardEvent) => {
      const t = e.target as HTMLElement;
      if (t.tagName === "INPUT" || t.tagName === "TEXTAREA") return;
      if ((e.key === "Delete" || e.key === "Backspace") && selId) {
        e.preventDefault();
        ah.set((l) => l.filter((a) => a.id !== selId));
        setSelId(null);
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "z") {
        e.preventDefault();
        e.shiftKey ? ah.redo() : ah.undo();
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "y") ah.redo();
      else if (e.key === "Escape") {
        setSelId(null);
        setTool("select");
      }
    };
    window.addEventListener("keydown", h);
    return () => window.removeEventListener("keydown", h);
  }, [active, selId, ah]);

  const onScroll = () => {
    const sc = scroller.current;
    if (!sc) return;
    const mid = sc.scrollTop + sc.clientHeight / 3;
    let best = 0;
    sc.querySelectorAll<HTMLElement>("[data-pagebox]").forEach((el, i) => {
      if (el.offsetTop <= mid) best = i;
    });
    setCur(best);
  };
  const goTo = (i: number) => {
    setCur(i);
    scroller.current?.querySelectorAll<HTMLElement>("[data-pagebox]")[i]?.scrollIntoView({ behavior: "smooth", block: "start" });
  };

  const annsByPage = useMemo(() => {
    const m = new Map<number, Ann[]>();
    anns.forEach((a) => m.set(a.page, [...(m.get(a.page) || []), a]));
    return m;
  }, [anns]);

  const tools: { t: Tool; icon: React.ReactNode; label: string }[] = [
    { t: "select", icon: <MousePointer2 size={16} />, label: "Выбор и перемещение" },
    { t: "text", icon: <Type size={16} />, label: "Текст" },
    { t: "pen", icon: <Pencil size={16} />, label: "Рисование" },
    { t: "highlight", icon: <Highlighter size={16} />, label: "Маркер" },
    { t: "rect", icon: <Square size={16} />, label: "Прямоугольник" },
    { t: "ellipse", icon: <Circle size={16} />, label: "Эллипс" },
    { t: "white", icon: <Eraser size={16} />, label: "Закрасить белым (скрыть текст)" },
  ];
  const showFont = tool === "text" || selected?.type === "text";
  const EMPTY = !bytes;

  return (
    <div className="h-full flex flex-col bg-slate-200">
      <div className="bg-white border-b border-slate-200 px-4 py-2 flex flex-wrap items-center gap-2">
        <div className="h-9 w-9 rounded-lg bg-rose-600 text-white flex items-center justify-center">
          <FileSignature size={20} />
        </div>
        <input value={name} onChange={(e) => setName(e.target.value)} className="text-base font-semibold text-slate-800 bg-transparent border border-transparent hover:border-slate-300 focus:border-rose-400 rounded px-2 h-8 w-56 outline-none" />
        <div className="flex-1" />
        <Btn onClick={newBlank} title="Создать пустой PDF"><FilePlus2 size={16} /> Новый</Btn>
        <Btn onClick={async () => openFiles(await pickFile(".pdf,image/*", true))} title="Открыть PDF или изображение"><FolderOpen size={16} /> Открыть</Btn>
        <Btn onClick={merge} disabled={EMPTY} title="Добавить страницы из других PDF"><Layers size={16} /> Объединить</Btn>
        <PrimaryBtn color="bg-rose-600 hover:bg-rose-700" onClick={save}><Download size={16} /> Скачать PDF</PrimaryBtn>
      </div>

      <div className="bg-white border-b border-slate-200 px-3 py-1.5 flex flex-wrap items-center gap-0.5">
        <Btn disabled={!ah.canUndo} onClick={ah.undo} title="Отменить"><Undo2 size={16} /></Btn>
        <Btn disabled={!ah.canRedo} onClick={ah.redo} title="Повторить"><Redo2 size={16} /></Btn>
        <Sep />
        {tools.map((t) => (
          <Btn key={t.t} accent="red" title={t.label} active={tool === t.t} disabled={EMPTY} onClick={() => { setTool(t.t); setEditId(null); }}>
            {t.icon}
          </Btn>
        ))}
        <Btn title="Вставить изображение / подпись" disabled={EMPTY} onClick={addImage}><ImagePlus size={16} /></Btn>
        <Sep />
        <div className="flex items-center gap-1 px-1">
          {COLORS.map((c) => (
            <button key={c} onClick={() => setColorBoth(c)} className={cn("w-5 h-5 rounded-full border", color === c ? "ring-2 ring-offset-1 ring-rose-500" : "border-slate-300")} style={{ background: c }} />
          ))}
          <label className="relative w-5 h-5 rounded-full border border-slate-300 cursor-pointer overflow-hidden" style={{ background: "conic-gradient(red,yellow,lime,aqua,blue,magenta,red)" }} title="Свой цвет">
            <input type="color" value={color} onChange={(e) => setColorBoth(e.target.value)} className="absolute inset-0 opacity-0 cursor-pointer" />
          </label>
        </div>
        {showFont ? (
          <label className="flex items-center gap-2 text-xs text-slate-600 px-2">
            Размер {fontSize}
            <input type="range" min={8} max={96} value={selected?.type === "text" ? Math.round(selected.fs * BASE) : fontSize} onChange={(e) => setFontBoth(+e.target.value)} className="w-24" />
          </label>
        ) : (
          <label className="flex items-center gap-2 text-xs text-slate-600 px-2">
            Толщина {lineW}
            <input type="range" min={1} max={24} value={lineW} onChange={(e) => setLineBoth(+e.target.value)} className="w-24" />
          </label>
        )}
        {selected && (
          <Btn title="Удалить выбранный объект (Del)" onClick={() => { ah.set((l) => l.filter((a) => a.id !== selId)); setSelId(null); }}>
            <Trash2 size={16} className="text-rose-600" />
          </Btn>
        )}
        <Sep />
        <Btn title="Повернуть страницу влево" disabled={EMPTY || busy} onClick={() => rotate(-90)}><RotateCcw size={16} /></Btn>
        <Btn title="Повернуть страницу вправо" disabled={EMPTY || busy} onClick={() => rotate(90)}><RotateCw size={16} /></Btn>
        <Btn title="Переместить страницу выше" disabled={EMPTY || busy || cur === 0} onClick={() => movePage(-1)}><ArrowUp size={16} /></Btn>
        <Btn title="Переместить страницу ниже" disabled={EMPTY || busy || cur >= sizes.length - 1} onClick={() => movePage(1)}><ArrowDown size={16} /></Btn>
        <Btn title="Добавить пустую страницу после текущей" disabled={EMPTY || busy} onClick={addBlank}><FilePlus2 size={16} /></Btn>
        <Btn title="Удалить текущую страницу" disabled={EMPTY || busy} onClick={delPage}><Trash2 size={16} /></Btn>
        <div className="flex-1" />
        <Btn onClick={() => setZoom((z) => Math.max(30, z - 10))}><ZoomOut size={16} /></Btn>
        <span className="text-sm w-12 text-center text-slate-600">{zoom}%</span>
        <Btn onClick={() => setZoom((z) => Math.min(300, z + 10))}><ZoomIn size={16} /></Btn>
      </div>

      <div className="flex-1 flex min-h-0">
        {pdf && (
          <div className="w-40 bg-slate-100 border-r border-slate-300 overflow-y-auto shrink-0">
            {sizes.map((s, i) => (
              <Thumb key={i + "-" + sizes.length + "-" + s.w} pdf={pdf} index={i} size={s} current={cur === i} onClick={() => goTo(i)} />
            ))}
          </div>
        )}
        <div
          ref={scroller}
          onScroll={onScroll}
          onDragOver={(e) => { e.preventDefault(); setDrop(true); }}
          onDragLeave={() => setDrop(false)}
          onDrop={(e) => { e.preventDefault(); setDrop(false); openFiles(Array.from(e.dataTransfer.files)); }}
          className={cn("flex-1 overflow-auto relative", drop && "ring-4 ring-inset ring-rose-400")}
        >
          {EMPTY && (
            <div className="h-full flex items-center justify-center p-6">
              <div className="bg-white rounded-2xl shadow-xl p-10 max-w-lg text-center fade-in">
                <div className="mx-auto w-16 h-16 rounded-2xl bg-rose-100 text-rose-600 flex items-center justify-center mb-4"><FileSignature size={32} /></div>
                <h2 className="text-xl font-semibold text-slate-800 mb-2">Редактор PDF</h2>
                <p className="text-slate-500 text-sm mb-6">Перетащите PDF-файл или изображение сюда. Добавляйте текст, рисунки, выделение, изображения и подписи; поворачивайте, удаляйте, переставляйте и объединяйте страницы.</p>
                <div className="flex gap-3 justify-center">
                  <PrimaryBtn color="bg-rose-600 hover:bg-rose-700" onClick={async () => openFiles(await pickFile(".pdf,image/*", true))}><FolderOpen size={16} /> Открыть файл</PrimaryBtn>
                  <Btn className="border border-slate-300" onClick={newBlank}><FilePlus2 size={16} /> Пустой PDF</Btn>
                </div>
              </div>
            </div>
          )}
          {pdf &&
            sizes.map((s, i) => (
              <div key={i + "-" + sizes.length} data-pagebox>
                <PageView
                  pdf={pdf}
                  index={i}
                  size={s}
                  scale={scale}
                  anns={annsByPage.get(i) || []}
                  tool={tool}
                  color={color}
                  fontSize={fontSize}
                  lineW={lineW}
                  selId={selId}
                  editId={editId}
                  onCreate={onCreate}
                  onPatch={onPatch}
                  onMove={onMove}
                  onBegin={onBegin}
                  onSelect={setSelId}
                  onEdit={(id, only) => setEditId((c) => (only !== undefined && c !== only ? c : id))}
                  onRemove={onRemove}
                  onFocusPage={onFocusPage}
                />
              </div>
            ))}
          {busy && <div className="fixed inset-0 bg-white/50 z-30 flex items-center justify-center text-slate-700 font-medium">Обработка…</div>}
        </div>
      </div>
      <div className="bg-white border-t border-slate-200 px-4 h-8 flex items-center text-xs text-slate-500 gap-4">
        {pdf ? <span>Страница {cur + 1} из {sizes.length}</span> : <span>Файл не открыт</span>}
        <span>Объектов добавлено: {anns.length}</span>
        <span className="ml-auto">Изменения применяются к файлу при сохранении</span>
      </div>
      <Toast msg={toast} />
    </div>
  );
}
