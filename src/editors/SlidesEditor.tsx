import { useCallback, useEffect, useRef, useState } from "react";
import PptxGenJS from "pptxgenjs";
import JSZip from "jszip";
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowRight,
  Bold,
  BringToFront,
  Circle,
  Copy,
  Download,
  FolderOpen,
  ImagePlus,
  Italic,
  Palette,
  Play,
  Plus,
  Presentation,
  Redo2,
  RectangleHorizontal,
  SendToBack,
  Square,
  Trash2,
  Triangle,
  Type,
  Underline,
  Undo2,
  X,
  PaintBucket,
  Slash,
} from "lucide-react";
import { Btn, ColorPick, PrimaryBtn, Select, Sep, Toast } from "../components/ui";
import { useHistory } from "../lib/history";
import { baseName, download, loadImage, pickFile, readAsDataURL, uid } from "../lib/util";
import { cn } from "../utils/cn";

const SW = 960, SH = 540;
const STORE = "office.slides.v1";
const FONTS = ["Arial", "Calibri", "Georgia", "Times New Roman", "Verdana", "Trebuchet MS", "Impact", "Courier New"];

type ShapeKind = "rect" | "round" | "ellipse" | "triangle" | "arrow";
interface El {
  id: string;
  type: "text" | "shape" | "image";
  shape?: ShapeKind;
  x: number;
  y: number;
  w: number;
  h: number;
  text: string;
  fs: number;
  font: string;
  color: string;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  align: "left" | "center" | "right";
  valign: "top" | "middle" | "bottom";
  fill: string; // "" = none
  stroke: string;
  sw: number;
  src?: string;
}
interface Slide {
  id: string;
  bg: string;
  els: El[];
  notes: string;
}
interface Theme {
  name: string;
  bg: string;
  text: string;
  accent: string;
  muted: string;
}
interface Deck {
  slides: Slide[];
  theme: Theme;
}

const THEMES: Theme[] = [
  { name: "Светлая", bg: "#ffffff", text: "#1e293b", accent: "#2563eb", muted: "#64748b" },
  { name: "Тёмная", bg: "#0f172a", text: "#f1f5f9", accent: "#38bdf8", muted: "#94a3b8" },
  { name: "Океан", bg: "#e0f2fe", text: "#0c4a6e", accent: "#0284c7", muted: "#0369a1" },
  { name: "Закат", bg: "#fff7ed", text: "#7c2d12", accent: "#ea580c", muted: "#c2410c" },
  { name: "Лес", bg: "#f0fdf4", text: "#14532d", accent: "#16a34a", muted: "#15803d" },
  { name: "Лаванда", bg: "#faf5ff", text: "#3b0764", accent: "#9333ea", muted: "#7e22ce" },
  { name: "Графит", bg: "#27272a", text: "#fafafa", accent: "#f59e0b", muted: "#a1a1aa" },
];

const mk = (t: Partial<El>, th: Theme): El => ({
  id: uid(),
  type: "text",
  x: 100,
  y: 100,
  w: 300,
  h: 80,
  text: "",
  fs: 24,
  font: "Arial",
  color: th.text,
  bold: false,
  italic: false,
  underline: false,
  align: "left",
  valign: "top",
  fill: "",
  stroke: th.accent,
  sw: 0,
  ...t,
});

type LayoutKey = "title" | "content" | "two" | "section" | "blank";
const LAYOUTS: { key: LayoutKey; label: string }[] = [
  { key: "title", label: "Титульный слайд" },
  { key: "content", label: "Заголовок и текст" },
  { key: "two", label: "Две колонки" },
  { key: "section", label: "Раздел" },
  { key: "blank", label: "Пустой слайд" },
];

function layout(key: LayoutKey, th: Theme): El[] {
  const title = (t: string, o: Partial<El> = {}) => mk({ text: t, x: 60, y: 36, w: 840, h: 90, fs: 40, bold: true, valign: "middle", ...o }, th);
  switch (key) {
    case "title":
      return [
        mk({ type: "shape", shape: "rect", x: 0, y: 0, w: 28, h: SH, fill: th.accent, stroke: th.accent }, th),
        title("Заголовок презентации", { x: 100, y: 160, w: 760, h: 130, fs: 56, align: "left" }),
        mk({ text: "Подзаголовок или имя автора", x: 100, y: 305, w: 760, h: 60, fs: 26, color: th.muted }, th),
      ];
    case "content":
      return [
        title("Заголовок слайда"),
        mk({ type: "shape", shape: "rect", x: 60, y: 128, w: 120, h: 5, fill: th.accent, stroke: th.accent }, th),
        mk({ text: "• Первый пункт\n• Второй пункт\n• Третий пункт", x: 60, y: 160, w: 840, h: 330, fs: 28 }, th),
      ];
    case "two":
      return [
        title("Сравнение"),
        mk({ text: "Левая колонка\n• Пункт\n• Пункт", x: 60, y: 160, w: 400, h: 330, fs: 26 }, th),
        mk({ text: "Правая колонка\n• Пункт\n• Пункт", x: 500, y: 160, w: 400, h: 330, fs: 26 }, th),
      ];
    case "section":
      return [
        mk({ type: "shape", shape: "rect", x: 60, y: 250, w: 160, h: 6, fill: th.accent, stroke: th.accent }, th),
        title("Новый раздел", { y: 150, h: 100, fs: 52, valign: "bottom" }),
        mk({ text: "Краткое описание раздела", x: 60, y: 275, w: 840, h: 50, fs: 24, color: th.muted }, th),
      ];
    default:
      return [];
  }
}

const newSlide = (key: LayoutKey, th: Theme): Slide => ({ id: uid(), bg: th.bg, els: layout(key, th), notes: "" });

function initialDeck(): Deck {
  try {
    const s = JSON.parse(localStorage.getItem(STORE) || "null");
    if (s?.deck?.slides?.length) return s.deck;
  } catch {
    /* ignore */
  }
  const th = THEMES[0];
  const s1 = newSlide("title", th);
  s1.els[1].text = "Мой проект";
  s1.els[2].text = "Презентация, созданная в онлайн-редакторе";
  const s2 = newSlide("content", th);
  s2.els[0].text = "Основные идеи";
  s2.els[2].text = "• Добавляйте текст, фигуры и изображения\n• Перетаскивайте и меняйте размер объектов\n• Двойной клик — редактировать текст\n• Экспорт в PPTX и показ на весь экран";
  const s3 = newSlide("blank", th);
  s3.els = [
    mk({ text: "Спасибо за внимание!", x: 80, y: 190, w: 800, h: 100, fs: 54, bold: true, align: "center", valign: "middle", color: th.accent }, th),
    mk({ type: "shape", shape: "ellipse", x: 400, y: 320, w: 160, h: 160, fill: th.accent, stroke: th.accent }, th),
    mk({ type: "shape", shape: "triangle", x: 150, y: 340, w: 130, h: 120, fill: th.muted, stroke: th.muted }, th),
    mk({ type: "shape", shape: "round", x: 680, y: 350, w: 150, h: 100, fill: th.text, stroke: th.text }, th),
  ];
  return { slides: [s1, s2, s3], theme: th };
}

const CLIP: Record<string, string> = {
  triangle: "polygon(50% 0%, 0% 100%, 100% 100%)",
  arrow: "polygon(0% 25%, 62% 25%, 62% 0%, 100% 50%, 62% 100%, 62% 75%, 0% 75%)",
};

function ElView({ el, editing, onText, onBlur }: { el: El; editing?: boolean; onText?: (t: string) => void; onBlur?: () => void }) {
  const shape = el.type === "shape";
  const box: React.CSSProperties = {
    position: "absolute",
    left: el.x,
    top: el.y,
    width: el.w,
    height: el.h,
    boxSizing: "border-box",
    background: el.fill || undefined,
    border: el.sw > 0 && !(shape && CLIP[el.shape || ""]) ? `${el.sw}px solid ${el.stroke}` : undefined,
    borderRadius: el.shape === "ellipse" ? "50%" : el.shape === "round" ? Math.min(el.w, el.h) * 0.18 : undefined,
    clipPath: shape && el.shape ? CLIP[el.shape] : undefined,
    display: "flex",
    alignItems: el.valign === "top" ? "flex-start" : el.valign === "bottom" ? "flex-end" : "center",
    overflow: "hidden",
  };
  const txt: React.CSSProperties = {
    width: "100%",
    padding: 6,
    boxSizing: "border-box",
    textAlign: el.align,
    fontFamily: el.font,
    fontSize: el.fs,
    lineHeight: 1.25,
    color: el.color,
    fontWeight: el.bold ? 700 : 400,
    fontStyle: el.italic ? "italic" : "normal",
    textDecoration: el.underline ? "underline" : "none",
    whiteSpace: "pre-wrap",
    wordBreak: "break-word",
  };
  if (el.type === "image") return <div style={{ ...box, overflow: "visible" }}><img src={el.src} draggable={false} style={{ width: "100%", height: "100%", objectFit: "fill", display: "block" }} /></div>;
  return (
    <div style={box}>
      {editing ? (
        <textarea
          autoFocus
          value={el.text}
          onChange={(e) => onText?.(e.target.value)}
          onBlur={onBlur}
          onPointerDown={(e) => e.stopPropagation()}
          onFocus={(e) => e.target.setSelectionRange(e.target.value.length, e.target.value.length)}
          style={{ ...txt, background: "transparent", border: "none", outline: "none", resize: "none", height: "100%", overflow: "hidden", display: "block" }}
        />
      ) : (
        <div style={txt}>{el.text}</div>
      )}
    </div>
  );
}

function SlideStatic({ slide, scale }: { slide: Slide; scale: number }) {
  return (
    <div style={{ width: SW * scale, height: SH * scale, position: "relative", overflow: "hidden" }}>
      <div style={{ width: SW, height: SH, background: slide.bg, transform: `scale(${scale})`, transformOrigin: "0 0", position: "absolute", left: 0, top: 0, overflow: "hidden" }}>
        {slide.els.map((e) => (
          <ElView key={e.id} el={e} />
        ))}
      </div>
    </div>
  );
}

function PresentMode({ slides, start, onExit }: { slides: Slide[]; start: number; onExit: () => void }) {
  const [i, setI] = useState(start);
  const [size, setSize] = useState({ w: window.innerWidth, h: window.innerHeight });
  useEffect(() => {
    document.documentElement.requestFullscreen?.().catch(() => undefined);
    const rs = () => setSize({ w: window.innerWidth, h: window.innerHeight });
    const key = (e: KeyboardEvent) => {
      if (e.key === "Escape") onExit();
      else if (["ArrowRight", "ArrowDown", " ", "PageDown", "Enter"].includes(e.key)) setI((x) => Math.min(slides.length - 1, x + 1));
      else if (["ArrowLeft", "ArrowUp", "PageUp", "Backspace"].includes(e.key)) setI((x) => Math.max(0, x - 1));
      else if (e.key === "Home") setI(0);
      else if (e.key === "End") setI(slides.length - 1);
    };
    const fs = () => !document.fullscreenElement && onExit();
    window.addEventListener("resize", rs);
    window.addEventListener("keydown", key);
    document.addEventListener("fullscreenchange", fs);
    return () => {
      window.removeEventListener("resize", rs);
      window.removeEventListener("keydown", key);
      document.removeEventListener("fullscreenchange", fs);
      if (document.fullscreenElement) document.exitFullscreen?.().catch(() => undefined);
    };
  }, [slides.length, onExit]);
  const scale = Math.min(size.w / SW, size.h / SH);
  return (
    <div className="fixed inset-0 z-[100] bg-black flex items-center justify-center group" onClick={() => setI((x) => Math.min(slides.length - 1, x + 1))}>
      <div key={i} className="fade-in">
        <SlideStatic slide={slides[i]} scale={scale} />
      </div>
      <div className="absolute bottom-4 left-1/2 -translate-x-1/2 bg-black/60 text-white text-sm rounded-full px-4 py-1.5 opacity-0 group-hover:opacity-100 transition flex items-center gap-3" onClick={(e) => e.stopPropagation()}>
        <button onClick={() => setI((x) => Math.max(0, x - 1))} className="px-2">◀</button>
        {i + 1} / {slides.length}
        <button onClick={() => setI((x) => Math.min(slides.length - 1, x + 1))} className="px-2">▶</button>
        <button onClick={onExit} className="px-2 text-red-300">Выход</button>
      </div>
    </div>
  );
}

type Handle = "nw" | "n" | "ne" | "e" | "se" | "s" | "sw" | "w";
const HANDLES: { h: Handle; x: number; y: number; c: string }[] = [
  { h: "nw", x: 0, y: 0, c: "nwse-resize" },
  { h: "n", x: 0.5, y: 0, c: "ns-resize" },
  { h: "ne", x: 1, y: 0, c: "nesw-resize" },
  { h: "e", x: 1, y: 0.5, c: "ew-resize" },
  { h: "se", x: 1, y: 1, c: "nwse-resize" },
  { h: "s", x: 0.5, y: 1, c: "ns-resize" },
  { h: "sw", x: 0, y: 1, c: "nesw-resize" },
  { h: "w", x: 0, y: 0.5, c: "ew-resize" },
];

const PPT_SHAPE: Record<ShapeKind, string> = { rect: "rect", round: "roundRect", ellipse: "ellipse", triangle: "triangle", arrow: "rightArrow" };
const hex6 = (c: string) => c.replace("#", "").toUpperCase();

export default function SlidesEditor({ active }: { active: boolean }) {
  const h = useHistory<Deck>(initialDeck);
  const deck = h.state;
  const [cur, setCur] = useState(0);
  const [selId, setSelId] = useState<string | null>(null);
  const [editId, setEditId] = useState<string | null>(null);
  const [name, setName] = useState("Презентация");
  const [present, setPresent] = useState(false);
  const [toast, setToast] = useState<string | null>(null);
  const [menu, setMenu] = useState<null | "layout" | "theme" | "shape">(null);
  const [dragIdx, setDragIdx] = useState<number | null>(null);
  const area = useRef<HTMLDivElement>(null);
  const [areaSize, setAreaSize] = useState({ w: 800, h: 500 });
  const clip = useRef<El | null>(null);
  const op = useRef<{ mode: "move" | Handle; sx: number; sy: number; o: { x: number; y: number; w: number; h: number } } | null>(null);

  const slide = deck.slides[Math.min(cur, deck.slides.length - 1)];
  const sel = slide.els.find((e) => e.id === selId) || null;
  const scale = Math.max(0.2, Math.min((areaSize.w - 56) / SW, (areaSize.h - 56) / SH));

  const say = (m: string) => {
    setToast(m);
    setTimeout(() => setToast(null), 2500);
  };

  useEffect(() => {
    const el = area.current;
    if (!el) return;
    const ro = new ResizeObserver(() => setAreaSize({ w: el.clientWidth, h: el.clientHeight }));
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  useEffect(() => {
    const t = setTimeout(() => {
      try {
        localStorage.setItem(STORE, JSON.stringify({ deck }));
      } catch {
        /* too big */
      }
    }, 800);
    return () => clearTimeout(t);
  }, [deck]);

  const updSlides = useCallback((f: (s: Slide[]) => Slide[], record = true) => h.set((d) => ({ ...d, slides: f(d.slides) }), record), [h]);
  const updSlide = (f: (s: Slide) => Slide, record = true) => updSlides((ss) => ss.map((s, i) => (i === cur ? f(s) : s)), record);
  const updEl = (id: string, p: Partial<El>, record = true) => updSlide((s) => ({ ...s, els: s.els.map((e) => (e.id === id ? { ...e, ...p } : e)) }), record);
  const patchSel = (p: Partial<El>) => sel && updEl(sel.id, p);

  const addEl = (e: El) => {
    updSlide((s) => ({ ...s, els: [...s.els, e] }));
    setSelId(e.id);
  };
  const th = deck.theme;
  const addText = () => {
    const e = mk({ text: "Новый текст", x: 300, y: 220, w: 360, h: 70, fs: 30 }, th);
    addEl(e);
    setEditId(e.id);
  };
  const addShape = (shape: ShapeKind) => {
    addEl(mk({ type: "shape", shape, x: 380, y: 190, w: 200, h: shape === "arrow" ? 100 : 160, fill: th.accent, stroke: th.accent, color: "#ffffff", align: "center", valign: "middle" }, th));
    setMenu(null);
  };
  const addImage = async () => {
    const [f] = await pickFile("image/*");
    if (!f) return;
    const src = await readAsDataURL(f);
    const img = await loadImage(src);
    const k = Math.min(1, 560 / img.naturalWidth, 380 / img.naturalHeight);
    const w = img.naturalWidth * k, hh = img.naturalHeight * k;
    addEl(mk({ type: "image", src, x: (SW - w) / 2, y: (SH - hh) / 2, w, h: hh }, th));
  };
  const delEl = () => {
    if (!sel) return;
    updSlide((s) => ({ ...s, els: s.els.filter((e) => e.id !== sel.id) }));
    setSelId(null);
  };
  const dupEl = (src: El | null = sel) => {
    if (!src) return;
    addEl({ ...src, id: uid(), x: src.x + 20, y: src.y + 20 });
  };
  const layer = (front: boolean) => {
    if (!sel) return;
    updSlide((s) => ({ ...s, els: front ? [...s.els.filter((e) => e.id !== sel.id), sel] : [sel, ...s.els.filter((e) => e.id !== sel.id)] }));
  };

  const addSlide = (key: LayoutKey) => {
    const s = newSlide(key, th);
    updSlides((ss) => [...ss.slice(0, cur + 1), s, ...ss.slice(cur + 1)]);
    setCur(cur + 1);
    setSelId(null);
    setMenu(null);
  };
  const dupSlide = () => {
    const s: Slide = { ...slide, id: uid(), els: slide.els.map((e) => ({ ...e, id: uid() })) };
    updSlides((ss) => [...ss.slice(0, cur + 1), s, ...ss.slice(cur + 1)]);
    setCur(cur + 1);
  };
  const delSlide = (i = cur) => {
    if (deck.slides.length < 2) return say("Нельзя удалить единственный слайд");
    updSlides((ss) => ss.filter((_, j) => j !== i));
    setCur(Math.max(0, i >= cur ? Math.min(cur, deck.slides.length - 2) : cur - 1));
    setSelId(null);
  };
  const moveSlide = (from: number, to: number) => {
    if (from === to) return;
    updSlides((ss) => {
      const a = [...ss];
      const [m] = a.splice(from, 1);
      a.splice(to, 0, m);
      return a;
    });
    setCur(to);
  };

  const applyTheme = (t: Theme) => {
    const old = deck.theme;
    const m = (c: string, from: string, to: string) => (c.toLowerCase() === from.toLowerCase() ? to : c);
    h.set(() => ({
      theme: t,
      slides: deck.slides.map((s) => ({
        ...s,
        bg: m(s.bg, old.bg, t.bg),
        els: s.els.map((e) => ({
          ...e,
          color: m(m(m(e.color, old.text, t.text), old.muted, t.muted), old.accent, t.accent),
          fill: m(m(m(e.fill, old.accent, t.accent), old.muted, t.muted), old.text, t.text),
          stroke: m(m(m(e.stroke, old.accent, t.accent), old.muted, t.muted), old.text, t.text),
        })),
      })),
    }));
    setMenu(null);
  };

  // ----- pointer interaction -----
  const toSlide = (e: React.PointerEvent) => ({ x: e.clientX / scale, y: e.clientY / scale });
  const startOp = (e: React.PointerEvent, el: El, mode: "move" | Handle) => {
    e.stopPropagation();
    setSelId(el.id);
    setMenu(null);
    if (editId === el.id) return;
    setEditId(null);
    h.set((d) => ({ ...d }), true);
    const p = toSlide(e);
    op.current = { mode, sx: p.x, sy: p.y, o: { x: el.x, y: el.y, w: el.w, h: el.h } };
    (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
  };
  const moveOp = (e: React.PointerEvent, id: string) => {
    const o = op.current;
    if (!o) return;
    const p = toSlide(e);
    const dx = p.x - o.sx, dy = p.y - o.sy;
    let { x, y, w, h: hh } = o.o;
    if (o.mode === "move") {
      x += dx;
      y += dy;
    } else {
      if (o.mode.includes("e")) w = Math.max(20, o.o.w + dx);
      if (o.mode.includes("s")) hh = Math.max(20, o.o.h + dy);
      if (o.mode.includes("w")) {
        w = Math.max(20, o.o.w - dx);
        x = o.o.x + o.o.w - w;
      }
      if (o.mode.includes("n")) {
        hh = Math.max(20, o.o.h - dy);
        y = o.o.y + o.o.h - hh;
      }
    }
    updEl(id, { x: Math.round(x), y: Math.round(y), w: Math.round(w), h: Math.round(hh) }, false);
  };
  const endOp = () => (op.current = null);

  useEffect(() => {
    if (!active || present) return;
    const k = (e: KeyboardEvent) => {
      const t = e.target as HTMLElement;
      if (t.tagName === "INPUT" || t.tagName === "TEXTAREA" || t.tagName === "SELECT" || editId) return;
      const mod = e.ctrlKey || e.metaKey;
      const l = e.key.toLowerCase();
      if (mod && l === "z") { e.preventDefault(); e.shiftKey ? h.redo() : h.undo(); }
      else if (mod && l === "y") { e.preventDefault(); h.redo(); }
      else if (mod && l === "d") { e.preventDefault(); dupEl(); }
      else if (mod && l === "c" && sel) clip.current = sel;
      else if (mod && l === "v" && clip.current) { e.preventDefault(); dupEl(clip.current); }
      else if ((e.key === "Delete" || e.key === "Backspace") && sel) { e.preventDefault(); delEl(); }
      else if (e.key === "Enter" && sel && sel.type !== "image") { e.preventDefault(); setEditId(sel.id); }
      else if (e.key === "Escape") { setSelId(null); setMenu(null); }
      else if (sel && e.key.startsWith("Arrow")) {
        e.preventDefault();
        const d = e.shiftKey ? 10 : 1;
        updEl(sel.id, { x: sel.x + (e.key === "ArrowRight" ? d : e.key === "ArrowLeft" ? -d : 0), y: sel.y + (e.key === "ArrowDown" ? d : e.key === "ArrowUp" ? -d : 0) });
      } else if (!sel && e.key === "ArrowDown") setCur((c) => Math.min(deck.slides.length - 1, c + 1));
      else if (!sel && e.key === "ArrowUp") setCur((c) => Math.max(0, c - 1));
    };
    window.addEventListener("keydown", k);
    return () => window.removeEventListener("keydown", k);
  });

  // ----- export / import -----
  const exportPptx = async () => {
    try {
      const pptx = new PptxGenJS();
      pptx.layout = "LAYOUT_16x9";
      pptx.title = name;
      const k = 10 / SW;
      deck.slides.forEach((s) => {
        const sl = pptx.addSlide();
        sl.background = { color: hex6(s.bg) };
        if (s.notes) sl.addNotes(s.notes);
        s.els.forEach((e) => {
          const pos = { x: e.x * k, y: e.y * k, w: e.w * k, h: e.h * k };
          if (e.type === "image" && e.src) {
            sl.addImage({ data: e.src.replace(/^data:/, ""), ...pos });
            return;
          }
          const shapeName = e.type === "shape" ? PPT_SHAPE[e.shape || "rect"] : "rect";
          sl.addText(e.text || " ", {
            ...pos,
            shape: shapeName as never,
            fontFace: e.font,
            fontSize: Math.round(e.fs * 0.75),
            color: hex6(e.color),
            bold: e.bold,
            italic: e.italic,
            underline: e.underline ? { style: "sng" } : undefined,
            align: e.align,
            valign: e.valign === "middle" ? "middle" : e.valign,
            margin: 4,
            fill: e.fill ? { color: hex6(e.fill) } : undefined,
            line: e.sw > 0 && e.stroke ? { color: hex6(e.stroke), width: e.sw * 0.75 } : { type: "none" } as never,
          });
        });
      });
      const blob = (await pptx.write({ outputType: "blob" })) as Blob;
      download(blob, (name || "Презентация") + ".pptx");
      say("Презентация сохранена в PPTX");
    } catch (e) {
      say("Ошибка экспорта: " + (e as Error).message);
    }
  };

  const importPptx = async () => {
    const [f] = await pickFile(".pptx");
    if (!f) return;
    try {
      const zip = await JSZip.loadAsync(await f.arrayBuffer());
      const parse = async (p: string) => new DOMParser().parseFromString(await zip.file(p)!.async("string"), "application/xml");
      const pres = await parse("ppt/presentation.xml");
      const sz = pres.getElementsByTagName("p:sldSz")[0];
      const cx = +(sz?.getAttribute("cx") || 9144000);
      const k = SW / cx;
      const files = Object.keys(zip.files).filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n)).sort((a, b) => parseInt(a.match(/(\d+)\.xml/)![1]) - parseInt(b.match(/(\d+)\.xml/)![1]));
      const slides: Slide[] = [];
      for (const fn of files) {
        const doc = await parse(fn);
        const relsPath = fn.replace("slides/", "slides/_rels/") + ".rels";
        const rels: Record<string, string> = {};
        if (zip.file(relsPath)) {
          const rd = await parse(relsPath);
          Array.from(rd.getElementsByTagName("Relationship")).forEach((r) => (rels[r.getAttribute("Id")!] = r.getAttribute("Target")!));
        }
        let bg = "#ffffff";
        const bgEl = doc.getElementsByTagName("p:bg")[0]?.getElementsByTagName("a:srgbClr")[0];
        if (bgEl) bg = "#" + bgEl.getAttribute("val");
        const els: El[] = [];
        const geom = (node: Element, idx: number) => {
          const xf = node.getElementsByTagName("a:xfrm")[0];
          const off = xf?.getElementsByTagName("a:off")[0];
          const ext = xf?.getElementsByTagName("a:ext")[0];
          if (off && ext) return { x: +off.getAttribute("x")! * k, y: +off.getAttribute("y")! * k, w: +ext.getAttribute("cx")! * k, h: +ext.getAttribute("cy")! * k };
          return idx === 0 ? { x: 60, y: 40, w: 840, h: 100 } : { x: 60, y: 160, w: 840, h: 330 };
        };
        const dth = deck.theme;
        const sps = Array.from(doc.getElementsByTagName("p:sp"));
        sps.forEach((sp, idx) => {
          const g = geom(sp, idx);
          const paras = Array.from(sp.getElementsByTagName("a:p")).map((p) => Array.from(p.getElementsByTagName("a:t")).map((t) => t.textContent).join(""));
          const text = paras.join("\n").trim();
          const rpr = sp.getElementsByTagName("a:rPr")[0];
          const spPr = sp.getElementsByTagName("p:spPr")[0];
          const fillEl = Array.from(spPr?.children || []).find((c) => c.tagName === "a:solidFill")?.getElementsByTagName("a:srgbClr")[0];
          const geo = spPr?.getElementsByTagName("a:prstGeom")[0]?.getAttribute("prst");
          const colorEl = rpr?.getElementsByTagName("a:solidFill")[0]?.getElementsByTagName("a:srgbClr")[0];
          const algn = sp.getElementsByTagName("a:pPr")[0]?.getAttribute("algn");
          if (!text && !fillEl) return;
          els.push(
            mk({
              type: fillEl || (geo && geo !== "rect") ? "shape" : "text",
              shape: geo === "ellipse" ? "ellipse" : geo === "roundRect" ? "round" : geo === "triangle" ? "triangle" : "rect",
              ...g,
              text,
              fs: rpr?.getAttribute("sz") ? Math.round((+rpr.getAttribute("sz")! / 100) * 1.333 * (SW / 960)) : idx === 0 ? 40 : 24,
              bold: rpr?.getAttribute("b") === "1",
              italic: rpr?.getAttribute("i") === "1",
              underline: rpr?.getAttribute("u") === "sng",
              color: colorEl ? "#" + colorEl.getAttribute("val") : "#222222",
              fill: fillEl ? "#" + fillEl.getAttribute("val") : "",
              align: algn === "ctr" ? "center" : algn === "r" ? "right" : "left",
              valign: fillEl ? "middle" : "top",
            }, dth)
          );
        });
        const pics = Array.from(doc.getElementsByTagName("p:pic"));
        for (let i = 0; i < pics.length; i++) {
          const blip = pics[i].getElementsByTagName("a:blip")[0];
          const id = blip?.getAttribute("r:embed");
          const target = id && rels[id];
          if (!target) continue;
          const path = "ppt/" + target.replace("../", "");
          const file = zip.file(path);
          if (!file) continue;
          const ext = path.split(".").pop()!.toLowerCase();
          const mime = ext === "jpg" || ext === "jpeg" ? "image/jpeg" : ext === "png" ? "image/png" : ext === "gif" ? "image/gif" : ext === "svg" ? "image/svg+xml" : "";
          if (!mime) continue;
          els.push(mk({ type: "image", src: `data:${mime};base64,${await file.async("base64")}`, ...geom(pics[i], 1) }, dth));
        }
        slides.push({ id: uid(), bg, els, notes: "" });
      }
      if (!slides.length) throw new Error("слайды не найдены");
      h.reset({ slides, theme: { ...deck.theme, bg: slides[0].bg } });
      setCur(0);
      setSelId(null);
      setName(baseName(f.name));
      say(`Импортировано слайдов: ${slides.length}`);
    } catch (e) {
      say("Не удалось открыть PPTX: " + (e as Error).message);
    }
  };

  const textual = sel && sel.type !== "image";
  const stopMenu = () => setMenu(null);

  return (
    <div className="h-full flex flex-col bg-slate-100" onPointerDown={() => menu && stopMenu()}>
      <div className="bg-white border-b border-slate-200 px-4 py-2 flex flex-wrap items-center gap-2">
        <div className="h-9 w-9 rounded-lg bg-orange-500 text-white flex items-center justify-center"><Presentation size={20} /></div>
        <input value={name} onChange={(e) => setName(e.target.value)} className="text-base font-semibold text-slate-800 bg-transparent border border-transparent hover:border-slate-300 focus:border-orange-400 rounded px-2 h-8 w-56 outline-none" />
        <div className="flex-1" />
        <Btn onClick={importPptx} title="Открыть PPTX"><FolderOpen size={16} /> Открыть</Btn>
        <Btn onClick={() => setPresent(true)} title="Показ слайдов"><Play size={16} /> Показ</Btn>
        <PrimaryBtn color="bg-orange-500 hover:bg-orange-600" onClick={exportPptx}><Download size={16} /> Скачать PPTX</PrimaryBtn>
      </div>

      <div className="bg-white border-b border-slate-200 px-3 py-1.5 flex flex-wrap items-center gap-0.5 relative">
        <Btn disabled={!h.canUndo} onClick={h.undo} title="Отменить"><Undo2 size={16} /></Btn>
        <Btn disabled={!h.canRedo} onClick={h.redo} title="Повторить"><Redo2 size={16} /></Btn>
        <Sep />
        <div className="relative" onPointerDown={(e) => e.stopPropagation()}>
          <Btn onClick={() => setMenu(menu === "layout" ? null : "layout")} title="Новый слайд"><Plus size={16} /> Слайд</Btn>
          {menu === "layout" && (
            <div className="absolute z-30 top-9 left-0 bg-white border border-slate-200 shadow-xl rounded-lg py-1 w-52 fade-in">
              {LAYOUTS.map((l) => (
                <button key={l.key} onClick={() => addSlide(l.key)} className="w-full text-left px-3 py-1.5 text-sm hover:bg-orange-50">{l.label}</button>
              ))}
            </div>
          )}
        </div>
        <Sep />
        <Btn title="Текстовый блок" onClick={addText}><Type size={16} /> Текст</Btn>
        <div className="relative" onPointerDown={(e) => e.stopPropagation()}>
          <Btn title="Фигура" onClick={() => setMenu(menu === "shape" ? null : "shape")}><Square size={16} /> Фигура</Btn>
          {menu === "shape" && (
            <div className="absolute z-30 top-9 left-0 bg-white border border-slate-200 shadow-xl rounded-lg p-1.5 flex gap-1 fade-in">
              <Btn title="Прямоугольник" onClick={() => addShape("rect")}><Square size={18} /></Btn>
              <Btn title="Скруглённый" onClick={() => addShape("round")}><RectangleHorizontal size={18} /></Btn>
              <Btn title="Эллипс" onClick={() => addShape("ellipse")}><Circle size={18} /></Btn>
              <Btn title="Треугольник" onClick={() => addShape("triangle")}><Triangle size={18} /></Btn>
              <Btn title="Стрелка" onClick={() => addShape("arrow")}><ArrowRight size={18} /></Btn>
            </div>
          )}
        </div>
        <Btn title="Изображение" onClick={addImage}><ImagePlus size={16} /> Картинка</Btn>
        <Sep />
        <div className="relative" onPointerDown={(e) => e.stopPropagation()}>
          <Btn title="Тема оформления" onClick={() => setMenu(menu === "theme" ? null : "theme")}><Palette size={16} /> Тема</Btn>
          {menu === "theme" && (
            <div className="absolute z-30 top-9 left-0 bg-white border border-slate-200 shadow-xl rounded-lg p-2 grid grid-cols-2 gap-2 w-64 fade-in">
              {THEMES.map((t) => (
                <button key={t.name} onClick={() => applyTheme(t)} className="rounded-md border border-slate-200 hover:border-orange-400 p-1.5 text-left">
                  <div className="h-10 rounded flex items-center justify-center text-xs font-bold" style={{ background: t.bg, color: t.text }}>
                    Aa <span className="ml-2 w-3 h-3 rounded-full" style={{ background: t.accent }} />
                  </div>
                  <div className="text-xs mt-1 text-slate-700">{t.name}</div>
                </button>
              ))}
            </div>
          )}
        </div>
        <ColorPick title="Фон слайда" value={slide.bg} onChange={(v) => updSlide((s) => ({ ...s, bg: v }), false)} icon={<PaintBucket size={15} />} />

        {textual && sel && (
          <>
            <Sep />
            <Select width="w-32" title="Шрифт" value={FONTS.includes(sel.font) ? sel.font : "Arial"} onChange={(v) => patchSel({ font: v })} options={FONTS.map((f) => ({ value: f, label: f }))} />
            <input type="number" min={8} max={200} value={sel.fs} onChange={(e) => patchSel({ fs: Math.max(6, +e.target.value || 6) })} title="Размер шрифта" className="h-8 w-16 border border-slate-300 rounded-md px-1.5 text-sm" />
            <Btn accent="orange" active={sel.bold} title="Жирный" onClick={() => patchSel({ bold: !sel.bold })}><Bold size={16} /></Btn>
            <Btn accent="orange" active={sel.italic} title="Курсив" onClick={() => patchSel({ italic: !sel.italic })}><Italic size={16} /></Btn>
            <Btn accent="orange" active={sel.underline} title="Подчёркнутый" onClick={() => patchSel({ underline: !sel.underline })}><Underline size={16} /></Btn>
            <ColorPick title="Цвет текста" value={sel.color} onChange={(v) => patchSel({ color: v })} icon={<Type size={15} />} />
            <Btn accent="orange" active={sel.align === "left"} onClick={() => patchSel({ align: "left" })}><AlignLeft size={16} /></Btn>
            <Btn accent="orange" active={sel.align === "center"} onClick={() => patchSel({ align: "center" })}><AlignCenter size={16} /></Btn>
            <Btn accent="orange" active={sel.align === "right"} onClick={() => patchSel({ align: "right" })}><AlignRight size={16} /></Btn>
            <Select width="w-24" title="Выравнивание по вертикали" value={sel.valign} onChange={(v) => patchSel({ valign: v as El["valign"] })} options={[{ value: "top", label: "Сверху" }, { value: "middle", label: "Центр" }, { value: "bottom", label: "Снизу" }]} />
          </>
        )}
        {textual && sel && (
          <>
            <ColorPick title="Заливка" value={sel.fill || "#fde68a"} onChange={(v) => patchSel({ fill: v })} icon={<PaintBucket size={15} />} />
            <Btn title="Без заливки" onClick={() => patchSel({ fill: "" })}><Slash size={14} /></Btn>
            <ColorPick title="Цвет контура" value={sel.stroke} onChange={(v) => patchSel({ stroke: v, sw: sel.sw || 2 })} icon={<Square size={14} />} />
            <input type="number" min={0} max={30} value={sel.sw} onChange={(e) => patchSel({ sw: Math.max(0, +e.target.value) })} title="Толщина контура" className="h-8 w-14 border border-slate-300 rounded-md px-1.5 text-sm" />
          </>
        )}
        {sel && (
          <>
            <Sep />
            <Btn title="На передний план" onClick={() => layer(true)}><BringToFront size={16} /></Btn>
            <Btn title="На задний план" onClick={() => layer(false)}><SendToBack size={16} /></Btn>
            <Btn title="Дублировать (Ctrl+D)" onClick={() => dupEl()}><Copy size={16} /></Btn>
            <Btn title="Удалить (Del)" onClick={delEl}><Trash2 size={16} className="text-rose-600" /></Btn>
          </>
        )}
      </div>

      <div className="flex-1 flex min-h-0">
        <div className="w-52 bg-slate-200/70 border-r border-slate-300 overflow-y-auto p-3 space-y-3 shrink-0">
          {deck.slides.map((s, i) => (
            <div
              key={s.id}
              draggable
              onDragStart={() => setDragIdx(i)}
              onDragOver={(e) => e.preventDefault()}
              onDrop={() => { if (dragIdx !== null) moveSlide(dragIdx, i); setDragIdx(null); }}
              onClick={() => { setCur(i); setSelId(null); setEditId(null); }}
              className="flex gap-2 items-start cursor-pointer group"
            >
              <span className={cn("text-xs w-4 pt-1 text-right", i === cur ? "text-orange-600 font-bold" : "text-slate-500")}>{i + 1}</span>
              <div className={cn("relative rounded-sm overflow-hidden ring-2 shadow", i === cur ? "ring-orange-500" : "ring-transparent group-hover:ring-slate-400")}>
                <SlideStatic slide={s} scale={0.16} />
                <button onClick={(e) => { e.stopPropagation(); delSlide(i); }} title="Удалить слайд" className="absolute top-1 right-1 bg-white/90 rounded p-0.5 text-slate-500 hover:text-rose-600 opacity-0 group-hover:opacity-100"><X size={12} /></button>
              </div>
            </div>
          ))}
          <div className="flex gap-1">
            <Btn className="flex-1 border border-slate-300 bg-white" onClick={() => addSlide("content")}><Plus size={14} /> Слайд</Btn>
            <Btn className="border border-slate-300 bg-white" title="Дублировать слайд" onClick={dupSlide}><Copy size={14} /></Btn>
          </div>
        </div>

        <div className="flex-1 flex flex-col min-w-0">
          <div ref={area} className="flex-1 overflow-hidden flex items-center justify-center" onPointerDown={() => { setSelId(null); setEditId(null); }}>
            <div className="shadow-2xl ring-1 ring-black/10" style={{ width: SW * scale, height: SH * scale, position: "relative", overflow: "hidden" }} onPointerDown={(e) => e.stopPropagation()} >
              <div
                onPointerDown={() => { setSelId(null); setEditId(null); }}
                style={{ width: SW, height: SH, background: slide.bg, transform: `scale(${scale})`, transformOrigin: "0 0", position: "absolute", left: 0, top: 0 }}
              >
                {slide.els.map((e) => {
                  const isSel = e.id === selId;
                  return (
                    <div key={e.id}>
                      <ElView el={e} editing={editId === e.id} onText={(t) => updEl(e.id, { text: t }, false)} onBlur={() => setEditId(null)} />
                      <div
                        onPointerDown={(ev) => startOp(ev, e, "move")}
                        onPointerMove={(ev) => moveOp(ev, e.id)}
                        onPointerUp={endOp}
                        onDoubleClick={() => e.type !== "image" && setEditId(e.id)}
                        style={{ position: "absolute", left: e.x, top: e.y, width: e.w, height: e.h, cursor: "move", pointerEvents: editId === e.id ? "none" : "auto", outline: isSel ? `${2 / scale}px solid #f97316` : undefined, boxSizing: "border-box" }}
                        className={cn(!isSel && "hover:outline hover:outline-orange-300")}
                      >
                        {isSel && editId !== e.id &&
                          HANDLES.map((hd) => (
                            <span
                              key={hd.h}
                              onPointerDown={(ev) => startOp(ev, e, hd.h)}
                              onPointerMove={(ev) => moveOp(ev, e.id)}
                              onPointerUp={endOp}
                              style={{ position: "absolute", left: `${hd.x * 100}%`, top: `${hd.y * 100}%`, width: 12 / scale, height: 12 / scale, marginLeft: -6 / scale, marginTop: -6 / scale, background: "#fff", border: `${2 / scale}px solid #f97316`, borderRadius: 2, cursor: hd.c }}
                            />
                          ))}
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          </div>
          <div className="h-20 bg-white border-t border-slate-200 p-2 shrink-0">
            <textarea
              value={slide.notes}
              onChange={(e) => updSlide((s) => ({ ...s, notes: e.target.value }), false)}
              placeholder="Заметки докладчика…"
              className="w-full h-full resize-none text-sm border border-slate-200 rounded-md p-2 outline-none focus:border-orange-400"
            />
          </div>
        </div>
      </div>
      <div className="bg-white border-t border-slate-200 px-4 h-8 flex items-center text-xs text-slate-500 gap-4">
        <span>Слайд {cur + 1} из {deck.slides.length}</span>
        <span>Двойной щелчок — редактирование текста · Delete — удалить · Ctrl+D — дублировать · стрелки — сдвиг</span>
        <span className="ml-auto text-emerald-600">● Автосохранение</span>
      </div>
      {present && <PresentMode slides={deck.slides} start={cur} onExit={() => setPresent(false)} />}
      <Toast msg={toast} />
    </div>
  );
}
