import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  AlignVerticalJustifyCenter,
  AlignVerticalJustifyEnd,
  AlignVerticalJustifyStart,
  ArrowDown,
  ArrowRight,
  ArrowUp,
  Baseline,
  Bold,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  Circle,
  Copy,
  Diamond,
  Download,
  FilePlus2,
  FolderOpen,
  ImagePlus,
  Italic,
  Minus,
  Palette,
  PaintBucket,
  PenLine,
  Play,
  Plus,
  Presentation,
  Printer,
  Redo2,
  Square,
  Star,
  Trash2,
  Triangle,
  Type,
  Underline,
  Undo2,
  X,
} from "lucide-react";
import { Btn, ColorMenu, Dropdown, MenuItem, MenuSep, Select, Sep, TBtn, Toast, useToast } from "@/components/ui";
import { useUndo } from "@/lib/useUndo";
import { baseName, clamp, downloadBlob, imageFileToDataURL, lsGet, lsSet, pickFile, printHtml, uid } from "@/lib/files";
import {
  bgCss,
  cloneSlide,
  deckHtml,
  demoDeck,
  ElView,
  LAYOUTS,
  makeSlide,
  newEl,
  ScaledSlide,
  SH,
  SHAPE_TYPES,
  SLIDE_FONTS,
  SW,
  TEXT_TYPES,
  textStyle,
  THEMES,
  type Deck,
  type El,
  type ElType,
  type Layout,
  type Slide,
  type Theme,
} from "@/lib/slides";
import type { Incoming } from "@/App";

const LS_KEY = "office.slides.v1";

function loadInitial(): { deck: Deck; title: string } {
  const s = lsGet<{ deck: Deck; title: string } | null>(LS_KEY, null);
  return s?.deck?.slides?.length ? s : { deck: demoDeck(), title: "Презентация" };
}

/* ───────────── Редактор текста на слайде ───────────── */
function TextEditor({ el, onCommit }: { el: El; onCommit: (t: string) => void }) {
  const [v, setV] = useState(el.text ?? "");
  const ref = useRef<HTMLTextAreaElement>(null);
  const fit = () => {
    const t = ref.current;
    if (t) {
      t.style.height = "0px";
      t.style.height = t.scrollHeight + "px";
    }
  };
  useEffect(() => {
    ref.current?.focus();
    ref.current?.select();
  }, []);
  useLayoutEffect(fit, [v]);
  const setCaret = (pos: number) =>
    requestAnimationFrame(() => {
      ref.current?.setSelectionRange(pos, pos);
    });
  return (
    <textarea
      ref={ref}
      value={v}
      onChange={(e) => setV(e.target.value)}
      onBlur={() => onCommit(v)}
      onPointerDown={(e) => e.stopPropagation()}
      onKeyDown={(e) => {
        e.stopPropagation();
        if (e.key === "Escape") {
          onCommit(v);
          return;
        }
        if (e.key === "Enter" && !e.shiftKey && !e.ctrlKey) {
          const t = e.currentTarget;
          const pos = t.selectionStart;
          const before = v.slice(0, pos);
          const ls = before.lastIndexOf("\n") + 1;
          const line = before.slice(ls);
          if (line.startsWith("• ")) {
            e.preventDefault();
            if (line.trim() === "•") {
              setV(v.slice(0, ls) + v.slice(pos));
              setCaret(ls);
            } else {
              setV(v.slice(0, pos) + "\n• " + v.slice(t.selectionEnd));
              setCaret(pos + 3);
            }
          }
        }
      }}
      style={{
        ...textStyle(el),
        width: "100%",
        display: "block",
        background: "transparent",
        border: 0,
        outline: "none",
        resize: "none",
        overflow: "hidden",
        padding: 0,
        margin: 0,
      }}
    />
  );
}

/* ───────────── Рамка выделения ───────────── */
const CURSORS: Record<string, string> = { nw: "nwse-resize", se: "nwse-resize", ne: "nesw-resize", sw: "nesw-resize", n: "ns-resize", s: "ns-resize", e: "ew-resize", w: "ew-resize" };
function Selection({ el, scale, handles }: { el: El; scale: number; handles: boolean }) {
  const hs = 11 / scale;
  const bw = 1.5 / scale;
  const isLine = el.type === "line" || el.type === "arrow";
  const pts: [string, number, number][] = isLine
    ? [["w", 0, 0.5], ["e", 1, 0.5]]
    : [["nw", 0, 0], ["n", 0.5, 0], ["ne", 1, 0], ["e", 1, 0.5], ["se", 1, 1], ["s", 0.5, 1], ["sw", 0, 1], ["w", 0, 0.5]];
  return (
    <div
      style={{
        position: "absolute",
        left: el.x,
        top: el.y,
        width: el.w,
        height: el.h,
        transform: el.rot ? `rotate(${el.rot}deg)` : undefined,
        outline: `${bw}px solid #2563eb`,
        pointerEvents: "none",
      }}
    >
      {handles && (
        <>
          {pts.map(([k, fx, fy]) => (
            <div
              key={k}
              data-handle={k}
              style={{
                position: "absolute",
                left: `calc(${fx * 100}% - ${hs / 2}px)`,
                top: `calc(${fy * 100}% - ${hs / 2}px)`,
                width: hs,
                height: hs,
                background: "#fff",
                border: `${bw}px solid #2563eb`,
                borderRadius: 2 / scale,
                cursor: CURSORS[k],
                pointerEvents: "auto",
              }}
            />
          ))}
          {!isLine && (
            <>
              <div style={{ position: "absolute", left: "50%", top: -26 / scale, width: bw, height: 26 / scale, background: "#2563eb" }} />
              <div
                data-handle="rot"
                style={{
                  position: "absolute",
                  left: `calc(50% - ${hs / 2}px)`,
                  top: -26 / scale - hs / 2,
                  width: hs,
                  height: hs,
                  borderRadius: "50%",
                  background: "#2563eb",
                  cursor: "grab",
                  pointerEvents: "auto",
                }}
              />
            </>
          )}
        </>
      )}
    </div>
  );
}

/* ───────────── Показ слайдов ───────────── */
function Show({ deck, start, onClose }: { deck: Deck; start: number; onClose: () => void }) {
  const [i, setI] = useState(start);
  const [size, setSize] = useState({ w: window.innerWidth, h: window.innerHeight });
  const ref = useRef<HTMLDivElement>(null);
  const n = deck.slides.length;
  const next = useCallback(() => setI((x) => Math.min(n - 1, x + 1)), [n]);
  const prev = useCallback(() => setI((x) => Math.max(0, x - 1)), []);

  useEffect(() => {
    ref.current?.requestFullscreen?.().catch(() => undefined);
    const onFs = () => {
      if (!document.fullscreenElement) onClose();
    };
    const onResize = () => setSize({ w: window.innerWidth, h: window.innerHeight });
    document.addEventListener("fullscreenchange", onFs);
    window.addEventListener("resize", onResize);
    return () => {
      document.removeEventListener("fullscreenchange", onFs);
      window.removeEventListener("resize", onResize);
      if (document.fullscreenElement) document.exitFullscreen().catch(() => undefined);
    };
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    const h = (e: KeyboardEvent) => {
      if (["ArrowRight", "ArrowDown", " ", "PageDown", "Enter"].includes(e.key)) next();
      else if (["ArrowLeft", "ArrowUp", "PageUp", "Backspace"].includes(e.key)) prev();
      else if (e.key === "Home") setI(0);
      else if (e.key === "End") setI(n - 1);
      else if (e.key === "Escape") onClose();
      else return;
      e.preventDefault();
    };
    window.addEventListener("keydown", h);
    return () => window.removeEventListener("keydown", h);
  }, [next, prev, n, onClose]);

  const scale = Math.min(size.w / SW, size.h / SH);
  return (
    <div ref={ref} className="group fixed inset-0 z-[300] flex items-center justify-center bg-black" onClick={next}>
      <div key={i} className="show-fade">
        <ScaledSlide slide={deck.slides[i]} width={SW * scale} />
      </div>
      <div className="absolute bottom-4 left-1/2 flex -translate-x-1/2 items-center gap-2 rounded-full bg-black/60 px-3 py-1.5 text-sm text-white opacity-0 transition group-hover:opacity-100" onClick={(e) => e.stopPropagation()}>
        <button onClick={prev} className="rounded-full p-1 hover:bg-white/20"><ChevronLeft size={18} /></button>
        <span className="tabular-nums">{i + 1} / {n}</span>
        <button onClick={next} className="rounded-full p-1 hover:bg-white/20"><ChevronRight size={18} /></button>
        <button onClick={onClose} className="ml-2 rounded-full p-1 hover:bg-white/20" title="Выход (Esc)"><X size={18} /></button>
      </div>
    </div>
  );
}

/* ───────────── Панель свойств ───────────── */
function Section({ title, children }: { title: string; children: React.ReactNode }) {
  return (
    <div className="border-b border-slate-200 px-3 py-3">
      <div className="mb-2 text-[11px] font-semibold uppercase tracking-wide text-slate-400">{title}</div>
      <div className="space-y-2">{children}</div>
    </div>
  );
}
function Num({ label, value, onChange, min, max, step = 1 }: { label: string; value: number; onChange: (v: number) => void; min?: number; max?: number; step?: number }) {
  return (
    <label className="flex items-center gap-1.5 text-xs text-slate-500">
      <span className="w-4 shrink-0">{label}</span>
      <input
        type="number"
        value={Math.round(value * 10) / 10}
        min={min}
        max={max}
        step={step}
        onChange={(e) => {
          const v = parseFloat(e.target.value);
          if (!isNaN(v)) onChange(v);
        }}
        className="h-7 w-full min-w-0 rounded-md border border-slate-300 px-1.5 text-[13px] text-slate-800 outline-none focus:border-orange-500"
      />
    </label>
  );
}

/* ───────────── Главный компонент ───────────── */
export default function SlideEditor({ incoming }: { incoming: Incoming | null }) {
  const init = useMemo(loadInitial, []);
  const undo = useUndo<Deck>(init.deck);
  const deck = undo.state;
  const [title, setTitle] = useState(init.title);
  const [cur, setCur] = useState(0);
  const [selId, setSelId] = useState<string | null>(null);
  const [editId, setEditId] = useState<string | null>(null);
  const [showing, setShowing] = useState(false);
  const [scale, setScale] = useState(0.8);
  const [guides, setGuides] = useState({ v: false, h: false });
  const [dragOver, setDragOver] = useState<number | null>(null);
  const toast = useToast();

  const areaRef = useRef<HTMLDivElement>(null);
  const wrapRef = useRef<HTMLDivElement>(null);
  const boxRef = useRef<HTMLDivElement>(null);
  const clip = useRef<El[] | null>(null);
  const dragIdx = useRef(0);
  const editRef = useRef<string | null>(null);
  const handled = useRef(-1);
  editRef.current = editId;

  const ci = clamp(cur, 0, deck.slides.length - 1);
  const slide = deck.slides[ci];
  const theme: Theme = THEMES.find((t) => t.id === deck.themeId) ?? THEMES[0];
  const sel = slide.els.find((e) => e.id === selId) ?? null;

  useEffect(() => {
    const t = setTimeout(() => lsSet(LS_KEY, { deck, title }), 800);
    return () => clearTimeout(t);
  }, [deck, title]);

  useEffect(() => {
    const el = areaRef.current;
    if (!el) return;
    const ro = new ResizeObserver(() => {
      const w = el.clientWidth - 56;
      const h = el.clientHeight - 56;
      if (w > 0 && h > 0) setScale(clamp(Math.min(w / SW, h / SH), 0.2, 2));
    });
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  /* ───── обновления ───── */
  const setSlide = useCallback(
    (fn: (s: Slide) => Slide, record = true) => undo.set((d) => ({ ...d, slides: d.slides.map((s, i) => (i === ci ? fn(s) : s)) }), record),
    [undo, ci]
  );
  const setEl = useCallback(
    (id: string, patch: Partial<El>, record = true) => setSlide((s) => ({ ...s, els: s.els.map((e) => (e.id === id ? { ...e, ...patch } : e)) }), record),
    [setSlide]
  );
  const addEl = (el: El) => {
    setSlide((s) => ({ ...s, els: [...s.els, el] }));
    setSelId(el.id);
    setEditId(el.type === "text" ? el.id : null);
  };
  const delSel = () => {
    if (!sel) return;
    setSlide((s) => ({ ...s, els: s.els.filter((e) => e.id !== sel.id) }));
    setSelId(null);
  };
  const dupSel = () => {
    if (!sel) return;
    const c = { ...sel, id: uid(), x: sel.x + 20, y: sel.y + 20 };
    setSlide((s) => ({ ...s, els: [...s.els, c] }));
    setSelId(c.id);
  };
  const reorder = (to: "front" | "back" | "up" | "down") => {
    if (!sel) return;
    setSlide((s) => {
      const arr = [...s.els];
      const i = arr.findIndex((e) => e.id === sel.id);
      const [it] = arr.splice(i, 1);
      const j = to === "front" ? arr.length : to === "back" ? 0 : clamp(i + (to === "up" ? 1 : -1), 0, arr.length);
      arr.splice(j, 0, it);
      return { ...s, els: arr };
    });
  };

  /* ───── слайды ───── */
  const addSlide = (layout: Layout) => {
    const s = makeSlide(layout, theme);
    undo.set((d) => ({ ...d, slides: [...d.slides.slice(0, ci + 1), s, ...d.slides.slice(ci + 1)] }));
    setCur(ci + 1);
    setSelId(null);
  };
  const dupSlide = (i: number) => {
    undo.set((d) => ({ ...d, slides: [...d.slides.slice(0, i + 1), cloneSlide(d.slides[i]), ...d.slides.slice(i + 1)] }));
    setCur(i + 1);
  };
  const delSlide = (i: number) => {
    if (deck.slides.length < 2) return toast.show("Нельзя удалить единственный слайд");
    undo.set((d) => ({ ...d, slides: d.slides.filter((_, j) => j !== i) }));
    setCur(Math.max(0, Math.min(i, deck.slides.length - 2)));
    setSelId(null);
  };
  const moveSlide = (from: number, to: number) => {
    if (from === to) return;
    undo.set((d) => {
      const arr = [...d.slides];
      const [it] = arr.splice(from, 1);
      arr.splice(to, 0, it);
      return { ...d, slides: arr };
    });
    setCur(to);
  };

  const applyTheme = (t: Theme) =>
    undo.set((d) => {
      const old = THEMES.find((x) => x.id === d.themeId) ?? THEMES[0];
      const lc = (c?: string) => c?.toLowerCase();
      return {
        themeId: t.id,
        slides: d.slides.map((s) => ({
          ...s,
          bg: { ...t.bg },
          els: s.els.map((e) => ({
            ...e,
            color: lc(e.color) === old.fg ? t.fg : e.color,
            fill: lc(e.fill) === old.accent ? t.accent : e.fill,
            stroke: lc(e.stroke) === old.fg ? t.fg : lc(e.stroke) === old.accent ? t.accent : e.stroke,
          })),
        })),
      };
    });

  const addImage = async () => {
    const [f] = await pickFile("image/*");
    if (f) await insertImage(f);
  };
  const insertImage = async (f: File) => {
    const { src, w, h } = await imageFileToDataURL(f, 1920);
    const k = Math.min(1, 640 / w, 400 / h);
    addEl(newEl("image", theme, { src, w: w * k, h: h * k, x: (SW - w * k) / 2, y: (SH - h * k) / 2 }));
  };

  /* ───── мышь ───── */
  const toSlide = (e: { clientX: number; clientY: number }) => {
    const r = boxRef.current!.getBoundingClientRect();
    return { x: (e.clientX - r.left) / scale, y: (e.clientY - r.top) / scale };
  };

  const startMove = (id: string, e: React.PointerEvent) => {
    const el0 = slide.els.find((x) => x.id === id)!;
    const s0 = toSlide(e);
    let first = true;
    const mv = (ev: PointerEvent) => {
      const p = toSlide(ev);
      if (first && Math.abs(p.x - s0.x) + Math.abs(p.y - s0.y) < 3) return;
      let nx = el0.x + p.x - s0.x;
      let ny = el0.y + p.y - s0.y;
      const g = { v: false, h: false };
      if (!ev.altKey) {
        if (Math.abs(nx + el0.w / 2 - SW / 2) < 6) {
          nx = SW / 2 - el0.w / 2;
          g.v = true;
        }
        if (Math.abs(ny + el0.h / 2 - SH / 2) < 6) {
          ny = SH / 2 - el0.h / 2;
          g.h = true;
        }
      }
      setGuides(g);
      setEl(id, { x: Math.round(nx), y: Math.round(ny) }, first);
      first = false;
    };
    const up = () => {
      window.removeEventListener("pointermove", mv);
      window.removeEventListener("pointerup", up);
      setGuides({ v: false, h: false });
    };
    window.addEventListener("pointermove", mv);
    window.addEventListener("pointerup", up);
  };

  const startResize = (handle: string, e: React.PointerEvent) => {
    if (!sel) return;
    const el0 = { ...sel };
    const id = el0.id;
    const p0 = toSlide(e);
    const r = (el0.rot * Math.PI) / 180;
    const cos = Math.cos(r);
    const sin = Math.sin(r);
    let first = true;
    const hx = handle.includes("e") ? 1 : handle.includes("w") ? -1 : 0;
    const hy = handle.includes("s") ? 1 : handle.includes("n") ? -1 : 0;
    const mv = (ev: PointerEvent) => {
      const p = toSlide(ev);
      if (handle === "rot") {
        const cx = el0.x + el0.w / 2;
        const cy = el0.y + el0.h / 2;
        let a = (Math.atan2(p.y - cy, p.x - cx) * 180) / Math.PI + 90;
        if (ev.shiftKey) a = Math.round(a / 15) * 15;
        a = ((Math.round(a) + 540) % 360) - 180;
        setEl(id, { rot: a }, first);
        first = false;
        return;
      }
      const dx = p.x - p0.x;
      const dy = p.y - p0.y;
      const ldx = dx * cos + dy * sin;
      const ldy = -dx * sin + dy * cos;
      let nw = hx ? Math.max(12, el0.w + hx * ldx) : el0.w;
      let nh = hy ? Math.max(12, el0.h + hy * ldy) : el0.h;
      if ((el0.type === "image" || ev.shiftKey) && hx && hy) {
        const ratio = el0.w / el0.h;
        if (Math.abs(nw - el0.w) > Math.abs(nh - el0.h) * ratio) nh = nw / ratio;
        else nw = nh * ratio;
      }
      const lx = (hx * (nw - el0.w)) / 2;
      const ly = (hy * (nh - el0.h)) / 2;
      const cx = el0.x + el0.w / 2 + lx * cos - ly * sin;
      const cy = el0.y + el0.h / 2 + lx * sin + ly * cos;
      setEl(id, { w: Math.round(nw), h: Math.round(nh), x: Math.round(cx - nw / 2), y: Math.round(cy - nh / 2) }, first);
      first = false;
    };
    const up = () => {
      window.removeEventListener("pointermove", mv);
      window.removeEventListener("pointerup", up);
    };
    window.addEventListener("pointermove", mv);
    window.addEventListener("pointerup", up);
  };

  const onDown = (e: React.PointerEvent) => {
    if (editId || e.button !== 0) return;
    e.preventDefault();
    wrapRef.current?.focus();
    const t = e.target as HTMLElement;
    const h = t.closest("[data-handle]") as HTMLElement | null;
    if (h && sel) return startResize(h.dataset.handle!, e);
    const node = t.closest("[data-el]") as HTMLElement | null;
    if (node) {
      const id = node.dataset.el!;
      setSelId(id);
      startMove(id, e);
    } else setSelId(null);
  };
  const onDbl = (e: React.MouseEvent) => {
    const node = (e.target as HTMLElement).closest("[data-el]") as HTMLElement | null;
    if (!node) return;
    const el = slide.els.find((x) => x.id === node.dataset.el);
    if (el && TEXT_TYPES.includes(el.type)) {
      setSelId(el.id);
      setEditId(el.id);
    }
  };

  const commitText = (id: string, text: string) => {
    if (editRef.current !== id) return;
    editRef.current = null;
    setEditId(null);
    const el = slide.els.find((e) => e.id === id);
    if (el && el.text !== text) setEl(id, { text });
    wrapRef.current?.focus();
  };

  /* ───── клавиатура ───── */
  const onKey = (e: React.KeyboardEvent) => {
    if (e.target !== e.currentTarget || editId) return;
    const ctrl = e.ctrlKey || e.metaKey;
    const k = e.key.toLowerCase();
    if (ctrl) {
      if (k === "z" || k === "я") {
        e.preventDefault();
        e.shiftKey ? undo.redo() : undo.undo();
      } else if (k === "y" || k === "н") {
        e.preventDefault();
        undo.redo();
      } else if (k === "d" || k === "в") {
        e.preventDefault();
        dupSel();
      } else if ((k === "c" || k === "с" || k === "x" || k === "ч") && sel) {
        clip.current = [sel];
        if (k === "x" || k === "ч") delSel();
        toast.show("Скопировано");
      }
      return;
    }
    if (!sel) {
      if (e.key === "PageDown" || e.key === "ArrowDown") setCur(Math.min(deck.slides.length - 1, ci + 1));
      if (e.key === "PageUp" || e.key === "ArrowUp") setCur(Math.max(0, ci - 1));
      return;
    }
    const d = e.shiftKey ? 10 : 1;
    switch (e.key) {
      case "Delete":
      case "Backspace":
        e.preventDefault();
        delSel();
        break;
      case "ArrowLeft":
        e.preventDefault();
        setEl(sel.id, { x: sel.x - d });
        break;
      case "ArrowRight":
        e.preventDefault();
        setEl(sel.id, { x: sel.x + d });
        break;
      case "ArrowUp":
        e.preventDefault();
        setEl(sel.id, { y: sel.y - d });
        break;
      case "ArrowDown":
        e.preventDefault();
        setEl(sel.id, { y: sel.y + d });
        break;
      case "Enter":
        if (TEXT_TYPES.includes(sel.type)) {
          e.preventDefault();
          setEditId(sel.id);
        }
        break;
      case "Escape":
        setSelId(null);
        break;
    }
  };
  const onPaste = (e: React.ClipboardEvent) => {
    if (editId) return;
    const f = Array.from(e.clipboardData.files).find((x) => x.type.startsWith("image/"));
    if (f) {
      e.preventDefault();
      insertImage(f);
      return;
    }
    if (clip.current) {
      e.preventDefault();
      const cs = clip.current.map((c) => ({ ...c, id: uid(), x: c.x + 24, y: c.y + 24 }));
      clip.current = cs;
      setSlide((s) => ({ ...s, els: [...s.els, ...cs] }));
      setSelId(cs[cs.length - 1].id);
    }
  };

  /* ───── файлы ───── */
  const openFile = useCallback(
    async (file: File) => {
      try {
        const { importPptx } = await import("@/lib/pptx");
        const d = await importPptx(file);
        undo.reset(d);
        setCur(0);
        setSelId(null);
        setTitle(baseName(file.name));
        toast.show(`Открыт файл «${file.name}»`);
      } catch (err) {
        console.error(err);
        toast.show("Не удалось открыть .pptx");
      }
    },
    [undo] // eslint-disable-line react-hooks/exhaustive-deps
  );
  const newDeck = () => {
    const s = makeSlide("title", THEMES[0]);
    undo.reset({ slides: [s], themeId: THEMES[0].id });
    setCur(0);
    setSelId(null);
    setTitle("Новая презентация");
  };
  useEffect(() => {
    if (!incoming || incoming.kind !== "slides" || handled.current === incoming.id) return;
    handled.current = incoming.id;
    if (incoming.file) openFile(incoming.file);
    else if (incoming.create) newDeck();
  }, [incoming]); // eslint-disable-line react-hooks/exhaustive-deps

  const savePptx = async () => {
    try {
      const { exportPptx } = await import("@/lib/pptx");
      downloadBlob(await exportPptx(deck, title), `${title}.pptx`);
      toast.show("Презентация сохранена в .pptx");
    } catch (e) {
      console.error(e);
      toast.show("Ошибка при сохранении .pptx");
    }
  };

  const isText = sel ? TEXT_TYPES.includes(sel.type) : false;
  const isShape = sel ? SHAPE_TYPES.includes(sel.type) || sel.type === "text" : false;
  const isLine = sel?.type === "line" || sel?.type === "arrow";

  const shapeMenu: [ElType, string, typeof Square][] = [
    ["rect", "Прямоугольник", Square],
    ["ellipse", "Эллипс", Circle],
    ["triangle", "Треугольник", Triangle],
    ["diamond", "Ромб", Diamond],
    ["star", "Звезда", Star],
    ["line", "Линия", Minus],
    ["arrow", "Стрелка", ArrowRight],
  ];

  return (
    <div className="flex h-full min-h-0 flex-col bg-slate-100">
      {/* Верхняя панель */}
      <div className="flex flex-wrap items-center gap-x-1 gap-y-1 border-b border-slate-200 bg-white px-3 py-1.5">
        <Presentation size={20} className="mr-1 text-orange-600" />
        <input
          value={title}
          onChange={(e) => setTitle(e.target.value)}
          className="mr-2 h-8 w-48 rounded-md border border-transparent bg-transparent px-2 text-sm font-medium text-slate-800 outline-none hover:border-slate-300 focus:border-orange-500 focus:bg-white"
        />
        <Dropdown trigger={(_o, t) => <TBtn title="Файл" onClick={t} text="Файл" icon={ChevronDown} className="flex-row-reverse font-medium" />}>
          {(close) => (
            <>
              <MenuItem icon={FilePlus2} label="Новая презентация" onClick={() => (close(), confirm("Создать новую презентацию? Несохранённые изменения будут потеряны.") && newDeck())} />
              <MenuItem
                icon={FolderOpen}
                label="Открыть .pptx…"
                onClick={async () => {
                  close();
                  const [f] = await pickFile(".pptx");
                  if (f) openFile(f);
                }}
              />
              <MenuSep />
              <MenuItem icon={Download} label="Сохранить как .pptx" onClick={() => (close(), savePptx())} />
              <MenuItem icon={Printer} label="Печать / сохранить в PDF" onClick={() => (close(), printHtml(deckHtml(deck, title)))} />
            </>
          )}
        </Dropdown>
        <Sep />
        <TBtn icon={Undo2} title="Отменить (Ctrl+Z)" onClick={undo.undo} disabled={!undo.canUndo} />
        <TBtn icon={Redo2} title="Повторить (Ctrl+Y)" onClick={undo.redo} disabled={!undo.canRedo} />
        <Sep />
        <Dropdown trigger={(_o, t) => <TBtn icon={Plus} title="Новый слайд" onClick={t} text="Слайд" />}>
          {(close) => LAYOUTS.map((l) => <MenuItem key={l.id} label={l.name} onClick={() => (close(), addSlide(l.id))} />)}
        </Dropdown>
        <TBtn icon={Type} title="Добавить текст" onClick={() => addEl(newEl("text", theme))} text="Текст" />
        <Dropdown trigger={(_o, t) => <TBtn icon={Square} title="Фигуры" onClick={t} text="Фигуры" />}>
          {(close) =>
            shapeMenu.map(([type, label, Icon]) => (
              <MenuItem key={type} icon={Icon} label={label} onClick={() => (close(), addEl(newEl(type, theme)))} />
            ))
          }
        </Dropdown>
        <TBtn icon={ImagePlus} title="Вставить изображение" onClick={addImage} text="Картинка" />
        <Sep />
        <Dropdown trigger={(_o, t) => <TBtn icon={Palette} title="Тема оформления" onClick={t} text="Тема" />} panelClassName="w-72 p-2">
          {(close) => (
            <div className="grid grid-cols-2 gap-2">
              {THEMES.map((t) => (
                <button
                  key={t.id}
                  onClick={() => (close(), applyTheme(t))}
                  className={`overflow-hidden rounded-lg border text-left transition hover:shadow-md ${deck.themeId === t.id ? "border-orange-500 ring-2 ring-orange-200" : "border-slate-200"}`}
                >
                  <div className="flex h-14 items-center justify-center text-sm font-bold" style={{ background: bgCss(t.bg), color: t.fg }}>
                    Аа
                    <span className="ml-2 h-3 w-3 rounded-full" style={{ background: t.accent }} />
                  </div>
                  <div className="px-2 py-1 text-xs text-slate-600">{t.name}</div>
                </button>
              ))}
            </div>
          )}
        </Dropdown>
        <button
          onClick={() => setShowing(true)}
          className="ml-auto inline-flex h-8 items-center gap-1.5 rounded-md bg-orange-600 px-3 text-sm font-medium text-white hover:bg-orange-700"
        >
          <Play size={15} fill="currentColor" /> Показ
        </button>
      </div>

      <div className="flex min-h-0 flex-1">
        {/* Миниатюры */}
        <div className="w-[188px] shrink-0 space-y-2 overflow-y-auto border-r border-slate-200 bg-slate-50 p-2.5">
          {deck.slides.map((s, i) => (
            <div
              key={s.id}
              draggable
              onDragStart={(e) => {
                dragIdx.current = i;
                e.dataTransfer.effectAllowed = "move";
              }}
              onDragOver={(e) => {
                e.preventDefault();
                setDragOver(i);
              }}
              onDragLeave={() => setDragOver(null)}
              onDrop={() => {
                setDragOver(null);
                moveSlide(dragIdx.current, i);
              }}
              onClick={() => {
                setCur(i);
                setSelId(null);
                setEditId(null);
              }}
              className={`group relative flex cursor-pointer gap-1.5 ${dragOver === i ? "border-t-2 border-orange-500" : ""}`}
            >
              <span className={`w-4 pt-1 text-right text-[11px] ${i === ci ? "font-bold text-orange-600" : "text-slate-400"}`}>{i + 1}</span>
              <div className={`relative overflow-hidden rounded-md ring-2 transition ${i === ci ? "ring-orange-500" : "ring-slate-200 hover:ring-slate-400"}`}>
                <ScaledSlide slide={s} width={140} />
                <div className="absolute right-1 top-1 hidden gap-0.5 group-hover:flex">
                  <button title="Дублировать" onClick={(e) => (e.stopPropagation(), dupSlide(i))} className="rounded bg-white/90 p-1 text-slate-600 shadow hover:text-orange-600">
                    <Copy size={11} />
                  </button>
                  <button title="Удалить" onClick={(e) => (e.stopPropagation(), delSlide(i))} className="rounded bg-white/90 p-1 text-slate-600 shadow hover:text-red-600">
                    <Trash2 size={11} />
                  </button>
                </div>
              </div>
            </div>
          ))}
          <button onClick={() => addSlide("content")} className="flex h-9 w-full items-center justify-center gap-1.5 rounded-md border border-dashed border-slate-300 text-xs text-slate-500 hover:border-orange-400 hover:text-orange-600">
            <Plus size={14} /> Добавить слайд
          </button>
        </div>

        {/* Холст */}
        <div className="flex min-w-0 flex-1 flex-col">
          <div ref={areaRef} className="relative flex min-h-0 flex-1 items-center justify-center overflow-auto bg-slate-200/80 p-7">
            <div
              ref={wrapRef}
              tabIndex={0}
              onKeyDown={onKey}
              onPaste={onPaste}
              className="shrink-0 outline-none"
              style={{ width: SW * scale, height: SH * scale }}
            >
              <div ref={boxRef} onPointerDown={onDown} onDoubleClick={onDbl} className="relative shadow-xl ring-1 ring-slate-300" style={{ width: SW * scale, height: SH * scale, touchAction: "none" }}>
                <div style={{ transform: `scale(${scale})`, transformOrigin: "top left", position: "absolute", left: 0, top: 0, width: SW, height: SH, background: bgCss(slide.bg), overflow: "hidden" }}>
                  {slide.els.map((e) => (
                    <ElView key={e.id} el={e} editor={editId === e.id ? <TextEditor el={e} onCommit={(t) => commitText(e.id, t)} /> : undefined} />
                  ))}
                  {guides.v && <div style={{ position: "absolute", left: SW / 2, top: 0, width: 1 / scale, height: SH, background: "#ec4899" }} />}
                  {guides.h && <div style={{ position: "absolute", top: SH / 2, left: 0, height: 1 / scale, width: SW, background: "#ec4899" }} />}
                </div>
                <div style={{ transform: `scale(${scale})`, transformOrigin: "top left", position: "absolute", left: 0, top: 0, width: SW, height: SH, pointerEvents: "none" }}>
                  {sel && <Selection el={sel} scale={scale} handles={!editId} />}
                </div>
              </div>
            </div>
          </div>
          <div className="border-t border-slate-200 bg-white px-3 py-1.5">
            <textarea
              value={slide.notes}
              onChange={(e) => setSlide((s) => ({ ...s, notes: e.target.value }), false)}
              placeholder="Заметки докладчика…"
              rows={2}
              className="w-full resize-none rounded-md border border-slate-200 px-2 py-1 text-[13px] text-slate-700 outline-none focus:border-orange-400"
            />
            <div className="mt-0.5 flex justify-between text-[11px] text-slate-400">
              <span>Слайд {ci + 1} из {deck.slides.length}</span>
              <span>Двойной клик — редактировать текст · Alt — без привязки к центру</span>
            </div>
          </div>
        </div>

        {/* Свойства */}
        <div className="w-[268px] shrink-0 overflow-y-auto border-l border-slate-200 bg-white">
          {!sel ? (
            <>
              <Section title="Фон слайда">
                <ColorMenu icon={PaintBucket} label="Цвет фона" title="Цвет фона" value={slide.bg.c1} align="right" onChange={(c) => c && setSlide((s) => ({ ...s, bg: { ...s.bg, c1: c } }))} />
                <label className="flex items-center gap-2 text-[13px] text-slate-600">
                  <input
                    type="checkbox"
                    checked={!!slide.bg.c2}
                    onChange={(e) => setSlide((s) => ({ ...s, bg: e.target.checked ? { ...s.bg, c2: theme.accent, angle: 135 } : { c1: s.bg.c1 } }))}
                  />
                  Градиент
                </label>
                {slide.bg.c2 && (
                  <>
                    <ColorMenu icon={PaintBucket} label="Второй цвет" title="Второй цвет" value={slide.bg.c2} align="right" onChange={(c) => c && setSlide((s) => ({ ...s, bg: { ...s.bg, c2: c } }))} />
                    <Num label="∠" value={slide.bg.angle ?? 135} onChange={(v) => setSlide((s) => ({ ...s, bg: { ...s.bg, angle: v } }))} />
                  </>
                )}
                <Btn className="h-8 w-full text-xs" onClick={() => undo.set((d) => ({ ...d, slides: d.slides.map((s) => ({ ...s, bg: { ...slide.bg } })) }))}>
                  Применить ко всем слайдам
                </Btn>
              </Section>
              <Section title="Подсказки">
                <ul className="list-disc space-y-1 pl-4 text-xs text-slate-500">
                  <li>Выберите объект, чтобы изменить его свойства</li>
                  <li>Перетащите миниатюру, чтобы поменять порядок слайдов</li>
                  <li>В списках начинайте строку с «• » — Enter продолжит список</li>
                  <li>Ctrl+C / Ctrl+V — копирование, Ctrl+V вставляет и картинки из буфера</li>
                </ul>
              </Section>
            </>
          ) : (
            <>
              {isText && (
                <Section title="Текст">
                  <Select
                    value={sel.fontFamily ?? "Arial"}
                    onChange={(v) => setEl(sel.id, { fontFamily: v })}
                    options={SLIDE_FONTS.map((f) => ({ value: f, label: f }))}
                    className="w-full"
                  />
                  <div className="flex items-center gap-0.5">
                    <input
                      type="number"
                      min={6}
                      max={300}
                      value={sel.fontSize ?? 24}
                      onChange={(e) => setEl(sel.id, { fontSize: clamp(Number(e.target.value) || 24, 6, 300) })}
                      className="h-8 w-16 rounded-md border border-slate-300 px-2 text-[13px] outline-none focus:border-orange-500"
                    />
                    <TBtn icon={Bold} title="Жирный" active={sel.bold} onClick={() => setEl(sel.id, { bold: !sel.bold })} />
                    <TBtn icon={Italic} title="Курсив" active={sel.italic} onClick={() => setEl(sel.id, { italic: !sel.italic })} />
                    <TBtn icon={Underline} title="Подчёркнутый" active={sel.underline} onClick={() => setEl(sel.id, { underline: !sel.underline })} />
                    <ColorMenu icon={Baseline} title="Цвет текста" value={sel.color} align="right" onChange={(c) => c && setEl(sel.id, { color: c })} />
                  </div>
                  <div className="flex items-center gap-0.5">
                    <TBtn icon={AlignLeft} title="Влево" active={sel.align === "left"} onClick={() => setEl(sel.id, { align: "left" })} />
                    <TBtn icon={AlignCenter} title="По центру" active={sel.align === "center"} onClick={() => setEl(sel.id, { align: "center" })} />
                    <TBtn icon={AlignRight} title="Вправо" active={sel.align === "right"} onClick={() => setEl(sel.id, { align: "right" })} />
                    <Sep />
                    <TBtn icon={AlignVerticalJustifyStart} title="Сверху" active={(sel.valign ?? "top") === "top"} onClick={() => setEl(sel.id, { valign: "top" })} />
                    <TBtn icon={AlignVerticalJustifyCenter} title="По центру" active={sel.valign === "middle"} onClick={() => setEl(sel.id, { valign: "middle" })} />
                    <TBtn icon={AlignVerticalJustifyEnd} title="Снизу" active={sel.valign === "bottom"} onClick={() => setEl(sel.id, { valign: "bottom" })} />
                  </div>
                  <Btn className="h-8 w-full text-xs" onClick={() => setEditId(sel.id)}>
                    <PenLine size={14} /> Редактировать текст
                  </Btn>
                </Section>
              )}
              {isShape && (
                <Section title={isLine ? "Линия" : "Заливка и контур"}>
                  {!isLine && <ColorMenu icon={PaintBucket} label="Заливка" title="Заливка" value={sel.fill} allowNone align="right" onChange={(c) => setEl(sel.id, { fill: c })} />}
                  <ColorMenu icon={PaintBucket} label={isLine ? "Цвет" : "Контур"} title="Цвет контура" value={sel.stroke} allowNone={!isLine} align="right" onChange={(c) => setEl(sel.id, { stroke: c })} />
                  <div className="grid grid-cols-2 gap-2">
                    <Num label="Т" value={sel.strokeW ?? 2} min={0} max={40} onChange={(v) => setEl(sel.id, { strokeW: clamp(v, 0, 40) })} />
                    {sel.type === "rect" && <Num label="R" value={sel.radius ?? 0} min={0} max={200} onChange={(v) => setEl(sel.id, { radius: clamp(v, 0, 200) })} />}
                  </div>
                </Section>
              )}
              <Section title="Прозрачность">
                <input
                  type="range"
                  min={0.1}
                  max={1}
                  step={0.05}
                  value={sel.opacity ?? 1}
                  onChange={(e) => setEl(sel.id, { opacity: Number(e.target.value) })}
                  className="w-full accent-orange-600"
                />
              </Section>
              <Section title="Положение и размер">
                <div className="grid grid-cols-2 gap-2">
                  <Num label="X" value={sel.x} onChange={(v) => setEl(sel.id, { x: v })} />
                  <Num label="Y" value={sel.y} onChange={(v) => setEl(sel.id, { y: v })} />
                  <Num label="Ш" value={sel.w} min={4} onChange={(v) => setEl(sel.id, { w: Math.max(4, v) })} />
                  <Num label="В" value={sel.h} min={4} onChange={(v) => setEl(sel.id, { h: Math.max(4, v) })} />
                  <Num label="∠" value={sel.rot} onChange={(v) => setEl(sel.id, { rot: v })} />
                </div>
              </Section>
              <Section title="Порядок и действия">
                <div className="flex flex-wrap gap-1">
                  <TBtn icon={ArrowUp} title="На передний план" text="Вперёд" onClick={() => reorder("front")} className="border border-slate-200" />
                  <TBtn icon={ArrowDown} title="На задний план" text="Назад" onClick={() => reorder("back")} className="border border-slate-200" />
                  <TBtn icon={Copy} title="Дублировать (Ctrl+D)" text="Копия" onClick={dupSel} className="border border-slate-200" />
                  <TBtn icon={Trash2} title="Удалить (Del)" text="Удалить" onClick={delSel} className="border border-red-200 text-red-600 hover:bg-red-50" />
                </div>
              </Section>
            </>
          )}
        </div>
      </div>
      {showing && <Show deck={deck} start={ci} onClose={() => setShowing(false)} />}
      <Toast msg={toast.msg} />
    </div>
  );
}
