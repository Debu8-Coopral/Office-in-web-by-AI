import type { CSSProperties, ReactNode } from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { escapeHtml, uid } from "@/lib/files";

export const SW = 960;
export const SH = 540;

export interface Bg {
  c1: string;
  c2?: string;
  angle?: number;
}
export type ElType = "text" | "rect" | "ellipse" | "triangle" | "diamond" | "star" | "line" | "arrow" | "image";
export interface El {
  id: string;
  type: ElType;
  x: number;
  y: number;
  w: number;
  h: number;
  rot: number;
  text?: string;
  fontSize?: number;
  fontFamily?: string;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  align?: "left" | "center" | "right";
  valign?: "top" | "middle" | "bottom";
  fill?: string;
  stroke?: string;
  strokeW?: number;
  opacity?: number;
  radius?: number;
  src?: string;
}
export interface Slide {
  id: string;
  bg: Bg;
  els: El[];
  notes: string;
}
export interface Theme {
  id: string;
  name: string;
  bg: Bg;
  fg: string;
  accent: string;
}
export interface Deck {
  slides: Slide[];
  themeId: string;
}

export const THEMES: Theme[] = [
  { id: "classic", name: "Классика", bg: { c1: "#ffffff" }, fg: "#1f2937", accent: "#2563eb" },
  { id: "dark", name: "Тёмная", bg: { c1: "#0f172a" }, fg: "#f1f5f9", accent: "#38bdf8" },
  { id: "ocean", name: "Океан", bg: { c1: "#0ea5e9", c2: "#1d4ed8", angle: 135 }, fg: "#ffffff", accent: "#fde047" },
  { id: "sunset", name: "Закат", bg: { c1: "#f97316", c2: "#db2777", angle: 135 }, fg: "#ffffff", accent: "#fef08a" },
  { id: "forest", name: "Лес", bg: { c1: "#ecfdf5" }, fg: "#14532d", accent: "#16a34a" },
  { id: "paper", name: "Бумага", bg: { c1: "#fef3c7" }, fg: "#451a03", accent: "#b45309" },
  { id: "violet", name: "Фиолет", bg: { c1: "#4c1d95", c2: "#7c3aed", angle: 160 }, fg: "#f5f3ff", accent: "#fbbf24" },
  { id: "mono", name: "Моно", bg: { c1: "#f1f5f9" }, fg: "#0f172a", accent: "#7c3aed" },
];

export const SLIDE_FONTS = ["Arial", "Times New Roman", "Georgia", "Verdana", "Tahoma", "Trebuchet MS", "Courier New", "Comic Sans MS", "Impact", "Roboto"];
export const TEXT_TYPES: ElType[] = ["text", "rect", "ellipse", "triangle", "diamond", "star"];
export const SHAPE_TYPES: ElType[] = ["rect", "ellipse", "triangle", "diamond", "star", "line", "arrow"];

export const bgCss = (b: Bg) => (b.c2 ? `linear-gradient(${b.angle ?? 135}deg, ${b.c1}, ${b.c2})` : b.c1);

export function newEl(type: ElType, theme: Theme, over: Partial<El> = {}): El {
  const base: El = { id: uid(), type, x: 300, y: 200, w: 200, h: 140, rot: 0 };
  switch (type) {
    case "text":
      Object.assign(base, { x: 280, y: 220, w: 400, h: 70, text: "Новый текст", fontSize: 28, fontFamily: "Arial", color: theme.fg, align: "left", valign: "top" });
      break;
    case "line":
    case "arrow":
      Object.assign(base, { x: 300, y: 264, w: 360, h: 12, stroke: theme.fg, strokeW: 4 });
      break;
    default:
      Object.assign(base, { fill: theme.accent, stroke: "", strokeW: 2, fontSize: 24, fontFamily: "Arial", color: "#ffffff", align: "center", valign: "middle", text: "", radius: 0 });
  }
  return { ...base, ...over };
}

export type Layout = "title" | "content" | "two" | "section" | "blank";
export const LAYOUTS: { id: Layout; name: string }[] = [
  { id: "title", name: "Титульный слайд" },
  { id: "content", name: "Заголовок и текст" },
  { id: "two", name: "Две колонки" },
  { id: "section", name: "Раздел" },
  { id: "blank", name: "Пустой слайд" },
];

export function makeSlide(layout: Layout, theme: Theme): Slide {
  const t = (over: Partial<El>) => newEl("text", theme, over);
  const els: El[] = [];
  switch (layout) {
    case "title":
      els.push(
        t({ x: 80, y: 160, w: 800, h: 120, text: "Заголовок презентации", fontSize: 54, bold: true, align: "center", valign: "middle" }),
        newEl("rect", theme, { x: 400, y: 292, w: 160, h: 6, radius: 3 }),
        t({ x: 140, y: 316, w: 680, h: 70, text: "Подзаголовок или автор", fontSize: 26, align: "center", opacity: 0.8 })
      );
      break;
    case "content":
      els.push(
        t({ x: 60, y: 36, w: 840, h: 80, text: "Заголовок слайда", fontSize: 40, bold: true, valign: "middle" }),
        newEl("rect", theme, { x: 68, y: 120, w: 90, h: 5, radius: 2 }),
        t({ x: 60, y: 150, w: 840, h: 340, text: "• Первый пункт\n• Второй пункт\n• Третий пункт", fontSize: 28 })
      );
      break;
    case "two":
      els.push(
        t({ x: 60, y: 36, w: 840, h: 80, text: "Сравнение", fontSize: 40, bold: true, valign: "middle" }),
        newEl("rect", theme, { x: 68, y: 120, w: 90, h: 5, radius: 2 }),
        t({ x: 60, y: 150, w: 410, h: 340, text: "• Левая колонка\n• Пункт\n• Пункт", fontSize: 26 }),
        t({ x: 490, y: 150, w: 410, h: 340, text: "• Правая колонка\n• Пункт\n• Пункт", fontSize: 26 })
      );
      break;
    case "section":
      els.push(
        t({ x: 80, y: 190, w: 800, h: 110, text: "Новый раздел", fontSize: 50, bold: true, align: "center", valign: "middle" }),
        newEl("rect", theme, { x: 420, y: 310, w: 120, h: 6, radius: 3 })
      );
      break;
  }
  return { id: uid(), bg: { ...theme.bg }, els, notes: "" };
}

export function demoDeck(): Deck {
  const theme = THEMES[0];
  const s1 = makeSlide("title", theme);
  s1.els[0].text = "Добро пожаловать!";
  s1.els[2].text = "Редактор презентаций — создавайте, редактируйте, показывайте";
  const s2 = makeSlide("content", theme);
  s2.els[0].text = "Возможности редактора";
  s2.els[2].text =
    "• Текст, фигуры, линии и изображения\n• Перетаскивание, поворот и изменение размера\n• Темы оформления и градиентные фоны\n• Режим показа на весь экран\n• Импорт и экспорт .pptx, печать в PDF";
  const s3 = makeSlide("blank", theme);
  s3.els.push(
    newEl("text", theme, { x: 60, y: 36, w: 840, h: 80, text: "Фигуры и графика", fontSize: 40, bold: true, valign: "middle" }),
    newEl("rect", theme, { x: 80, y: 170, w: 240, h: 240, radius: 24, text: "Прямоугольник", fontSize: 24 }),
    newEl("ellipse", theme, { x: 360, y: 170, w: 240, h: 240, fill: "#f97316", text: "Эллипс", fontSize: 24 }),
    newEl("star", theme, { x: 640, y: 170, w: 240, h: 240, fill: "#16a34a", text: "", fontSize: 24 }),
    newEl("arrow", theme, { x: 80, y: 450, w: 800, h: 12 })
  );
  return { slides: [s1, s2, s3], themeId: theme.id };
}

/* ───────────── Отрисовка ───────────── */
const VA = { top: "flex-start", middle: "center", bottom: "flex-end" } as const;

function starPoints(w: number, h: number, i: number) {
  const pts: string[] = [];
  for (let k = 0; k < 10; k++) {
    const a = ((-90 + k * 36) * Math.PI) / 180;
    const r = k % 2 ? 0.4 : 1;
    pts.push(`${w / 2 + (w / 2 - i) * r * Math.cos(a)},${h / 2 + (h / 2 - i) * r * Math.sin(a)}`);
  }
  return pts.join(" ");
}

function Shape({ el }: { el: El }) {
  const sw = el.strokeW ?? 0;
  const i = el.stroke ? sw / 2 : 0;
  const { w, h } = el;
  const isLine = el.type === "line" || el.type === "arrow";
  const stroke = el.stroke || (isLine ? "#000" : "none");
  let inner: ReactNode = null;
  switch (el.type) {
    case "text":
    case "rect":
      inner = <rect x={i} y={i} width={Math.max(0, w - 2 * i)} height={Math.max(0, h - 2 * i)} rx={el.radius ?? 0} />;
      break;
    case "ellipse":
      inner = <ellipse cx={w / 2} cy={h / 2} rx={Math.max(0, w / 2 - i)} ry={Math.max(0, h / 2 - i)} />;
      break;
    case "triangle":
      inner = <polygon points={`${w / 2},${i} ${w - i},${h - i} ${i},${h - i}`} />;
      break;
    case "diamond":
      inner = <polygon points={`${w / 2},${i} ${w - i},${h / 2} ${w / 2},${h - i} ${i},${h / 2}`} />;
      break;
    case "star":
      inner = <polygon points={starPoints(w, h, i)} />;
      break;
    case "line":
      inner = <line x1={0} y1={h / 2} x2={w} y2={h / 2} strokeLinecap="round" />;
      break;
    case "arrow": {
      const head = Math.max(12, sw * 3.5);
      inner = (
        <>
          <line x1={0} y1={h / 2} x2={w - head * 0.7} y2={h / 2} strokeLinecap="round" />
          <polygon points={`${w},${h / 2} ${w - head},${h / 2 - head / 2} ${w - head},${h / 2 + head / 2}`} fill={stroke} stroke="none" />
        </>
      );
      break;
    }
  }
  return (
    <svg
      width={w}
      height={h}
      style={{ position: "absolute", left: 0, top: 0, overflow: "visible" }}
      fill={isLine ? "none" : el.fill || "none"}
      stroke={stroke}
      strokeWidth={el.stroke || isLine ? sw : 0}
      strokeLinejoin="round"
    >
      {inner}
    </svg>
  );
}

export function textStyle(el: El): CSSProperties {
  return {
    fontSize: el.fontSize ?? 24,
    fontFamily: `${el.fontFamily ?? "Arial"}, Arial, sans-serif`,
    color: el.color ?? "#000",
    fontWeight: el.bold ? 700 : 400,
    fontStyle: el.italic ? "italic" : "normal",
    textDecoration: el.underline ? "underline" : "none",
    textAlign: el.align ?? "left",
    lineHeight: 1.2,
    whiteSpace: "pre-wrap",
    wordBreak: "break-word",
  };
}

export function ElView({ el, editor }: { el: El; editor?: ReactNode }) {
  const outer: CSSProperties = {
    position: "absolute",
    left: el.x,
    top: el.y,
    width: el.w,
    height: el.h,
    transform: el.rot ? `rotate(${el.rot}deg)` : undefined,
    opacity: el.opacity ?? 1,
  };
  const hasShape = el.type !== "image" && (el.type !== "text" || el.fill || el.stroke);
  const hasText = TEXT_TYPES.includes(el.type);
  return (
    <div data-el={el.id} style={outer}>
      {el.type === "image" && el.src && (
        // eslint-disable-next-line jsx-a11y/alt-text
        <img src={el.src} draggable={false} style={{ position: "absolute", inset: 0, width: "100%", height: "100%", objectFit: "fill", userSelect: "none", pointerEvents: "none" }} />
      )}
      {hasShape && <Shape el={el} />}
      {hasText && (
        <div style={{ position: "absolute", inset: 0, display: "flex", flexDirection: "column", justifyContent: VA[el.valign ?? "top"], padding: 8, boxSizing: "border-box" }}>
          {editor ?? <div style={textStyle(el)}>{el.text}</div>}
        </div>
      )}
    </div>
  );
}

export function SlideView({ slide }: { slide: Slide }) {
  return (
    <div style={{ width: SW, height: SH, position: "relative", overflow: "hidden", background: bgCss(slide.bg) }}>
      {slide.els.map((e) => (
        <ElView key={e.id} el={e} />
      ))}
    </div>
  );
}

export function ScaledSlide({ slide, width }: { slide: Slide; width: number }) {
  const s = width / SW;
  return (
    <div style={{ width, height: SH * s, position: "relative", overflow: "hidden" }}>
      <div style={{ transform: `scale(${s})`, transformOrigin: "top left", position: "absolute", left: 0, top: 0 }}>
        <SlideView slide={slide} />
      </div>
    </div>
  );
}

export function deckHtml(deck: Deck, title: string) {
  const pages = deck.slides.map((s) => `<div class="sl">${renderToStaticMarkup(<SlideView slide={s} />)}</div>`).join("");
  return `<!doctype html><html><head><meta charset="utf-8"><title>${escapeHtml(title)}</title><style>
@page{size:${SW}px ${SH}px;margin:0}
html,body{margin:0;padding:0}
*{-webkit-print-color-adjust:exact;print-color-adjust:exact;box-sizing:border-box}
.sl{width:${SW}px;height:${SH}px;overflow:hidden;page-break-after:always;break-after:page}
</style></head><body>${pages}</body></html>`;
}

export function cloneSlide(s: Slide): Slide {
  return { ...s, id: uid(), bg: { ...s.bg }, els: s.els.map((e) => ({ ...e, id: uid() })) };
}
