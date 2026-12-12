import * as pdfjs from "pdfjs-dist";
import type { PDFDocumentProxy } from "pdfjs-dist";
import type { PDFDocument, PDFFont } from "pdf-lib";
import workerSrc from "pdfjs-dist/build/pdf.worker.min.mjs?raw";
import latin400 from "@fontsource/roboto/files/roboto-latin-400-normal.woff?url";
import latin700 from "@fontsource/roboto/files/roboto-latin-700-normal.woff?url";
import latin400i from "@fontsource/roboto/files/roboto-latin-400-italic.woff?url";
import latin700i from "@fontsource/roboto/files/roboto-latin-700-italic.woff?url";
import cyr400 from "@fontsource/roboto/files/roboto-cyrillic-400-normal.woff?url";
import cyr700 from "@fontsource/roboto/files/roboto-cyrillic-700-normal.woff?url";
import cyr400i from "@fontsource/roboto/files/roboto-cyrillic-400-italic.woff?url";
import cyr700i from "@fontsource/roboto/files/roboto-cyrillic-700-italic.woff?url";

/* ───────────── Типы аннотаций ───────────── */
interface Base {
  id: string;
  page: number;
}
type Box = { x: number; y: number; w: number; h: number };
type Seg = { x1: number; y1: number; x2: number; y2: number; stroke: string; sw: number };
type Shp = { stroke: string; fill: string; sw: number };
export type Annot =
  | (Base & { type: "text"; x: number; y: number; text: string; size: number; color: string; bold?: boolean; italic?: boolean })
  | (Base & Box & Shp & { type: "rect" })
  | (Base & Box & Shp & { type: "ellipse" })
  | (Base & Box & { type: "highlight"; fill: string })
  | (Base & Box & { type: "whiteout"; fill: string })
  | (Base & Seg & { type: "line" })
  | (Base & Seg & { type: "arrow" })
  | (Base & { type: "pen"; pts: [number, number][]; stroke: string; sw: number })
  | (Base & Box & { type: "image"; src: string });

/* ───────────── pdf.js ───────────── */
let inited = false;
export function getPdfjs() {
  if (!inited) {
    const url = URL.createObjectURL(new Blob([workerSrc], { type: "text/javascript" }));
    try {
      pdfjs.GlobalWorkerOptions.workerPort = new Worker(url, { type: "module" });
    } catch {
      pdfjs.GlobalWorkerOptions.workerSrc = url;
    }
    inited = true;
  }
  return pdfjs;
}

export async function loadPdf(bytes: Uint8Array): Promise<PDFDocumentProxy> {
  const lib = getPdfjs();
  const task = lib.getDocument({ data: bytes.slice(0) });
  task.onPassword = (update: (p: string) => void, reason: number) => {
    const p = prompt(reason === 2 ? "Неверный пароль. Введите пароль ещё раз:" : "Документ защищён паролем. Введите пароль:");
    if (p) update(p);
    else task.destroy();
  };
  return task.promise;
}

/* ───────────── Шрифты ───────────── */
const LAT_RANGE =
  "U+0000-00FF,U+0131,U+0152-0153,U+02BB-02BC,U+02C6,U+02DA,U+02DC,U+0304,U+0308,U+0329,U+2000-206F,U+20AC,U+2122,U+2191,U+2193,U+2212,U+2215,U+FEFF,U+FFFD";
const CYR_RANGE = "U+0301,U+0400-045F,U+0490-0491,U+04B0-04B1,U+2116";
const FILES: Record<string, { lat: string; cyr: string; weight: number; style: string }> = {
  "4n": { lat: latin400, cyr: cyr400, weight: 400, style: "normal" },
  "7n": { lat: latin700, cyr: cyr700, weight: 700, style: "normal" },
  "4i": { lat: latin400i, cyr: cyr400i, weight: 400, style: "italic" },
  "7i": { lat: latin700i, cyr: cyr700i, weight: 700, style: "italic" },
};
export const PDF_FONT = "PdfRoboto";
let fontsP: Promise<void> | null = null;
export function ensureFonts(): Promise<void> {
  if (!fontsP) {
    const css = Object.values(FILES)
      .map(
        (f) =>
          `@font-face{font-family:'${PDF_FONT}';font-weight:${f.weight};font-style:${f.style};src:url(${f.lat}) format('woff');unicode-range:${LAT_RANGE}}` +
          `@font-face{font-family:'${PDF_FONT}';font-weight:${f.weight};font-style:${f.style};src:url(${f.cyr}) format('woff');unicode-range:${CYR_RANGE}}`
      )
      .join("\n");
    const st = document.createElement("style");
    st.textContent = css;
    document.head.appendChild(st);
    fontsP = Promise.all(
      Object.values(FILES).flatMap((f) => [
        document.fonts.load(`${f.style} ${f.weight} 16px ${PDF_FONT}`, "Abc"),
        document.fonts.load(`${f.style} ${f.weight} 16px ${PDF_FONT}`, "Абв"),
      ])
    ).then(() => undefined);
  }
  return fontsP;
}

let mctx: CanvasRenderingContext2D | null = null;
export function measureLine(text: string, size: number, bold?: boolean, italic?: boolean) {
  mctx ??= document.createElement("canvas").getContext("2d")!;
  mctx.font = `${italic ? "italic " : ""}${bold ? 700 : 400} ${size}px ${PDF_FONT}, Arial, sans-serif`;
  (mctx as unknown as { fontKerning: string }).fontKerning = "none";
  return mctx.measureText(text).width;
}

export const LINE_H = 1.2;
/** Смещение базовой линии от верха строки (в долях размера шрифта) для Roboto */
export const BASELINE = (LINE_H - 1.171875) / 2 + 0.927734375;

export function textBox(a: { x: number; y: number; text: string; size: number; bold?: boolean; italic?: boolean }) {
  const lines = a.text.split("\n");
  const w = Math.max(...lines.map((l) => measureLine(l, a.size, a.bold, a.italic)), 6);
  return { x: a.x, y: a.y, w, h: lines.length * a.size * LINE_H };
}

/* ───────────── Запекание аннотаций в PDF ───────────── */
interface FontSet {
  lat: PDFFont;
  cyr: PDFFont;
  ls: Set<number>;
  cs: Set<number>;
}

async function dataBytes(url: string) {
  return new Uint8Array(await (await fetch(url)).arrayBuffer());
}

export async function bakeAnnots(bytes: Uint8Array, annots: Annot[], pdf: PDFDocumentProxy): Promise<Uint8Array> {
  if (!annots.length) return bytes;
  const L = await import("pdf-lib");
  const fontkit = (await import("@pdf-lib/fontkit")).default;
  const doc: PDFDocument = await L.PDFDocument.load(bytes, { ignoreEncryption: true });
  doc.registerFontkit(fontkit);
  const pages = doc.getPages();
  const fontCache = new Map<string, FontSet>();

  const getFonts = async (bold?: boolean, italic?: boolean) => {
    const k = (bold ? "7" : "4") + (italic ? "i" : "n");
    let fs = fontCache.get(k);
    if (!fs) {
      const f = FILES[k];
      const lat = await doc.embedFont(await dataBytes(f.lat), { subset: true });
      const cyr = await doc.embedFont(await dataBytes(f.cyr), { subset: true });
      fs = { lat, cyr, ls: new Set(lat.getCharacterSet()), cs: new Set(cyr.getCharacterSet()) };
      fontCache.set(k, fs);
    }
    return fs;
  };
  const hexRgb = (c: string) => {
    const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(c);
    return m ? L.rgb(parseInt(m[1], 16) / 255, parseInt(m[2], 16) / 255, parseInt(m[3], 16) / 255) : L.rgb(0, 0, 0);
  };
  const imgCache = new Map<string, Awaited<ReturnType<PDFDocument["embedPng"]>>>();

  const byPage = new Map<number, Annot[]>();
  for (const a of annots) byPage.set(a.page, [...(byPage.get(a.page) ?? []), a]);

  for (const [pi, list] of byPage) {
    const page = pages[pi];
    if (!page) continue;
    const jp = await pdf.getPage(pi + 1);
    const vp = jp.getViewport({ scale: 1 });
    const R = (((jp.rotate % 360) + 360) % 360) as 0 | 90 | 180 | 270;
    const rad = (R * Math.PI) / 180;
    const P = (x: number, y: number) => {
      const [px, py] = vp.convertToPdfPoint(x, y);
      return { x: px, y: py };
    };
    const swap = R === 90 || R === 270;

    for (const a of list) {
      switch (a.type) {
        case "rect":
        case "highlight":
        case "whiteout": {
          const p1 = P(a.x, a.y);
          const p2 = P(a.x + a.w, a.y + a.h);
          const fill = a.type === "rect" ? a.fill : a.fill;
          page.drawRectangle({
            x: Math.min(p1.x, p2.x),
            y: Math.min(p1.y, p2.y),
            width: Math.abs(p2.x - p1.x),
            height: Math.abs(p2.y - p1.y),
            color: fill ? hexRgb(fill) : undefined,
            opacity: a.type === "highlight" ? 0.4 : 1,
            borderColor: a.type === "rect" && a.sw > 0 ? hexRgb(a.stroke) : undefined,
            borderWidth: a.type === "rect" && a.sw > 0 ? a.sw : 0,
          });
          break;
        }
        case "ellipse": {
          const c = P(a.x + a.w / 2, a.y + a.h / 2);
          page.drawEllipse({
            x: c.x,
            y: c.y,
            xScale: (swap ? a.h : a.w) / 2,
            yScale: (swap ? a.w : a.h) / 2,
            color: a.fill ? hexRgb(a.fill) : undefined,
            borderColor: a.sw > 0 ? hexRgb(a.stroke) : undefined,
            borderWidth: a.sw > 0 ? a.sw : 0,
          });
          break;
        }
        case "line":
        case "arrow": {
          const col = hexRgb(a.stroke);
          const seg = (x1: number, y1: number, x2: number, y2: number) =>
            page.drawLine({ start: P(x1, y1), end: P(x2, y2), thickness: a.sw, color: col, lineCap: L.LineCapStyle.Round });
          seg(a.x1, a.y1, a.x2, a.y2);
          if (a.type === "arrow") {
            const ang = Math.atan2(a.y2 - a.y1, a.x2 - a.x1);
            const hl = Math.max(10, a.sw * 4.5);
            seg(a.x2, a.y2, a.x2 - hl * Math.cos(ang - Math.PI / 6), a.y2 - hl * Math.sin(ang - Math.PI / 6));
            seg(a.x2, a.y2, a.x2 - hl * Math.cos(ang + Math.PI / 6), a.y2 - hl * Math.sin(ang + Math.PI / 6));
          }
          break;
        }
        case "pen": {
          const col = hexRgb(a.stroke);
          for (let i = 1; i < a.pts.length; i++)
            page.drawLine({
              start: P(a.pts[i - 1][0], a.pts[i - 1][1]),
              end: P(a.pts[i][0], a.pts[i][1]),
              thickness: a.sw,
              color: col,
              lineCap: L.LineCapStyle.Round,
            });
          if (a.pts.length === 1) {
            const c = P(a.pts[0][0], a.pts[0][1]);
            page.drawCircle({ x: c.x, y: c.y, size: a.sw / 2, color: col });
          }
          break;
        }
        case "text": {
          const fs = await getFonts(a.bold, a.italic);
          const col = hexRgb(a.color);
          a.text.split("\n").forEach((line, li) => {
            const by = a.y + li * a.size * LINE_H + a.size * BASELINE;
            let cur = P(a.x, by);
            let run = "";
            let runFont: PDFFont | null = null;
            const flush = () => {
              if (run && runFont) {
                page.drawText(run, { x: cur.x, y: cur.y, size: a.size, font: runFont, color: col, rotate: L.degrees(R) });
                const w = runFont.widthOfTextAtSize(run, a.size);
                cur = { x: cur.x + w * Math.cos(rad), y: cur.y + w * Math.sin(rad) };
              }
              run = "";
              runFont = null;
            };
            for (const ch of line) {
              let cp = ch.codePointAt(0)!;
              if (cp === 9 || cp === 0xa0) cp = 32;
              if (cp === 32) {
                flush();
                const w = fs.lat.widthOfTextAtSize(" ", a.size);
                cur = { x: cur.x + w * Math.cos(rad), y: cur.y + w * Math.sin(rad) };
                continue;
              }
              const f = fs.ls.has(cp) ? fs.lat : fs.cs.has(cp) ? fs.cyr : null;
              if (!f) continue;
              if (f !== runFont) flush();
              runFont = f;
              run += String.fromCodePoint(cp);
            }
            flush();
          });
          break;
        }
        case "image": {
          let img = imgCache.get(a.src);
          if (!img) {
            const bin = await dataBytes(a.src);
            img = a.src.startsWith("data:image/jpeg") ? await doc.embedJpg(bin) : await doc.embedPng(bin);
            imgCache.set(a.src, img);
          }
          const bl = P(a.x, a.y + a.h);
          page.drawImage(img, { x: bl.x, y: bl.y, width: a.w, height: a.h, rotate: L.degrees(R) });
          break;
        }
      }
    }
  }
  return doc.save();
}
