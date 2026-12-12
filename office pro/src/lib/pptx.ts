import JSZip from "jszip";
import { uid } from "@/lib/files";
import { bgCss, SH, SW, type Deck, type El, type Slide, THEMES } from "@/lib/slides";

const hex = (c?: string) => {
  if (!c) return undefined;
  const m = /^#([0-9a-f]{6})$/i.exec(c.trim());
  if (m) return m[1].toUpperCase();
  const s = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/i.exec(c.trim());
  if (s) return (s[1] + s[1] + s[2] + s[2] + s[3] + s[3]).toUpperCase();
  return undefined;
};

function gradientImage(bg: { c1: string; c2?: string; angle?: number }) {
  const W = 1280;
  const H = 720;
  const c = document.createElement("canvas");
  c.width = W;
  c.height = H;
  const ctx = c.getContext("2d")!;
  const a = (((bg.angle ?? 135) % 360) * Math.PI) / 180;
  const dx = Math.sin(a);
  const dy = -Math.cos(a);
  const L = Math.abs(W * dx) + Math.abs(H * dy);
  const g = ctx.createLinearGradient(W / 2 - (dx * L) / 2, H / 2 - (dy * L) / 2, W / 2 + (dx * L) / 2, H / 2 + (dy * L) / 2);
  g.addColorStop(0, bg.c1);
  g.addColorStop(1, bg.c2 ?? bg.c1);
  ctx.fillStyle = g;
  ctx.fillRect(0, 0, W, H);
  return c.toDataURL("image/jpeg", 0.92).replace(/^data:/, "");
}

/* ───────────── Экспорт ───────────── */
export async function exportPptx(deck: Deck, title: string): Promise<Blob> {
  const mod: any = await import("pptxgenjs");
  const Pptx = mod.default ?? mod;
  const p = new Pptx();
  p.layout = "LAYOUT_16x9";
  p.title = title;
  const inch = (v: number) => v / 96;
  const pt = (px: number) => Math.round(px * 0.75 * 10) / 10;

  for (const s of deck.slides) {
    const sl = p.addSlide();
    if (s.bg.c2) sl.background = { data: gradientImage(s.bg) };
    else sl.background = { color: hex(s.bg.c1) ?? "FFFFFF" };

    for (const el of s.els) {
      const pos = { x: inch(el.x), y: inch(el.y), w: inch(el.w), h: inch(el.h), rotate: el.rot || undefined };
      const transparency = el.opacity !== undefined && el.opacity < 1 ? Math.round((1 - el.opacity) * 100) : undefined;
      const lineOpt = el.stroke ? { color: hex(el.stroke) ?? "000000", width: pt(el.strokeW ?? 1) } : undefined;
      const fillOpt = el.fill && hex(el.fill) ? { color: hex(el.fill)!, transparency } : undefined;
      const textOpt = {
        fontFace: el.fontFamily ?? "Arial",
        fontSize: pt(el.fontSize ?? 24),
        color: hex(el.color) ?? "000000",
        bold: !!el.bold,
        italic: !!el.italic,
        underline: el.underline ? { style: "sng" } : undefined,
        align: el.align ?? "left",
        valign: el.valign ?? "top",
        margin: 6,
        transparency,
      };
      if (el.type === "image" && el.src) {
        sl.addImage({ data: el.src.replace(/^data:/, ""), ...pos, transparency });
      } else if (el.type === "line" || el.type === "arrow") {
        sl.addShape(p.ShapeType.line, {
          x: pos.x,
          y: pos.y + pos.h / 2,
          w: pos.w,
          h: 0,
          rotate: pos.rotate,
          line: { color: hex(el.stroke) ?? "000000", width: pt(el.strokeW ?? 2), endArrowType: el.type === "arrow" ? "triangle" : undefined },
        });
      } else if (el.type === "text") {
        sl.addText(el.text ?? "", { ...pos, ...textOpt, fill: fillOpt, line: lineOpt });
      } else {
        const shape =
          el.type === "ellipse"
            ? p.ShapeType.ellipse
            : el.type === "triangle"
              ? p.ShapeType.triangle
              : el.type === "diamond"
                ? p.ShapeType.diamond
                : el.type === "star"
                  ? p.ShapeType.star5
                  : (el.radius ?? 0) > 0
                    ? p.ShapeType.roundRect
                    : p.ShapeType.rect;
        const extra = shape === p.ShapeType.roundRect ? { rectRadius: Math.min(0.5, inch(el.radius ?? 0)) } : {};
        if (el.text) sl.addText(el.text, { ...pos, ...textOpt, shape, fill: fillOpt, line: lineOpt, ...extra });
        else sl.addShape(shape, { ...pos, fill: fillOpt, line: lineOpt, ...extra });
      }
    }
    if (s.notes) sl.addNotes(s.notes);
  }
  return (await p.write({ outputType: "blob" })) as Blob;
}

/* ───────────── Импорт ───────────── */
const EMU = 9525;

export async function importPptx(file: File): Promise<Deck> {
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const parser = new DOMParser();
  const readXml = async (path: string) => {
    const f = zip.file(path);
    return f ? parser.parseFromString(await f.async("string"), "application/xml") : null;
  };
  const pres = await readXml("ppt/presentation.xml");
  if (!pres) throw new Error("Некорректный файл .pptx");
  const sz = pres.getElementsByTagName("p:sldSz")[0];
  const cx = Number(sz?.getAttribute("cx") ?? 9144000);
  const cy = Number(sz?.getAttribute("cy") ?? 5143500);
  const sx = SW / (cx / EMU);
  const sy = SH / (cy / EMU);

  const relsOf = async (path: string) => {
    const dir = path.substring(0, path.lastIndexOf("/"));
    const name = path.substring(path.lastIndexOf("/") + 1);
    const doc = await readXml(`${dir}/_rels/${name}.rels`);
    const map: Record<string, string> = {};
    if (doc)
      Array.from(doc.getElementsByTagName("Relationship")).forEach((r) => {
        let t = r.getAttribute("Target") ?? "";
        if (!t.startsWith("/")) {
          const parts = (dir + "/" + t).split("/");
          const st: string[] = [];
          for (const x of parts) {
            if (x === "..") st.pop();
            else if (x !== ".") st.push(x);
          }
          t = st.join("/");
        } else t = t.slice(1);
        map[r.getAttribute("Id") ?? ""] = t;
      });
    return map;
  };

  const presRels = await relsOf("ppt/presentation.xml");
  const ids = Array.from(pres.getElementsByTagName("p:sldId")).map((n) => n.getAttribute("r:id") ?? "");
  let paths = ids.map((id) => presRels[id]).filter(Boolean);
  if (!paths.length)
    paths = Object.keys(zip.files)
      .filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f))
      .sort((a, b) => parseInt(a.replace(/\D/g, "")) - parseInt(b.replace(/\D/g, "")));

  const color = (node: Element | null | undefined): string | undefined => {
    const c = node?.getElementsByTagName("a:srgbClr")[0];
    const v = c?.getAttribute("val");
    return v ? "#" + v : undefined;
  };
  const child = (el: Element, tag: string) => Array.from(el.children).find((c) => c.tagName === tag) ?? null;

  const slides: Slide[] = [];
  for (const path of paths) {
    const doc = await readXml(path);
    if (!doc) continue;
    const rels = await relsOf(path);
    const els: El[] = [];
    const bgNode = doc.getElementsByTagName("p:bg")[0];
    const bgColor = color(bgNode?.getElementsByTagName("a:solidFill")[0]) ?? "#ffffff";
    const tree = doc.getElementsByTagName("p:spTree")[0];
    const walk = async (parent: Element) => {
      for (const n of Array.from(parent.children)) {
        if (n.tagName === "p:grpSp") {
          await walk(n);
          continue;
        }
        if (!["p:sp", "p:pic", "p:cxnSp"].includes(n.tagName)) continue;
        const spPr = child(n, "p:spPr");
        const xfrm = spPr ? child(spPr, "a:xfrm") : null;
        const off = xfrm ? child(xfrm, "a:off") : null;
        const ext = xfrm ? child(xfrm, "a:ext") : null;
        const ph = n.getElementsByTagName("p:ph")[0];
        let x = off ? (Number(off.getAttribute("x")) / EMU) * sx : NaN;
        let y = off ? (Number(off.getAttribute("y")) / EMU) * sy : NaN;
        let w = ext ? (Number(ext.getAttribute("cx")) / EMU) * sx : NaN;
        let h = ext ? (Number(ext.getAttribute("cy")) / EMU) * sy : NaN;
        const rot = xfrm ? Number(xfrm.getAttribute("rot") ?? 0) / 60000 : 0;
        if (isNaN(x)) {
          const t = ph?.getAttribute("type");
          if (!ph) continue;
          if (t === "title" || t === "ctrTitle") [x, y, w, h] = [60, 36, 840, 100];
          else if (t === "subTitle") [x, y, w, h] = [140, 300, 680, 80];
          else if (!t || t === "body" || t === "obj") [x, y, w, h] = [60, 150, 840, 340];
          else continue;
        }
        const base = { id: uid(), x, y, w, h, rot };
        if (n.tagName === "p:pic") {
          const blip = n.getElementsByTagName("a:blip")[0];
          const rid = blip?.getAttribute("r:embed");
          const target = rid ? rels[rid] : undefined;
          const ext2 = target?.split(".").pop()?.toLowerCase();
          if (target && ext2 && ["png", "jpg", "jpeg", "gif", "webp", "svg"].includes(ext2)) {
            const b64 = await zip.file(target)?.async("base64");
            if (b64) {
              const mime = ext2 === "jpg" ? "jpeg" : ext2 === "svg" ? "svg+xml" : ext2;
              els.push({ ...base, type: "image", src: `data:image/${mime};base64,${b64}` });
            }
          }
          continue;
        }
        const ln = spPr ? child(spPr, "a:ln") : null;
        const lnColor = color(ln);
        const lnW = ln ? Math.max(1, (Number(ln.getAttribute("w") ?? 12700) / EMU) * sx) : 1;
        if (n.tagName === "p:cxnSp") {
          els.push({ ...base, h: 12, y: y + h / 2 - 6, type: "line", stroke: lnColor ?? "#000000", strokeW: lnW });
          continue;
        }
        const geom = spPr?.getElementsByTagName("a:prstGeom")[0]?.getAttribute("prst") ?? "rect";
        const solid = spPr ? child(spPr, "a:solidFill") : null;
        const fill = color(solid);
        // текст
        const body = n.getElementsByTagName("p:txBody")[0];
        const paras = body ? Array.from(body.getElementsByTagName("a:p")) : [];
        const lines: string[] = [];
        let fontSize = 0;
        let fColor: string | undefined;
        let bold = false;
        let align: "left" | "center" | "right" = "left";
        paras.forEach((pa, i) => {
          let t = "";
          const pPr = child(pa, "a:pPr");
          if (i === 0 && pPr?.getAttribute("algn")) align = { ctr: "center", r: "right" }[pPr.getAttribute("algn")!] as "center" | "right" ?? "left";
          if (pPr && child(pPr, "a:buChar")) t = "• ";
          for (const r of Array.from(pa.children)) {
            if (r.tagName === "a:r") {
              t += r.getElementsByTagName("a:t")[0]?.textContent ?? "";
              const rPr = child(r, "a:rPr");
              if (rPr && !fontSize) {
                fontSize = Number(rPr.getAttribute("sz") ?? 0) / 100 / 0.75;
                fColor = color(rPr);
                bold = rPr.getAttribute("b") === "1";
              }
            } else if (r.tagName === "a:br") t += "\n";
          }
          lines.push(t);
        });
        const text = lines.join("\n").replace(/\n+$/, "");
        const isTitle = ph?.getAttribute("type") === "title" || ph?.getAttribute("type") === "ctrTitle";
        if (!fontSize) fontSize = isTitle ? 40 : 24;
        const textProps = { text, fontSize: Math.round(fontSize * sx), color: fColor ?? "#1f2937", bold: bold || isTitle, align, fontFamily: "Arial", valign: "top" as const };
        const shapeKind: Record<string, El["type"]> = { rect: "rect", roundRect: "rect", ellipse: "ellipse", triangle: "triangle", diamond: "diamond", star5: "star", line: "line" };
        const kind = shapeKind[geom];
        const visible = !!fill || (!!lnColor && geom !== "rect");
        if (kind && kind !== "line" && (fill || (lnColor && !text))) {
          els.push({ ...base, type: kind, fill: fill ?? "", stroke: lnColor ?? "", strokeW: lnW, radius: geom === "roundRect" ? 16 : 0, ...textProps, valign: "middle", align: text ? align : "center" });
        } else if (text) {
          els.push({ ...base, type: "text", ...textProps });
        } else if (visible && kind) {
          els.push({ ...base, type: kind, fill: fill ?? "", stroke: lnColor ?? "", strokeW: lnW });
        }
      }
    };
    if (tree) await walk(tree);
    slides.push({ id: uid(), bg: { c1: bgColor }, els, notes: "" });
  }
  if (!slides.length) throw new Error("В файле нет слайдов");
  void bgCss;
  return { slides, themeId: THEMES[0].id };
}
