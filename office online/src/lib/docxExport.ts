import {
  AlignmentType,
  BorderStyle,
  Document,
  HeadingLevel,
  ImageRun,
  LevelFormat,
  Packer,
  Paragraph,
  ParagraphChild,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from "docx";
import { dataUrlToBytes } from "./util";

const INLINE = new Set(["SPAN", "B", "I", "U", "STRONG", "EM", "A", "FONT", "S", "STRIKE", "SUB", "SUP", "BR", "IMG", "CODE", "MARK", "SMALL", "DEL", "INS"]);

function hex(c: string): string | undefined {
  const m = c.match(/[\d.]+/g);
  if (!m) return undefined;
  const [r, g, b, a] = m.map(Number);
  if (a === 0) return undefined;
  return [r, g, b].map((n) => Math.round(n).toString(16).padStart(2, "0")).join("").toUpperCase();
}

function decor(el: Element | null, root: Element, what: string): boolean {
  while (el && el !== root) {
    if (getComputedStyle(el).textDecorationLine.includes(what)) return true;
    el = el.parentElement;
  }
  return false;
}

function inlineBg(el: Element | null, root: Element): string | undefined {
  while (el && el !== root) {
    const bg = (el as HTMLElement).style?.backgroundColor;
    if (bg) return hex(bg);
    el = el.parentElement;
  }
  return undefined;
}

function runs(node: Node, root: Element, out: ParagraphChild[]) {
  if (node.nodeType === 3) {
    const t = (node.textContent || "").replace(/[\r\n\t]+/g, " ");
    if (!t) return;
    const el = node.parentElement!;
    const cs = getComputedStyle(el);
    const bg = inlineBg(el, root);
    out.push(
      new TextRun({
        text: t,
        bold: parseInt(cs.fontWeight) >= 600 || cs.fontWeight === "bold",
        italics: cs.fontStyle === "italic",
        underline: decor(el, root, "underline") ? {} : undefined,
        strike: decor(el, root, "line-through"),
        color: hex(cs.color),
        size: isFinite(parseFloat(cs.fontSize)) ? Math.max(2, Math.round(parseFloat(cs.fontSize) * 1.5)) : undefined,
        font: cs.fontFamily.split(",")[0].replace(/["']/g, "").trim(),
        superScript: el.closest("sup") ? true : undefined,
        subScript: el.closest("sub") ? true : undefined,
        shading: bg ? { type: ShadingType.CLEAR, fill: bg, color: "auto" } : undefined,
      })
    );
    return;
  }
  if (node.nodeType !== 1) return;
  const el = node as HTMLElement;
  if (el.tagName === "BR") {
    out.push(new TextRun({ break: 1 }));
    return;
  }
  if (el.tagName === "IMG") {
    const src = el.getAttribute("src") || "";
    if (src.startsWith("data:image/")) {
      try {
        const { bytes, mime } = dataUrlToBytes(src);
        const type = mime.includes("png") ? "png" : mime.includes("gif") ? "gif" : mime.includes("bmp") ? "bmp" : "jpg";
        const img = el as HTMLImageElement;
        let w = img.width || img.naturalWidth || 200;
        let h = img.height || img.naturalHeight || 150;
        if (w > 600) {
          h = (h * 600) / w;
          w = 600;
        }
        out.push(new ImageRun({ data: bytes, type, transformation: { width: Math.round(w), height: Math.round(h) } }));
      } catch {
        /* ignore broken image */
      }
    }
    return;
  }
  el.childNodes.forEach((c) => runs(c, root, out));
}

function alignOf(el: Element) {
  const a = getComputedStyle(el).textAlign;
  return a === "center"
    ? AlignmentType.CENTER
    : a === "right" || a === "end"
    ? AlignmentType.RIGHT
    : a === "justify"
    ? AlignmentType.JUSTIFIED
    : AlignmentType.LEFT;
}

export async function htmlToDocx(root: HTMLElement): Promise<Blob> {
  const numbering: { reference: string; levels: object[] }[] = [];
  let olCounter = 0;
  const levels = (fmt: "decimal" | "bullet") =>
    Array.from({ length: 6 }, (_, level) => ({
      level,
      format: fmt === "decimal" ? LevelFormat.DECIMAL : LevelFormat.BULLET,
      text: fmt === "decimal" ? `%${level + 1}.` : "•",
      alignment: AlignmentType.LEFT,
      style: { paragraph: { indent: { left: 720 * (level + 1), hanging: 360 } } },
    }));

  const hasBlock = (el: Element) => Array.from(el.children).some((c) => !INLINE.has(c.tagName));

  function blocks(container: Element, listDepth = 0, listRef?: { ref: string; ordered: boolean }): (Paragraph | Table)[] {
    const res: (Paragraph | Table)[] = [];
    let pending: ParagraphChild[] = [];
    const flush = (el: Element) => {
      if (pending.length) {
        res.push(new Paragraph({ children: pending, alignment: alignOf(el) }));
        pending = [];
      }
    };
    container.childNodes.forEach((child) => {
      if (child.nodeType === 3 || (child.nodeType === 1 && INLINE.has((child as Element).tagName))) {
        runs(child, root, pending);
        return;
      }
      if (child.nodeType !== 1) return;
      const el = child as HTMLElement;
      flush(container);
      const tag = el.tagName;
      if (/^H[1-6]$/.test(tag)) {
        const lv = [HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3, HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6][parseInt(tag[1]) - 1];
        const ch: ParagraphChild[] = [];
        el.childNodes.forEach((c) => runs(c, root, ch));
        res.push(new Paragraph({ heading: lv, children: ch, alignment: alignOf(el) }));
      } else if (tag === "UL" || tag === "OL") {
        let lr = { ref: "bullets", ordered: false };
        if (tag === "OL") {
          const ref = `ol-${olCounter++}`;
          numbering.push({ reference: ref, levels: levels("decimal") });
          lr = { ref, ordered: true };
        }
        Array.from(el.children).forEach((li) => {
          if (li.tagName !== "LI") return;
          const ch: ParagraphChild[] = [];
          const nested: Element[] = [];
          li.childNodes.forEach((c) => {
            if (c.nodeType === 1 && ((c as Element).tagName === "UL" || (c as Element).tagName === "OL")) nested.push(c as Element);
            else runs(c, root, ch);
          });
          res.push(
            new Paragraph({
              children: ch,
              alignment: alignOf(li),
              numbering: { reference: lr.ref, level: Math.min(listDepth, 5) },
            })
          );
          nested.forEach((n) => {
            const wrap = document.createElement("div");
            wrap.appendChild(n.cloneNode(true));
            res.push(...blocks(wrap, listDepth + 1));
          });
        });
      } else if (tag === "TABLE") {
        const t = el as HTMLTableElement;
        const rows = Array.from(t.rows).map(
          (tr) =>
            new TableRow({
              children: Array.from(tr.cells).map((td) => {
                const kids = blocks(td);
                return new TableCell({
                  children: kids.length ? kids : [new Paragraph("")],
                  columnSpan: td.colSpan > 1 ? td.colSpan : undefined,
                  rowSpan: td.rowSpan > 1 ? td.rowSpan : undefined,
                  shading: hex(getComputedStyle(td).backgroundColor)
                    ? { type: ShadingType.CLEAR, fill: hex(getComputedStyle(td).backgroundColor)!, color: "auto" }
                    : undefined,
                });
              }),
            })
        );
        if (rows.length) res.push(new Table({ rows, width: { size: 100, type: WidthType.PERCENTAGE } }));
        res.push(new Paragraph(""));
      } else if (tag === "HR") {
        res.push(new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "999999", space: 1 } } }));
      } else if (hasBlock(el) && tag !== "P") {
        res.push(...blocks(el, listDepth, listRef));
      } else {
        const ch: ParagraphChild[] = [];
        el.childNodes.forEach((c) => runs(c, root, ch));
        const bq = tag === "BLOCKQUOTE";
        res.push(
          new Paragraph({
            children: ch,
            alignment: alignOf(el),
            indent: bq ? { left: 720 } : undefined,
            border: bq ? { left: { style: BorderStyle.SINGLE, size: 12, color: "AAAAAA", space: 8 } } : undefined,
          })
        );
      }
    });
    flush(container);
    return res;
  }

  const children = blocks(root);
  numbering.push({ reference: "bullets", levels: levels("bullet") });
  const doc = new Document({
    numbering: { config: numbering as never },
    sections: [
      {
        properties: { page: { margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } } },
        children: children.length ? children : [new Paragraph("")],
      },
    ],
  });
  return Packer.toBlob(doc);
}
