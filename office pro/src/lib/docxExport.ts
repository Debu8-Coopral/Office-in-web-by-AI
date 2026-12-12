import {
  AlignmentType,
  BorderStyle,
  Document,
  ExternalHyperlink,
  HeadingLevel,
  ImageRun,
  LevelFormat,
  Packer,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  UnderlineType,
  WidthType,
} from "docx";
import { loadImage } from "@/lib/files";

interface JNode {
  type: string;
  attrs?: Record<string, any>;
  content?: JNode[];
  text?: string;
  marks?: { type: string; attrs?: Record<string, any> }[];
}

interface ListInfo {
  type: "bullet" | "ordered";
  ref: string;
  level: number;
  used: boolean;
}
interface Ctx {
  refs: string[];
}

function toHex(c?: string): string | undefined {
  if (!c) return undefined;
  let m = /^#([0-9a-f]{6})$/i.exec(c.trim());
  if (m) return m[1].toUpperCase();
  m = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/i.exec(c.trim());
  if (m) return (m[1] + m[1] + m[2] + m[2] + m[3] + m[3]).toUpperCase();
  const r = /^rgba?\((\d+)[ ,]+(\d+)[ ,]+(\d+)/i.exec(c.trim());
  if (r) return [r[1], r[2], r[3]].map((x) => Number(x).toString(16).padStart(2, "0")).join("").toUpperCase();
  return undefined;
}

function halfPoints(size: string): number | undefined {
  const m = /^([\d.]+)\s*(pt|px)?$/.exec(size.trim());
  if (!m) return undefined;
  const v = parseFloat(m[1]);
  return Math.round(m[2] === "px" ? v * 1.5 : v * 2);
}

const align = (a?: string) =>
  a === "center" ? AlignmentType.CENTER : a === "right" ? AlignmentType.RIGHT : a === "justify" ? AlignmentType.JUSTIFIED : AlignmentType.LEFT;

function runOpts(marks: JNode["marks"]) {
  const o: Record<string, any> = {};
  let link: string | undefined;
  for (const m of marks ?? []) {
    const a = m.attrs ?? {};
    switch (m.type) {
      case "bold":
        o.bold = true;
        break;
      case "italic":
        o.italics = true;
        break;
      case "underline":
        o.underline = { type: UnderlineType.SINGLE };
        break;
      case "strike":
        o.strike = true;
        break;
      case "code":
        o.font = "Courier New";
        o.shading = { type: ShadingType.CLEAR, fill: "F1F5F9", color: "auto" };
        break;
      case "subscript":
        o.subScript = true;
        break;
      case "superscript":
        o.superScript = true;
        break;
      case "highlight":
        o.shading = { type: ShadingType.CLEAR, fill: toHex(a.color) ?? "FFFF00", color: "auto" };
        break;
      case "link":
        link = a.href;
        break;
      case "textStyle":
        if (a.color) o.color = toHex(a.color);
        if (a.fontFamily) o.font = String(a.fontFamily).split(",")[0].replace(/["']/g, "").trim();
        if (a.fontSize) o.size = halfPoints(String(a.fontSize));
        if (a.backgroundColor && toHex(a.backgroundColor)) o.shading = { type: ShadingType.CLEAR, fill: toHex(a.backgroundColor), color: "auto" };
        break;
    }
  }
  if (link) {
    o.color = o.color ?? "2563EB";
    o.underline = { type: UnderlineType.SINGLE };
  }
  return { o, link };
}

function inlines(content?: JNode[]) {
  const out: (TextRun | ExternalHyperlink)[] = [];
  for (const n of content ?? []) {
    if (n.type === "hardBreak") {
      out.push(new TextRun({ break: 1 }));
    } else if (n.type === "text" && n.text !== undefined) {
      const { o, link } = runOpts(n.marks);
      const run = new TextRun({ text: n.text, ...o });
      out.push(link ? new ExternalHyperlink({ link, children: [run] }) : run);
    }
  }
  return out;
}

async function toPng(src: string): Promise<{ data: Uint8Array; type: "png" | "jpg" | "gif" | "bmp"; w: number; h: number } | null> {
  try {
    let url = src;
    if (!src.startsWith("data:")) {
      const blob = await (await fetch(src)).blob();
      url = await new Promise<string>((res) => {
        const r = new FileReader();
        r.onload = () => res(r.result as string);
        r.readAsDataURL(blob);
      });
    }
    const img = await loadImage(url);
    const m = /^data:image\/(\w+);base64,/.exec(url);
    let type: "png" | "jpg" | "gif" | "bmp" | null = null;
    if (m) {
      if (m[1] === "png") type = "png";
      else if (m[1] === "jpeg" || m[1] === "jpg") type = "jpg";
      else if (m[1] === "gif") type = "gif";
      else if (m[1] === "bmp") type = "bmp";
    }
    if (!type) {
      const c = document.createElement("canvas");
      c.width = img.naturalWidth;
      c.height = img.naturalHeight;
      c.getContext("2d")!.drawImage(img, 0, 0);
      url = c.toDataURL("image/png");
      type = "png";
    }
    const bin = atob(url.split(",")[1]);
    const data = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) data[i] = bin.charCodeAt(i);
    return { data, type, w: img.naturalWidth, h: img.naturalHeight };
  } catch {
    return null;
  }
}

async function blocks(nodes: JNode[], ctx: Ctx, list?: ListInfo): Promise<(Paragraph | Table)[]> {
  const out: (Paragraph | Table)[] = [];
  for (const n of nodes) {
    switch (n.type) {
      case "paragraph":
      case "heading": {
        const heading =
          n.type === "heading"
            ? [HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3, HeadingLevel.HEADING_4][Math.min(3, (n.attrs?.level ?? 1) - 1)]
            : undefined;
        const children = inlines(n.content);
        const useNum = list && !list.used;
        if (list) list.used = true;
        out.push(
          new Paragraph({
            heading,
            alignment: align(n.attrs?.textAlign),
            spacing: { after: list ? 40 : 140, before: heading ? 200 : 0 },
            children,
            ...(useNum && list ? { numbering: { reference: list.ref, level: list.level } } : {}),
            ...(list && !useNum ? { indent: { left: 720 * (list.level + 1) } } : {}),
          })
        );
        break;
      }
      case "bulletList":
      case "orderedList": {
        const ordered = n.type === "orderedList";
        let ref = "bullets";
        if (ordered) {
          if (list && list.type === "ordered") ref = list.ref;
          else {
            ref = `ol${ctx.refs.length}`;
            ctx.refs.push(ref);
          }
        }
        const level = list ? Math.min(list.level + 1, 8) : 0;
        for (const li of n.content ?? []) {
          out.push(...(await blocks(li.content ?? [], ctx, { type: ordered ? "ordered" : "bullet", ref, level, used: false })));
        }
        break;
      }
      case "blockquote": {
        for (const nn of n.content ?? []) {
          out.push(
            new Paragraph({
              children: inlines(nn.content),
              indent: { left: 567 },
              spacing: { after: 140 },
              border: { left: { style: BorderStyle.SINGLE, size: 18, color: "CBD5E1", space: 10 } },
            })
          );
        }
        break;
      }
      case "codeBlock": {
        const text = (n.content ?? []).map((c) => c.text ?? "").join("");
        text.split("\n").forEach((line) =>
          out.push(
            new Paragraph({
              spacing: { after: 0 },
              shading: { type: ShadingType.CLEAR, fill: "F1F5F9", color: "auto" },
              children: [new TextRun({ text: line, font: "Courier New", size: 20 })],
            })
          )
        );
        out.push(new Paragraph({ children: [] }));
        break;
      }
      case "horizontalRule":
        out.push(new Paragraph({ children: [], border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "94A3B8", space: 1 } } }));
        break;
      case "image": {
        const img = n.attrs?.src ? await toPng(n.attrs.src) : null;
        if (img) {
          const attrW = Number(n.attrs?.width);
          let w = attrW > 0 ? attrW : img.w;
          let h = attrW > 0 ? (attrW * img.h) / img.w : img.h;
          if (w > 600) {
            h = (h * 600) / w;
            w = 600;
          }
          out.push(
            new Paragraph({
              alignment: align(n.attrs?.textAlign),
              children: [new ImageRun({ type: img.type, data: img.data, transformation: { width: Math.round(w), height: Math.round(h) } })],
            })
          );
        }
        break;
      }
      case "table": {
        const b = { style: BorderStyle.SINGLE, size: 4, color: "94A3B8" };
        const rows: TableRow[] = [];
        for (const row of n.content ?? []) {
          const cells: TableCell[] = [];
          for (const cell of row.content ?? []) {
            let kids = await blocks(cell.content ?? [], ctx);
            if (!kids.length) kids = [new Paragraph({ children: [] })];
            const cs = Number(cell.attrs?.colspan ?? 1);
            const rs = Number(cell.attrs?.rowspan ?? 1);
            cells.push(
              new TableCell({
                children: kids,
                columnSpan: cs > 1 ? cs : undefined,
                rowSpan: rs > 1 ? rs : undefined,
                shading: cell.type === "tableHeader" ? { type: ShadingType.CLEAR, fill: "F1F5F9", color: "auto" } : undefined,
                margins: { top: 60, bottom: 60, left: 100, right: 100 },
              })
            );
          }
          rows.push(new TableRow({ children: cells, tableHeader: row.content?.[0]?.type === "tableHeader" }));
        }
        out.push(
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows,
            borders: { top: b, bottom: b, left: b, right: b, insideHorizontal: b, insideVertical: b },
          })
        );
        out.push(new Paragraph({ children: [], spacing: { after: 60 } }));
        break;
      }
      default:
        if (n.content) out.push(...(await blocks(n.content, ctx, list)));
    }
  }
  return out;
}

export async function toDocxBlob(doc: JNode, title: string): Promise<Blob> {
  const ctx: Ctx = { refs: [] };
  const children = await blocks(doc.content ?? [], ctx);
  if (!children.length) children.push(new Paragraph({ children: [] }));
  const bulletChars = ["•", "◦", "▪"];
  const fmts = [LevelFormat.DECIMAL, LevelFormat.LOWER_LETTER, LevelFormat.LOWER_ROMAN];
  const levels = (ordered: boolean) =>
    Array.from({ length: 9 }, (_, i) => ({
      level: i,
      format: ordered ? fmts[i % 3] : LevelFormat.BULLET,
      text: ordered ? `%${i + 1}.` : bulletChars[i % 3],
      alignment: AlignmentType.LEFT,
      style: { paragraph: { indent: { left: 720 * (i + 1), hanging: 360 } } },
    }));
  const d = new Document({
    creator: "ОфисПро",
    title,
    styles: { default: { document: { run: { font: "Arial", size: 22 } } } },
    numbering: {
      config: [
        { reference: "bullets", levels: levels(false) },
        ...ctx.refs.map((reference) => ({ reference, levels: levels(true) })),
      ],
    },
    sections: [
      {
        properties: { page: { margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } } },
        children,
      },
    ],
  });
  return Packer.toBlob(d);
}
