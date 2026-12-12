export const uid = () => Math.random().toString(36).slice(2, 9) + Date.now().toString(36).slice(-4);

export type Kind = "word" | "excel" | "slides" | "pdf";

export function extOf(name: string) {
  const m = /\.([^.]+)$/.exec(name);
  return m ? m[1].toLowerCase() : "";
}

export function baseName(name: string) {
  return name.replace(/\.[^.]+$/, "");
}

export function kindOf(name: string): Kind | null {
  const e = extOf(name);
  if (["docx", "html", "htm", "txt", "md"].includes(e)) return "word";
  if (["xlsx", "xls", "csv", "ods", "tsv"].includes(e)) return "excel";
  if (["pptx", "pptjson"].includes(e)) return "slides";
  if (e === "pdf") return "pdf";
  return null;
}

export function downloadBlob(blob: Blob, name: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 3000);
}

export function pickFile(accept: string, multiple = false): Promise<File[]> {
  return new Promise((resolve) => {
    const input = document.createElement("input");
    input.type = "file";
    input.accept = accept;
    input.multiple = multiple;
    input.onchange = () => resolve(Array.from(input.files ?? []));
    input.addEventListener("cancel", () => resolve([]));
    input.click();
  });
}

export function readDataURL(file: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(r.result as string);
    r.onerror = () => reject(r.error);
    r.readAsDataURL(file);
  });
}

export function loadImage(src: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error("Не удалось загрузить изображение"));
    img.src = src;
  });
}

/** Читает изображение и приводит к PNG/JPEG data URL (ограничивая размер) */
export async function imageFileToDataURL(file: File, maxSide = 2400) {
  const src = await readDataURL(file);
  const img = await loadImage(src);
  let { naturalWidth: w, naturalHeight: h } = img;
  const k = Math.min(1, maxSide / Math.max(w, h));
  if (k === 1 && /^data:image\/(png|jpeg)/.test(src)) return { src, w, h };
  w = Math.round(w * k);
  h = Math.round(h * k);
  const c = document.createElement("canvas");
  c.width = w;
  c.height = h;
  c.getContext("2d")!.drawImage(img, 0, 0, w, h);
  const png = file.type === "image/jpeg" ? false : true;
  return { src: c.toDataURL(png ? "image/png" : "image/jpeg", 0.92), w, h };
}

export function printHtml(html: string) {
  const f = document.createElement("iframe");
  f.style.cssText = "position:fixed;right:0;bottom:0;width:0;height:0;border:0;visibility:hidden";
  document.body.appendChild(f);
  const d = f.contentWindow!.document;
  d.open();
  d.write(html);
  d.close();
  setTimeout(() => {
    f.contentWindow!.focus();
    f.contentWindow!.print();
    setTimeout(() => f.remove(), 60000);
  }, 500);
}

export function lsGet<T>(key: string, fallback: T): T {
  try {
    const s = localStorage.getItem(key);
    return s ? (JSON.parse(s) as T) : fallback;
  } catch {
    return fallback;
  }
}

export function lsSet(key: string, value: unknown) {
  try {
    localStorage.setItem(key, JSON.stringify(value));
  } catch {
    /* переполнение хранилища — игнорируем */
  }
}

export function escapeHtml(s: string) {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

export function clamp(v: number, a: number, b: number) {
  return Math.min(b, Math.max(a, v));
}
