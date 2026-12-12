import { useCallback, useEffect, useRef, useState } from "react";
import mammoth from "mammoth/mammoth.browser.min.js";
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  Bold,
  FilePlus,
  FileText,
  FolderOpen,
  Highlighter,
  ImagePlus,
  IndentDecrease,
  IndentIncrease,
  Italic,
  Link2,
  List,
  ListOrdered,
  Minus,
  Printer,
  Quote,
  Redo2,
  RemoveFormatting,
  Search,
  Strikethrough,
  Subscript,
  Superscript,
  Table,
  Type,
  Underline,
  Undo2,
  Download,
} from "lucide-react";
import { Btn, ColorPick, PrimaryBtn, Select, Sep, Toast } from "../components/ui";
import { baseName, download, pickFile, readAsDataURL } from "../lib/util";
import { htmlToDocx } from "../lib/docxExport";

const STORE = "office.word.v1";
const FONTS = ["Calibri", "Arial", "Times New Roman", "Georgia", "Verdana", "Tahoma", "Trebuchet MS", "Courier New", "Comic Sans MS"];
const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 72];

const DEFAULT_HTML = `<h1>Добро пожаловать в редактор документов</h1>
<p>Это полноценный текстовый редактор: форматируйте текст, вставляйте <b>таблицы</b>, <i>изображения</i> и ссылки, открывайте файлы <u>.docx</u> и сохраняйте результат в <b>DOCX</b>, <b>HTML</b> или <b>PDF</b>.</p>
<h2>Что умеет редактор</h2>
<ul><li>Шрифты, размеры, цвета и выделение текста</li><li>Заголовки, списки, цитаты, выравнивание</li><li>Таблицы, изображения, ссылки, поиск и замена</li></ul>
<p>Начните печатать — документ сохраняется автоматически.</p>`;

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

export default function WordEditor() {
  const ed = useRef<HTMLDivElement>(null);
  const saved = useRef<Range | null>(null);
  const timer = useRef<number | undefined>(undefined);
  const [name, setName] = useState("Документ");
  const [panel, setPanel] = useState<null | "table" | "link" | "find">(null);
  const [zoom, setZoom] = useState(100);
  const [toast, setToast] = useState<string | null>(null);
  const [stats, setStats] = useState({ w: 0, c: 0 });
  const [fmt, setFmt] = useState({ b: false, i: false, u: false, s: false, ul: false, ol: false, al: "left", block: "p", font: "Calibri", size: "11", sub: false, sup: false });
  const [tbl, setTbl] = useState({ r: 3, c: 3 });
  const [url, setUrl] = useState("https://");
  const [find, setFind] = useState({ q: "", rep: "" });

  const say = (m: string) => {
    setToast(m);
    setTimeout(() => setToast(null), 2200);
  };

  const updateStats = useCallback(() => {
    const t = ed.current?.innerText || "";
    setStats({ w: (t.trim().match(/\S+/g) || []).length, c: t.replace(/\n/g, "").length });
  }, []);

  const persist = useCallback(() => {
    window.clearTimeout(timer.current);
    timer.current = window.setTimeout(() => {
      try {
        localStorage.setItem(STORE, JSON.stringify({ name: nameRef.current, html: ed.current?.innerHTML }));
      } catch {
        /* quota */
      }
    }, 500);
  }, []);
  const nameRef = useRef(name);
  nameRef.current = name;

  useEffect(() => {
    let html = DEFAULT_HTML;
    try {
      const s = JSON.parse(localStorage.getItem(STORE) || "null");
      if (s?.html) {
        html = s.html;
        setName(s.name || "Документ");
      }
    } catch {
      /* ignore */
    }
    if (ed.current) ed.current.innerHTML = html;
    updateStats();
  }, [updateStats]);

  useEffect(() => {
    const h = () => {
      const sel = window.getSelection();
      if (!sel || !sel.rangeCount || !ed.current) return;
      const r = sel.getRangeAt(0);
      if (!ed.current.contains(r.commonAncestorContainer)) return;
      saved.current = r.cloneRange();
      const q = (c: string) => {
        try {
          return document.queryCommandState(c);
        } catch {
          return false;
        }
      };
      let block = "p";
      try {
        block = (document.queryCommandValue("formatBlock") || "p").toLowerCase().replace(/[<>]/g, "");
      } catch {
        /* ignore */
      }
      const el = r.startContainer.nodeType === 3 ? r.startContainer.parentElement : (r.startContainer as Element);
      const cs = el ? getComputedStyle(el) : null;
      setFmt({
        b: q("bold"),
        i: q("italic"),
        u: q("underline"),
        s: q("strikeThrough"),
        ul: q("insertUnorderedList"),
        ol: q("insertOrderedList"),
        sub: q("subscript"),
        sup: q("superscript"),
        al: q("justifyCenter") ? "center" : q("justifyRight") ? "right" : q("justifyFull") ? "justify" : "left",
        block: ["h1", "h2", "h3", "h4", "blockquote"].includes(block) ? block : "p",
        font: cs ? cs.fontFamily.split(",")[0].replace(/["']/g, "").trim() : "Calibri",
        size: cs ? String(Math.round(parseFloat(cs.fontSize) * 0.75)) : "11",
      });
    };
    document.addEventListener("selectionchange", h);
    return () => document.removeEventListener("selectionchange", h);
  }, []);

  const restore = () => {
    ed.current?.focus();
    const sel = window.getSelection();
    if (saved.current && sel) {
      sel.removeAllRanges();
      sel.addRange(saved.current);
    }
  };
  const after = () => {
    updateStats();
    persist();
  };
  const exec = (cmd: string, val?: string) => {
    restore();
    document.execCommand("styleWithCSS", false, "true");
    document.execCommand(cmd, false, val);
    after();
  };

  const setSize = (pt: number) => {
    restore();
    document.execCommand("styleWithCSS", false, "false");
    document.execCommand("fontSize", false, "7");
    ed.current?.querySelectorAll("font[size='7']").forEach((f) => {
      const span = document.createElement("span");
      span.style.fontSize = pt * (4 / 3) + "px";
      span.innerHTML = f.innerHTML;
      f.replaceWith(span);
    });
    ed.current?.querySelectorAll("span[style*='xxx-large']").forEach((s) => ((s as HTMLElement).style.fontSize = pt * (4 / 3) + "px"));
    after();
  };

  const openFile = async () => {
    const [f] = await pickFile(".docx,.html,.htm,.txt,.md");
    if (!f) return;
    try {
      let html = "";
      const ext = f.name.split(".").pop()!.toLowerCase();
      if (ext === "docx") {
        const res = await mammoth.convertToHtml(
          { arrayBuffer: await f.arrayBuffer() },
          {
            convertImage: mammoth.images.imgElement((img: { read: (e: string) => Promise<string>; contentType: string }) =>
              img.read("base64").then((d: string) => ({ src: `data:${img.contentType};base64,${d}` }))
            ),
          }
        );
        html = res.value;
      } else if (ext === "html" || ext === "htm") {
        const d = new DOMParser().parseFromString(await f.text(), "text/html");
        d.querySelectorAll("script,style,iframe").forEach((n) => n.remove());
        html = d.body.innerHTML;
      } else {
        html = (await f.text())
          .split(/\r?\n/)
          .map((l) => `<p>${esc(l) || "<br>"}</p>`)
          .join("");
      }
      ed.current!.innerHTML = html || "<p><br></p>";
      setName(baseName(f.name));
      after();
      say(`Открыт файл «${f.name}»`);
    } catch (e) {
      say("Не удалось открыть файл: " + (e as Error).message);
    }
  };

  const newDoc = () => {
    if (!confirm("Создать новый документ? Несохранённые изменения будут потеряны.")) return;
    ed.current!.innerHTML = "<p><br></p>";
    setName("Документ");
    after();
  };

  const saveDocx = async () => {
    try {
      const blob = await htmlToDocx(ed.current!);
      download(blob, (name || "Документ") + ".docx");
      say("Документ сохранён в формате DOCX");
    } catch (e) {
      say("Ошибка экспорта: " + (e as Error).message);
    }
  };
  const fullHtml = () =>
    `<!doctype html><html lang="ru"><head><meta charset="utf-8"><title>${esc(name)}</title><style>
body{font-family:Calibri,Arial,sans-serif;font-size:11pt;line-height:1.5;color:#111;max-width:794px;margin:0 auto;padding:40px}
table{border-collapse:collapse;width:100%}td,th{border:1px solid #888;padding:6px 8px}img{max-width:100%}blockquote{border-left:4px solid #ccc;margin:1em 0;padding-left:1em;color:#555}
@page{margin:2cm}</style></head><body>${ed.current!.innerHTML}</body></html>`;
  const saveHtml = () => download(fullHtml(), (name || "Документ") + ".html", "text/html;charset=utf-8");
  const print = () => {
    const fr = document.createElement("iframe");
    fr.style.cssText = "position:fixed;right:0;bottom:0;width:0;height:0;border:0";
    document.body.appendChild(fr);
    const d = fr.contentWindow!.document;
    d.open();
    d.write(fullHtml());
    d.close();
    setTimeout(() => {
      fr.contentWindow!.focus();
      fr.contentWindow!.print();
      setTimeout(() => fr.remove(), 2000);
    }, 300);
  };

  const insertImage = async () => {
    const [f] = await pickFile("image/*");
    if (!f) return;
    exec("insertImage", await readAsDataURL(f));
  };
  const insertTable = () => {
    let h = '<table><tbody>';
    for (let r = 0; r < tbl.r; r++) {
      h += "<tr>";
      for (let c = 0; c < tbl.c; c++) h += r === 0 ? "<th>&nbsp;</th>" : "<td>&nbsp;</td>";
      h += "</tr>";
    }
    h += "</tbody></table><p><br></p>";
    exec("insertHTML", h);
    setPanel(null);
  };
  const insertLink = () => {
    restore();
    const sel = window.getSelection();
    if (sel && sel.isCollapsed) exec("insertHTML", `<a href="${esc(url)}">${esc(url)}</a>`);
    else exec("createLink", url);
    setPanel(null);
  };

  const findNext = () => {
    if (!find.q) return;
    ed.current?.focus();
    const w = window as unknown as { find: (s: string, c?: boolean, b?: boolean, wrap?: boolean) => boolean };
    if (!w.find(find.q, false, false, true)) say("Ничего не найдено");
  };
  const replaceAll = () => {
    if (!find.q || !ed.current) return;
    let n = 0;
    const walker = document.createTreeWalker(ed.current, NodeFilter.SHOW_TEXT);
    const nodes: Text[] = [];
    while (walker.nextNode()) nodes.push(walker.currentNode as Text);
    nodes.forEach((t) => {
      const parts = t.data.split(find.q);
      if (parts.length > 1) {
        n += parts.length - 1;
        t.data = parts.join(find.rep);
      }
    });
    after();
    say(n ? `Заменено: ${n}` : "Ничего не найдено");
  };

  const insertHr = () => exec("insertHorizontalRule");

  return (
    <div className="h-full flex flex-col bg-slate-100">
      {/* Header */}
      <div className="bg-white border-b border-slate-200 px-4 py-2 flex flex-wrap items-center gap-2">
        <div className="h-9 w-9 rounded-lg bg-blue-600 text-white flex items-center justify-center">
          <FileText size={20} />
        </div>
        <input
          value={name}
          onChange={(e) => {
            setName(e.target.value);
            persist();
          }}
          className="text-base font-semibold text-slate-800 bg-transparent border border-transparent hover:border-slate-300 focus:border-blue-400 rounded px-2 h-8 w-56 outline-none"
        />
        <div className="flex-1" />
        <Btn title="Новый документ" onClick={newDoc}>
          <FilePlus size={16} /> Новый
        </Btn>
        <Btn title="Открыть DOCX / HTML / TXT" onClick={openFile}>
          <FolderOpen size={16} /> Открыть
        </Btn>
        <Btn title="Печать / сохранить как PDF" onClick={print}>
          <Printer size={16} /> PDF / печать
        </Btn>
        <Btn title="Сохранить как HTML" onClick={saveHtml}>
          HTML
        </Btn>
        <PrimaryBtn onClick={saveDocx}>
          <Download size={16} /> Скачать DOCX
        </PrimaryBtn>
      </div>

      {/* Toolbar */}
      <div className="bg-white border-b border-slate-200 px-3 py-1.5 flex flex-wrap items-center gap-0.5">
        <Btn title="Отменить (Ctrl+Z)" onClick={() => exec("undo")}>
          <Undo2 size={16} />
        </Btn>
        <Btn title="Повторить (Ctrl+Y)" onClick={() => exec("redo")}>
          <Redo2 size={16} />
        </Btn>
        <Sep />
        <Select
          title="Стиль"
          width="w-36"
          value={fmt.block}
          onChange={(v) => exec("formatBlock", v)}
          options={[
            { value: "p", label: "Обычный текст" },
            { value: "h1", label: "Заголовок 1" },
            { value: "h2", label: "Заголовок 2" },
            { value: "h3", label: "Заголовок 3" },
            { value: "h4", label: "Заголовок 4" },
            { value: "blockquote", label: "Цитата" },
          ]}
        />
        <Select
          title="Шрифт"
          width="w-36"
          value={FONTS.includes(fmt.font) ? fmt.font : FONTS[0]}
          onChange={(v) => exec("fontName", v)}
          options={FONTS.map((f) => ({ value: f, label: f }))}
        />
        <Select
          title="Размер шрифта"
          width="w-16"
          value={SIZES.includes(+fmt.size) ? fmt.size : "11"}
          onChange={(v) => setSize(+v)}
          options={SIZES.map((s) => ({ value: String(s), label: String(s) }))}
        />
        <Sep />
        <Btn title="Жирный (Ctrl+B)" active={fmt.b} onClick={() => exec("bold")}>
          <Bold size={16} />
        </Btn>
        <Btn title="Курсив (Ctrl+I)" active={fmt.i} onClick={() => exec("italic")}>
          <Italic size={16} />
        </Btn>
        <Btn title="Подчёркнутый (Ctrl+U)" active={fmt.u} onClick={() => exec("underline")}>
          <Underline size={16} />
        </Btn>
        <Btn title="Зачёркнутый" active={fmt.s} onClick={() => exec("strikeThrough")}>
          <Strikethrough size={16} />
        </Btn>
        <Btn title="Подстрочный" active={fmt.sub} onClick={() => exec("subscript")}>
          <Subscript size={16} />
        </Btn>
        <Btn title="Надстрочный" active={fmt.sup} onClick={() => exec("superscript")}>
          <Superscript size={16} />
        </Btn>
        <ColorPick title="Цвет текста" value="#dc2626" onChange={(v) => exec("foreColor", v)} icon={<Type size={15} />} />
        <ColorPick title="Выделение цветом" value="#fde047" onChange={(v) => exec("hiliteColor", v)} icon={<Highlighter size={15} />} />
        <Sep />
        <Btn title="По левому краю" active={fmt.al === "left"} onClick={() => exec("justifyLeft")}>
          <AlignLeft size={16} />
        </Btn>
        <Btn title="По центру" active={fmt.al === "center"} onClick={() => exec("justifyCenter")}>
          <AlignCenter size={16} />
        </Btn>
        <Btn title="По правому краю" active={fmt.al === "right"} onClick={() => exec("justifyRight")}>
          <AlignRight size={16} />
        </Btn>
        <Btn title="По ширине" active={fmt.al === "justify"} onClick={() => exec("justifyFull")}>
          <AlignJustify size={16} />
        </Btn>
        <Sep />
        <Btn title="Маркированный список" active={fmt.ul} onClick={() => exec("insertUnorderedList")}>
          <List size={16} />
        </Btn>
        <Btn title="Нумерованный список" active={fmt.ol} onClick={() => exec("insertOrderedList")}>
          <ListOrdered size={16} />
        </Btn>
        <Btn title="Уменьшить отступ" onClick={() => exec("outdent")}>
          <IndentDecrease size={16} />
        </Btn>
        <Btn title="Увеличить отступ" onClick={() => exec("indent")}>
          <IndentIncrease size={16} />
        </Btn>
        <Sep />
        <Btn title="Вставить таблицу" active={panel === "table"} onClick={() => setPanel(panel === "table" ? null : "table")}>
          <Table size={16} />
        </Btn>
        <Btn title="Вставить изображение" onClick={insertImage}>
          <ImagePlus size={16} />
        </Btn>
        <Btn title="Вставить ссылку" active={panel === "link"} onClick={() => setPanel(panel === "link" ? null : "link")}>
          <Link2 size={16} />
        </Btn>
        <Btn title="Горизонтальная линия" onClick={insertHr}>
          <Minus size={16} />
        </Btn>
        <Btn title="Цитата" onClick={() => exec("formatBlock", "blockquote")}>
          <Quote size={16} />
        </Btn>
        <Btn title="Очистить форматирование" onClick={() => exec("removeFormat")}>
          <RemoveFormatting size={16} />
        </Btn>
        <Btn title="Найти и заменить" active={panel === "find"} onClick={() => setPanel(panel === "find" ? null : "find")}>
          <Search size={16} />
        </Btn>
      </div>

      {panel && (
        <div className="bg-blue-50 border-b border-blue-100 px-4 py-2 flex flex-wrap items-center gap-2 text-sm fade-in">
          {panel === "table" && (
            <>
              <span className="text-slate-600">Строк:</span>
              <input type="number" min={1} max={30} value={tbl.r} onChange={(e) => setTbl({ ...tbl, r: Math.max(1, +e.target.value) })} className="w-16 h-8 border border-slate-300 rounded px-2" />
              <span className="text-slate-600">Столбцов:</span>
              <input type="number" min={1} max={12} value={tbl.c} onChange={(e) => setTbl({ ...tbl, c: Math.max(1, +e.target.value) })} className="w-16 h-8 border border-slate-300 rounded px-2" />
              <PrimaryBtn onClick={insertTable}>Вставить таблицу</PrimaryBtn>
            </>
          )}
          {panel === "link" && (
            <>
              <span className="text-slate-600">Адрес:</span>
              <input value={url} onChange={(e) => setUrl(e.target.value)} className="w-80 h-8 border border-slate-300 rounded px-2" />
              <PrimaryBtn onClick={insertLink}>Вставить ссылку</PrimaryBtn>
              <Btn onClick={() => exec("unlink")}>Убрать ссылку</Btn>
            </>
          )}
          {panel === "find" && (
            <>
              <input placeholder="Найти…" value={find.q} onChange={(e) => setFind({ ...find, q: e.target.value })} onKeyDown={(e) => e.key === "Enter" && findNext()} className="w-48 h-8 border border-slate-300 rounded px-2" />
              <Btn onClick={findNext}>Найти далее</Btn>
              <input placeholder="Заменить на…" value={find.rep} onChange={(e) => setFind({ ...find, rep: e.target.value })} className="w-48 h-8 border border-slate-300 rounded px-2" />
              <PrimaryBtn onClick={replaceAll}>Заменить все</PrimaryBtn>
            </>
          )}
          <button className="ml-auto text-slate-500 hover:text-slate-800" onClick={() => setPanel(null)}>
            ✕
          </button>
        </div>
      )}

      {/* Page */}
      <div className="flex-1 overflow-auto py-8" onMouseDown={(e) => e.target === e.currentTarget && ed.current?.focus()}>
        <div style={{ zoom: zoom / 100 }} className="mx-auto" >
          <div
            ref={ed}
            contentEditable
            suppressContentEditableWarning
            spellCheck
            onInput={after}
            onPaste={(e) => {
              const f = Array.from(e.clipboardData.files).find((x) => x.type.startsWith("image/"));
              if (f) {
                e.preventDefault();
                readAsDataURL(f).then((u) => exec("insertImage", u));
              }
            }}
            className="doc-editor bg-white shadow-lg ring-1 ring-slate-200 mx-auto"
            style={{ width: 794, minHeight: 1123, padding: "72px 76px" }}
          />
        </div>
      </div>

      {/* Status */}
      <div className="bg-white border-t border-slate-200 px-4 h-8 flex items-center text-xs text-slate-500 gap-4">
        <span>Слов: {stats.w}</span>
        <span>Символов: {stats.c}</span>
        <span className="text-emerald-600">● Автосохранение включено</span>
        <div className="flex-1" />
        <button className="px-1.5 hover:bg-slate-100 rounded" onClick={() => setZoom(Math.max(50, zoom - 10))}>
          −
        </button>
        <input type="range" min={50} max={200} step={10} value={zoom} onChange={(e) => setZoom(+e.target.value)} className="w-28" />
        <button className="px-1.5 hover:bg-slate-100 rounded" onClick={() => setZoom(Math.min(200, zoom + 10))}>
          +
        </button>
        <span className="w-10 text-right">{zoom}%</span>
      </div>
      <Toast msg={toast} />
    </div>
  );
}
