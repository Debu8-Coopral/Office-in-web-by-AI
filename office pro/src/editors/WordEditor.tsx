import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { EditorContent, useEditor, useEditorState } from "@tiptap/react";
import type { Editor } from "@tiptap/react";
import StarterKit from "@tiptap/starter-kit";
import TextAlign from "@tiptap/extension-text-align";
import { TextStyleKit } from "@tiptap/extension-text-style";
import Highlight from "@tiptap/extension-highlight";
import { TableKit } from "@tiptap/extension-table";
import Image from "@tiptap/extension-image";
import Subscript from "@tiptap/extension-subscript";
import Superscript from "@tiptap/extension-superscript";
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  Baseline,
  Bold,
  ChevronDown,
  Download,
  Eraser,
  FilePlus2,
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
  Search,
  Strikethrough,
  Subscript as SubIcon,
  Superscript as SupIcon,
  Table2,
  Underline as UnderlineIcon,
  Undo2,
} from "lucide-react";
import { Btn, ColorMenu, Dropdown, MenuItem, MenuSep, Modal, Select, Sep, TBtn, Toast, useToast } from "@/components/ui";
import { DOC_CSS, htmlDocument } from "@/lib/docCss";
import { baseName, downloadBlob, escapeHtml, extOf, imageFileToDataURL, lsGet, lsSet, pickFile, printHtml } from "@/lib/files";
import type { Incoming } from "@/App";

const LS_KEY = "office.doc.v1";

const WELCOME = `
<h1>Добро пожаловать в редактор документов</h1>
<p>Это полноценный текстовый редактор: <strong>жирный</strong>, <em>курсив</em>, <u>подчёркнутый</u> и <s>зачёркнутый</s> текст, <span style="color: #dc2626">цветной текст</span> и <mark data-color="#fef08a" style="background-color: #fef08a">выделение маркером</mark>.</p>
<h2>Что умеет редактор</h2>
<ul><li><p>Заголовки, списки (маркированные и нумерованные), цитаты</p></li><li><p>Таблицы, изображения и гиперссылки</p></li><li><p>Открытие и сохранение файлов <strong>.docx</strong>, .html, .txt</p></li><li><p>Поиск и замена, печать и экспорт в PDF</p></li></ul>
<blockquote><p>Начните печатать или откройте существующий файл через меню «Файл».</p></blockquote>
<table><tbody><tr><th><p>Функция</p></th><th><p>Горячие клавиши</p></th></tr><tr><td><p>Жирный</p></td><td><p>Ctrl + B</p></td></tr><tr><td><p>Курсив</p></td><td><p>Ctrl + I</p></td></tr><tr><td><p>Отменить</p></td><td><p>Ctrl + Z</p></td></tr></tbody></table>
<p></p>
`;

const FONTS = ["Arial", "Times New Roman", "Georgia", "Verdana", "Tahoma", "Trebuchet MS", "Courier New", "Comic Sans MS", "Roboto"];
const SIZES = ["8", "9", "10", "11", "12", "14", "16", "18", "20", "24", "28", "32", "36", "48", "72"];

function Toolbar({ editor, onLink, onImage, onFind }: { editor: Editor; onLink: () => void; onImage: () => void; onFind: () => void }) {
  const st = useEditorState({
    editor,
    selector: ({ editor: e }) => {
      const ts = e.getAttributes("textStyle");
      return {
        bold: e.isActive("bold"),
        italic: e.isActive("italic"),
        underline: e.isActive("underline"),
        strike: e.isActive("strike"),
        sub: e.isActive("subscript"),
        sup: e.isActive("superscript"),
        h: e.isActive("heading", { level: 1 }) ? "1" : e.isActive("heading", { level: 2 }) ? "2" : e.isActive("heading", { level: 3 }) ? "3" : "p",
        ul: e.isActive("bulletList"),
        ol: e.isActive("orderedList"),
        bq: e.isActive("blockquote"),
        left: e.isActive({ textAlign: "left" }),
        center: e.isActive({ textAlign: "center" }),
        right: e.isActive({ textAlign: "right" }),
        justify: e.isActive({ textAlign: "justify" }),
        link: e.isActive("link"),
        inTable: e.isActive("table"),
        color: (ts.color as string | undefined) ?? "#111827",
        hl: (e.getAttributes("highlight").color as string | undefined) ?? "#fef08a",
        font: ((ts.fontFamily as string | undefined) ?? "").split(",")[0].replace(/["']/g, "").trim(),
        size: ((ts.fontSize as string | undefined) ?? "").replace("pt", ""),
        canUndo: e.can().undo(),
        canRedo: e.can().redo(),
      };
    },
  });
  const c = () => editor.chain().focus();

  return (
    <div className="flex flex-wrap items-center gap-x-0.5 gap-y-1 border-b border-slate-200 bg-slate-50 px-3 py-1.5">
      <TBtn icon={Undo2} title="Отменить (Ctrl+Z)" disabled={!st.canUndo} onClick={() => c().undo().run()} />
      <TBtn icon={Redo2} title="Повторить (Ctrl+Y)" disabled={!st.canRedo} onClick={() => c().redo().run()} />
      <Sep />
      <Select
        title="Стиль абзаца"
        value={st.h}
        className="w-36"
        onChange={(v) => (v === "p" ? c().setParagraph().run() : c().setHeading({ level: Number(v) as 1 | 2 | 3 }).run())}
        options={[
          { value: "p", label: "Обычный текст" },
          { value: "1", label: "Заголовок 1" },
          { value: "2", label: "Заголовок 2" },
          { value: "3", label: "Заголовок 3" },
        ]}
      />
      <Select
        title="Шрифт"
        value={FONTS.includes(st.font) ? st.font : ""}
        className="w-36"
        onChange={(v) => (v ? c().setFontFamily(v).run() : c().unsetFontFamily().run())}
        options={[{ value: "", label: "Шрифт по умолч." }, ...FONTS.map((f) => ({ value: f, label: f }))]}
      />
      <Select
        title="Размер шрифта (пт)"
        value={SIZES.includes(st.size) ? st.size : ""}
        className="w-[64px]"
        onChange={(v) => (v ? c().setFontSize(v + "pt").run() : c().unsetFontSize().run())}
        options={[{ value: "", label: "11" }, ...SIZES.map((s) => ({ value: s, label: s }))]}
      />
      <Sep />
      <TBtn icon={Bold} title="Жирный (Ctrl+B)" active={st.bold} onClick={() => c().toggleBold().run()} />
      <TBtn icon={Italic} title="Курсив (Ctrl+I)" active={st.italic} onClick={() => c().toggleItalic().run()} />
      <TBtn icon={UnderlineIcon} title="Подчёркнутый (Ctrl+U)" active={st.underline} onClick={() => c().toggleUnderline().run()} />
      <TBtn icon={Strikethrough} title="Зачёркнутый" active={st.strike} onClick={() => c().toggleStrike().run()} />
      <TBtn icon={SubIcon} title="Подстрочный" active={st.sub} onClick={() => c().toggleSubscript().run()} />
      <TBtn icon={SupIcon} title="Надстрочный" active={st.sup} onClick={() => c().toggleSuperscript().run()} />
      <ColorMenu icon={Baseline} title="Цвет текста" value={st.color} onChange={(v) => (v ? c().setColor(v).run() : c().unsetColor().run())} />
      <ColorMenu icon={Highlighter} title="Цвет выделения" value={st.hl} allowNone onChange={(v) => (v ? c().setHighlight({ color: v }).run() : c().unsetHighlight().run())} />
      <Sep />
      <TBtn icon={AlignLeft} title="По левому краю" active={st.left} onClick={() => c().setTextAlign("left").run()} />
      <TBtn icon={AlignCenter} title="По центру" active={st.center} onClick={() => c().setTextAlign("center").run()} />
      <TBtn icon={AlignRight} title="По правому краю" active={st.right} onClick={() => c().setTextAlign("right").run()} />
      <TBtn icon={AlignJustify} title="По ширине" active={st.justify} onClick={() => c().setTextAlign("justify").run()} />
      <Sep />
      <TBtn icon={List} title="Маркированный список" active={st.ul} onClick={() => c().toggleBulletList().run()} />
      <TBtn icon={ListOrdered} title="Нумерованный список" active={st.ol} onClick={() => c().toggleOrderedList().run()} />
      <TBtn icon={IndentDecrease} title="Уменьшить отступ" onClick={() => c().liftListItem("listItem").run()} />
      <TBtn icon={IndentIncrease} title="Увеличить отступ" onClick={() => c().sinkListItem("listItem").run()} />
      <TBtn icon={Quote} title="Цитата" active={st.bq} onClick={() => c().toggleBlockquote().run()} />
      <Sep />
      <TBtn icon={Link2} title="Ссылка" active={st.link} onClick={onLink} />
      <TBtn icon={ImagePlus} title="Вставить изображение" onClick={onImage} />
      <TBtn icon={Minus} title="Горизонтальная линия" onClick={() => c().setHorizontalRule().run()} />
      <Dropdown trigger={(_o, t) => <TBtn icon={Table2} title="Таблица" active={st.inTable} onClick={t} text="Таблица" />}>
        {(close) => (
          <>
            <MenuItem label="Вставить таблицу 3×3" onClick={() => (close(), c().insertTable({ rows: 3, cols: 3, withHeaderRow: true }).run())} />
            <MenuItem label="Вставить таблицу 5×4" onClick={() => (close(), c().insertTable({ rows: 5, cols: 4, withHeaderRow: true }).run())} />
            <MenuSep />
            <MenuItem disabled={!st.inTable} label="Добавить строку ниже" onClick={() => (close(), c().addRowAfter().run())} />
            <MenuItem disabled={!st.inTable} label="Добавить строку выше" onClick={() => (close(), c().addRowBefore().run())} />
            <MenuItem disabled={!st.inTable} label="Добавить столбец справа" onClick={() => (close(), c().addColumnAfter().run())} />
            <MenuItem disabled={!st.inTable} label="Добавить столбец слева" onClick={() => (close(), c().addColumnBefore().run())} />
            <MenuItem disabled={!st.inTable} label="Объединить ячейки" onClick={() => (close(), c().mergeCells().run())} />
            <MenuItem disabled={!st.inTable} label="Разделить ячейку" onClick={() => (close(), c().splitCell().run())} />
            <MenuItem disabled={!st.inTable} label="Строка заголовка вкл/выкл" onClick={() => (close(), c().toggleHeaderRow().run())} />
            <MenuSep />
            <MenuItem danger disabled={!st.inTable} label="Удалить строку" onClick={() => (close(), c().deleteRow().run())} />
            <MenuItem danger disabled={!st.inTable} label="Удалить столбец" onClick={() => (close(), c().deleteColumn().run())} />
            <MenuItem danger disabled={!st.inTable} label="Удалить таблицу" onClick={() => (close(), c().deleteTable().run())} />
          </>
        )}
      </Dropdown>
      <Sep />
      <TBtn icon={Search} title="Найти и заменить" onClick={onFind} />
      <TBtn icon={Eraser} title="Очистить форматирование" onClick={() => c().unsetAllMarks().clearNodes().run()} />
    </div>
  );
}

/* ───── поиск и замена ───── */
function findRanges(editor: Editor, q: string, matchCase: boolean) {
  const res: { from: number; to: number }[] = [];
  if (!q) return res;
  const needle = matchCase ? q : q.toLowerCase();
  editor.state.doc.descendants((node, pos) => {
    if (!node.isText || !node.text) return;
    const hay = matchCase ? node.text : node.text.toLowerCase();
    let i = hay.indexOf(needle);
    while (i >= 0) {
      res.push({ from: pos + i, to: pos + i + q.length });
      i = hay.indexOf(needle, i + q.length);
    }
  });
  return res;
}

function FindModal({ editor, onClose }: { editor: Editor; onClose: () => void }) {
  const [q, setQ] = useState("");
  const [rep, setRep] = useState("");
  const [mc, setMc] = useState(false);
  const [info, setInfo] = useState("");

  const next = () => {
    const r = findRanges(editor, q, mc);
    if (!r.length) return setInfo("Ничего не найдено");
    const pos = editor.state.selection.to;
    const m = r.find((x) => x.from >= pos) ?? r[0];
    editor.chain().setTextSelection(m).scrollIntoView().run();
    setInfo(`Найдено: ${r.length}`);
  };
  const replaceOne = () => {
    const { from, to } = editor.state.selection;
    const r = findRanges(editor, q, mc);
    if (r.some((x) => x.from === from && x.to === to)) editor.chain().insertContentAt({ from, to }, rep).run();
    next();
  };
  const replaceAll = () => {
    const r = findRanges(editor, q, mc);
    if (!r.length) return setInfo("Ничего не найдено");
    const tr = editor.state.tr;
    for (let i = r.length - 1; i >= 0; i--) {
      if (rep) tr.insertText(rep, r[i].from, r[i].to);
      else tr.delete(r[i].from, r[i].to);
    }
    editor.view.dispatch(tr);
    setInfo(`Заменено: ${r.length}`);
  };

  return (
    <Modal title="Найти и заменить" onClose={onClose} width={420}>
      <div className="space-y-3">
        <input autoFocus value={q} onChange={(e) => setQ(e.target.value)} onKeyDown={(e) => e.key === "Enter" && next()} placeholder="Найти" className="h-9 w-full rounded-lg border border-slate-300 px-3 text-sm outline-none focus:border-blue-500" />
        <input value={rep} onChange={(e) => setRep(e.target.value)} placeholder="Заменить на" className="h-9 w-full rounded-lg border border-slate-300 px-3 text-sm outline-none focus:border-blue-500" />
        <label className="flex items-center gap-2 text-sm text-slate-600">
          <input type="checkbox" checked={mc} onChange={(e) => setMc(e.target.checked)} /> Учитывать регистр
        </label>
        <div className="flex flex-wrap items-center gap-2">
          <Btn variant="primary" onClick={next}>Найти далее</Btn>
          <Btn onClick={replaceOne}>Заменить</Btn>
          <Btn onClick={replaceAll}>Заменить все</Btn>
          <span className="text-sm text-slate-500">{info}</span>
        </div>
      </div>
    </Modal>
  );
}

/* ───── основной компонент ───── */
export default function WordEditor({ incoming }: { incoming: Incoming | null }) {
  const saved = useMemo(() => lsGet<{ html: string; title: string } | null>(LS_KEY, null), []);
  const [title, setTitle] = useState(saved?.title ?? "Документ");
  const [zoom, setZoom] = useState(1);
  const [findOpen, setFindOpen] = useState(false);
  const [stats, setStats] = useState({ words: 0, chars: 0 });
  const toast = useToast();
  const titleRef = useRef(title);
  titleRef.current = title;
  const timer = useRef<number | undefined>(undefined);
  const handled = useRef(-1);

  const editor = useEditor({
    extensions: [
      StarterKit.configure({ link: { openOnClick: false, autolink: true } }),
      TextAlign.configure({ types: ["heading", "paragraph"] }),
      TextStyleKit,
      Highlight.configure({ multicolor: true }),
      TableKit.configure({ table: { resizable: true } }),
      Image.configure({ allowBase64: true }),
      Subscript,
      Superscript,
    ],
    content: saved?.html ?? WELCOME,
    editorProps: { attributes: { class: "doc-content outline-none", spellcheck: "true" } },
    onCreate: ({ editor: e }) => updateStats(e),
    onUpdate: ({ editor: e }) => {
      updateStats(e);
      window.clearTimeout(timer.current);
      timer.current = window.setTimeout(() => lsSet(LS_KEY, { html: e.getHTML(), title: titleRef.current }), 700);
    },
  });

  function updateStats(e: Editor) {
    const t = e.state.doc.textBetween(0, e.state.doc.content.size, " ", " ");
    setStats({ words: t.trim() ? t.trim().split(/\s+/).length : 0, chars: t.length });
  }

  useEffect(() => {
    const t = setTimeout(() => editor && lsSet(LS_KEY, { html: editor.getHTML(), title }), 400);
    return () => clearTimeout(t);
  }, [title, editor]);

  const openFile = useCallback(
    async (file: File) => {
      if (!editor) return;
      const ext = extOf(file.name);
      try {
        let html = "";
        if (ext === "docx") {
          const m: any = await import("mammoth/mammoth.browser.js");
          const mammoth = m.default ?? m;
          const res = await mammoth.convertToHtml({ arrayBuffer: await file.arrayBuffer() });
          html = res.value;
        } else if (ext === "html" || ext === "htm") {
          const t = await file.text();
          const b = /<body[^>]*>([\s\S]*)<\/body>/i.exec(t);
          html = b ? b[1] : t;
        } else {
          const t = await file.text();
          html = t.split(/\r?\n/).map((l) => `<p>${escapeHtml(l)}</p>`).join("");
        }
        editor.commands.setContent(html || "<p></p>");
        setTitle(baseName(file.name));
        toast.show(`Открыт файл «${file.name}»`);
      } catch (e) {
        console.error(e);
        toast.show("Не удалось открыть файл");
      }
    },
    [editor] // eslint-disable-line react-hooks/exhaustive-deps
  );

  useEffect(() => {
    if (!editor || !incoming || incoming.kind !== "word" || handled.current === incoming.id) return;
    handled.current = incoming.id;
    if (incoming.file) openFile(incoming.file);
    else if (incoming.create) {
      editor.commands.setContent("<p></p>");
      setTitle("Новый документ");
    }
  }, [incoming, editor, openFile]);

  if (!editor) return null;

  const setLink = () => {
    const prev = editor.getAttributes("link").href as string | undefined;
    const url = prompt("Адрес ссылки (пусто — удалить):", prev ?? "https://");
    if (url === null) return;
    if (url.trim() === "") editor.chain().focus().extendMarkRange("link").unsetLink().run();
    else editor.chain().focus().extendMarkRange("link").setLink({ href: url.trim() }).run();
  };
  const addImage = async () => {
    const [f] = await pickFile("image/*");
    if (!f) return;
    const { src } = await imageFileToDataURL(f);
    editor.chain().focus().setImage({ src, alt: f.name }).run();
  };

  const saveDocx = async () => {
    try {
      const { toDocxBlob } = await import("@/lib/docxExport");
      const blob = await toDocxBlob(editor.getJSON() as never, title);
      downloadBlob(blob, `${title}.docx`);
      toast.show("Документ сохранён в формате .docx");
    } catch (e) {
      console.error(e);
      toast.show("Ошибка при сохранении .docx");
    }
  };

  return (
    <div className="flex h-full min-h-0 flex-col bg-slate-100">
      <style>{DOC_CSS}</style>
      <div className="flex flex-wrap items-center gap-x-1 gap-y-1 border-b border-slate-200 bg-white px-3 py-1.5">
        <FileText size={20} className="mr-1 text-blue-600" />
        <input
          value={title}
          onChange={(e) => setTitle(e.target.value)}
          className="mr-2 h-8 w-52 rounded-md border border-transparent bg-transparent px-2 text-sm font-medium text-slate-800 outline-none hover:border-slate-300 focus:border-blue-500 focus:bg-white"
        />
        <Dropdown trigger={(_o, t) => <TBtn title="Файл" onClick={t} text="Файл" icon={ChevronDown} className="flex-row-reverse font-medium" />}>
          {(close) => (
            <>
              <MenuItem
                icon={FilePlus2}
                label="Новый документ"
                onClick={() => {
                  close();
                  if (confirm("Создать новый документ? Несохранённые изменения будут потеряны.")) {
                    editor.commands.setContent("<p></p>");
                    setTitle("Новый документ");
                  }
                }}
              />
              <MenuItem
                icon={FolderOpen}
                label="Открыть (docx, html, txt)…"
                onClick={async () => {
                  close();
                  const [f] = await pickFile(".docx,.html,.htm,.txt,.md");
                  if (f) openFile(f);
                }}
              />
              <MenuSep />
              <MenuItem icon={Download} label="Сохранить как .docx" onClick={() => (close(), saveDocx())} />
              <MenuItem icon={Download} label="Сохранить как .html" onClick={() => (close(), downloadBlob(new Blob([htmlDocument(title, editor.getHTML())], { type: "text/html" }), `${title}.html`))} />
              <MenuItem icon={Download} label="Сохранить как .txt" onClick={() => (close(), downloadBlob(new Blob([editor.getText({ blockSeparator: "\n" })], { type: "text/plain;charset=utf-8" }), `${title}.txt`))} />
              <MenuSep />
              <MenuItem icon={Printer} label="Печать / сохранить в PDF" onClick={() => (close(), printHtml(htmlDocument(title, editor.getHTML(), true)))} />
            </>
          )}
        </Dropdown>
        <div className="ml-auto flex items-center gap-2 text-xs text-slate-500">
          Масштаб
          <Select
            value={String(zoom)}
            onChange={(v) => setZoom(Number(v))}
            options={[0.5, 0.75, 1, 1.25, 1.5, 2].map((z) => ({ value: String(z), label: `${z * 100}%` }))}
          />
        </div>
      </div>
      <Toolbar editor={editor} onLink={setLink} onImage={addImage} onFind={() => setFindOpen(true)} />

      <div className="min-h-0 flex-1 overflow-auto px-4 py-6">
        <div
          className="mx-auto bg-white shadow-[0_2px_12px_rgba(15,23,42,0.18)] ring-1 ring-slate-200"
          style={{ width: 794, minHeight: 1123, padding: "76px 82px", zoom }}
          onClick={(e) => e.target === e.currentTarget && editor.chain().focus("end").run()}
        >
          <EditorContent editor={editor} />
        </div>
      </div>

      <div className="flex items-center justify-between border-t border-slate-200 bg-white px-4 py-1 text-xs text-slate-500">
        <span>
          Слов: <b>{stats.words}</b> · Символов: <b>{stats.chars}</b>
        </span>
        <span>Автосохранение включено</span>
      </div>
      {findOpen && <FindModal editor={editor} onClose={() => setFindOpen(false)} />}
      <Toast msg={toast.msg} />
    </div>
  );
}
