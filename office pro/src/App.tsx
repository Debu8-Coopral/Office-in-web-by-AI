import { useCallback, useEffect, useRef, useState } from "react";
import {
  ArrowRight,
  FilePlus2,
  FileSpreadsheet,
  FileText,
  FileType,
  FolderOpen,
  House,
  Presentation,
  Sparkles,
  UploadCloud,
  type LucideIcon,
} from "lucide-react";
import WordEditor from "@/editors/WordEditor";
import SheetEditor from "@/editors/SheetEditor";
import SlideEditor from "@/editors/SlideEditor";
import PdfEditor from "@/editors/PdfEditor";
import { kindOf, pickFile, type Kind } from "@/lib/files";
import { cn } from "@/utils/cn";

export interface Incoming {
  kind: Kind;
  id: number;
  file?: File;
  create?: boolean;
}
type Tab = "home" | Kind;

interface AppInfo {
  kind: Kind;
  title: string;
  short: string;
  desc: string;
  icon: LucideIcon;
  text: string;
  dot: string;
  ring: string;
  grad: string;
  formats: string;
  accept: string;
  features: string[];
}

const APPS: AppInfo[] = [
  {
    kind: "word",
    title: "Документы",
    short: "Документ",
    desc: "Текстовый редактор уровня Word: форматирование, таблицы, изображения, списки.",
    icon: FileText,
    text: "text-blue-600",
    dot: "bg-blue-500",
    ring: "hover:ring-blue-300",
    grad: "from-blue-500 to-indigo-600",
    formats: ".docx · .html · .txt",
    accept: ".docx,.html,.htm,.txt,.md",
    features: ["Шрифты, цвета, выравнивание", "Таблицы и изображения", "Поиск и замена", "Экспорт в DOCX и PDF"],
  },
  {
    kind: "excel",
    title: "Таблицы",
    short: "Таблица",
    desc: "Электронные таблицы с формулами, форматами, сортировкой и диаграммами.",
    icon: FileSpreadsheet,
    text: "text-emerald-600",
    dot: "bg-emerald-500",
    ring: "hover:ring-emerald-300",
    grad: "from-emerald-500 to-teal-600",
    formats: ".xlsx · .xls · .csv · .ods",
    accept: ".xlsx,.xls,.csv,.tsv,.ods",
    features: ["Более 80 функций: СУММ, ЕСЛИ, ВПР…", "Несколько листов", "Диаграммы и сортировка", "Импорт и экспорт XLSX"],
  },
  {
    kind: "slides",
    title: "Презентации",
    short: "Презентация",
    desc: "Слайды с фигурами, картинками, темами и полноэкранным показом.",
    icon: Presentation,
    text: "text-orange-600",
    dot: "bg-orange-500",
    ring: "hover:ring-orange-300",
    grad: "from-orange-500 to-rose-500",
    formats: ".pptx",
    accept: ".pptx",
    features: ["Темы и градиентные фоны", "Фигуры, текст, изображения", "Режим показа", "Импорт и экспорт PPTX"],
  },
  {
    kind: "pdf",
    title: "PDF",
    short: "PDF",
    desc: "Правка существующего текста, аннотации, подпись и управление страницами.",
    icon: FileType,
    text: "text-red-600",
    dot: "bg-red-500",
    ring: "hover:ring-red-300",
    grad: "from-red-500 to-pink-600",
    formats: ".pdf",
    accept: ".pdf",
    features: ["Редактирование текста в PDF", "Маркер, фигуры, рисование", "Подпись и изображения", "Страницы: порядок, поворот, слияние"],
  },
];

function Home({ onOpenTab, onCreate, onOpenFile }: { onOpenTab: (k: Kind) => void; onCreate: (k: Kind) => void; onOpenFile: (k?: Kind) => void }) {
  return (
    <div className="h-full overflow-auto bg-gradient-to-b from-slate-50 via-white to-slate-100">
      <div className="mx-auto max-w-6xl px-6 py-10">
        <div className="text-center">
          <div className="mx-auto mb-4 inline-flex items-center gap-2 rounded-full border border-indigo-200 bg-white px-3 py-1 text-xs font-medium text-indigo-600 shadow-sm">
            <Sparkles size={14} /> Работает прямо в браузере — файлы не покидают ваш компьютер
          </div>
          <h1 className="text-4xl font-bold tracking-tight text-slate-900 sm:text-5xl">
            Все офисные документы <span className="bg-gradient-to-r from-blue-600 via-emerald-500 to-orange-500 bg-clip-text text-transparent">в одном окне</span>
          </h1>
          <p className="mx-auto mt-4 max-w-2xl text-lg text-slate-600">Редактируйте тексты, таблицы, презентации и PDF-файлы. Откройте существующий файл или начните с чистого листа.</p>
          <div className="mt-6 flex justify-center">
            <button
              onClick={() => onOpenFile()}
              className="group flex items-center gap-3 rounded-2xl border-2 border-dashed border-slate-300 bg-white px-8 py-5 text-left shadow-sm transition hover:border-indigo-400 hover:bg-indigo-50/40"
            >
              <UploadCloud size={32} className="text-indigo-500 transition group-hover:scale-110" />
              <span>
                <span className="block text-base font-semibold text-slate-800">Открыть файл</span>
                <span className="block text-sm text-slate-500">или перетащите его в окно · docx, xlsx, csv, pptx, pdf</span>
              </span>
            </button>
          </div>
        </div>

        <div className="mt-10 grid gap-5 sm:grid-cols-2 lg:grid-cols-4">
          {APPS.map((a) => (
            <div key={a.kind} className={cn("group flex flex-col overflow-hidden rounded-2xl bg-white shadow-sm ring-1 ring-slate-200 transition hover:-translate-y-0.5 hover:shadow-xl", a.ring)}>
              <div className={cn("flex h-24 items-center justify-center bg-gradient-to-br text-white", a.grad)}>
                <a.icon size={44} strokeWidth={1.6} className="drop-shadow" />
              </div>
              <div className="flex flex-1 flex-col p-5">
                <h3 className="text-lg font-semibold text-slate-900">{a.title}</h3>
                <p className="mt-1 text-sm text-slate-500">{a.desc}</p>
                <ul className="mt-3 space-y-1.5 text-[13px] text-slate-600">
                  {a.features.map((f) => (
                    <li key={f} className="flex items-start gap-2">
                      <span className={cn("mt-1.5 h-1.5 w-1.5 shrink-0 rounded-full", a.dot)} />
                      {f}
                    </li>
                  ))}
                </ul>
                <div className="mt-3 text-xs text-slate-400">{a.formats}</div>
                <div className="mt-auto flex flex-col gap-2 pt-4">
                  <button onClick={() => onOpenTab(a.kind)} className={cn("flex h-9 items-center justify-center gap-2 rounded-lg bg-gradient-to-r text-sm font-medium text-white shadow-sm transition hover:opacity-90", a.grad)}>
                    Открыть редактор <ArrowRight size={15} />
                  </button>
                  <div className="grid grid-cols-2 gap-2">
                    <button onClick={() => onCreate(a.kind)} className="flex h-8 items-center justify-center gap-1.5 rounded-lg border border-slate-200 text-[13px] text-slate-600 hover:bg-slate-50">
                      <FilePlus2 size={14} /> Новый
                    </button>
                    <button onClick={() => onOpenFile(a.kind)} className="flex h-8 items-center justify-center gap-1.5 rounded-lg border border-slate-200 text-[13px] text-slate-600 hover:bg-slate-50">
                      <FolderOpen size={14} /> Открыть
                    </button>
                  </div>
                </div>
              </div>
            </div>
          ))}
        </div>
        <p className="mt-8 text-center text-xs text-slate-400">Документы, таблицы и презентации автоматически сохраняются в браузере. Не забудьте экспортировать готовую работу в файл.</p>
      </div>
    </div>
  );
}

export default function App() {
  const [tab, setTab] = useState<Tab>("home");
  const [visited, setVisited] = useState<Set<Tab>>(new Set(["home"]));
  const [incoming, setIncoming] = useState<Incoming | null>(null);
  const [dragging, setDragging] = useState(false);
  const dragDepth = useRef(0);
  const idRef = useRef(1);

  const go = useCallback((t: Tab) => {
    setTab(t);
    setVisited((v) => (v.has(t) ? v : new Set(v).add(t)));
  }, []);

  const send = useCallback(
    (kind: Kind, extra: { file?: File; create?: boolean }) => {
      setIncoming({ kind, id: idRef.current++, ...extra });
      go(kind);
    },
    [go]
  );

  const openFile = useCallback(
    (file: File) => {
      const k = kindOf(file.name);
      if (!k) {
        alert(`Формат файла «${file.name}» не поддерживается.\nПоддерживаются: docx, html, txt, xlsx, xls, csv, ods, pptx, pdf.`);
        return;
      }
      send(k, { file });
    },
    [send]
  );

  const pick = useCallback(
    async (kind?: Kind) => {
      const accept = kind ? APPS.find((a) => a.kind === kind)!.accept : APPS.map((a) => a.accept).join(",");
      const [f] = await pickFile(accept);
      if (!f) return;
      if (kind) send(kind, { file: f });
      else openFile(f);
    },
    [send, openFile]
  );

  useEffect(() => {
    const over = (e: DragEvent) => e.preventDefault();
    const enter = (e: DragEvent) => {
      if (!e.dataTransfer?.types.includes("Files")) return;
      dragDepth.current++;
      setDragging(true);
    };
    const leave = () => {
      dragDepth.current = Math.max(0, dragDepth.current - 1);
      if (!dragDepth.current) setDragging(false);
    };
    const drop = (e: DragEvent) => {
      e.preventDefault();
      dragDepth.current = 0;
      setDragging(false);
      const f = e.dataTransfer?.files?.[0];
      if (f) openFile(f);
    };
    window.addEventListener("dragover", over);
    window.addEventListener("dragenter", enter);
    window.addEventListener("dragleave", leave);
    window.addEventListener("drop", drop);
    return () => {
      window.removeEventListener("dragover", over);
      window.removeEventListener("dragenter", enter);
      window.removeEventListener("dragleave", leave);
      window.removeEventListener("drop", drop);
    };
  }, [openFile]);

  const tabBtn = (t: Tab, label: string, Icon: LucideIcon, color: string) => (
    <button
      key={t}
      onClick={() => go(t)}
      className={cn(
        "relative flex h-12 items-center gap-2 px-4 text-sm font-medium transition",
        tab === t ? "text-slate-900" : "text-slate-500 hover:bg-slate-50 hover:text-slate-800"
      )}
    >
      <Icon size={18} className={tab === t ? color : undefined} />
      <span className="hidden sm:inline">{label}</span>
      {tab === t && <span className={cn("absolute inset-x-2 bottom-0 h-[3px] rounded-t-full bg-current", color)} />}
    </button>
  );

  return (
    <div className="flex h-screen flex-col overflow-hidden bg-white text-slate-800">
      <header className="flex shrink-0 items-center border-b border-slate-200 bg-white pr-3">
        <button onClick={() => go("home")} className="flex items-center gap-2.5 px-4">
          <span className="flex h-8 w-8 items-center justify-center rounded-lg bg-gradient-to-br from-indigo-500 via-blue-500 to-emerald-500 text-sm font-black text-white shadow">О</span>
          <span className="hidden text-base font-bold tracking-tight text-slate-900 md:block">
            Офис<span className="text-indigo-600">Про</span>
          </span>
        </button>
        <nav className="flex">
          {tabBtn("home", "Главная", House, "text-indigo-600")}
          {tabBtn("word", "Документы", FileText, "text-blue-600")}
          {tabBtn("excel", "Таблицы", FileSpreadsheet, "text-emerald-600")}
          {tabBtn("slides", "Презентации", Presentation, "text-orange-600")}
          {tabBtn("pdf", "PDF", FileType, "text-red-600")}
        </nav>
        <button
          onClick={() => pick()}
          className="ml-auto flex h-8 items-center gap-2 rounded-lg border border-slate-300 bg-white px-3 text-sm font-medium text-slate-700 shadow-sm hover:bg-slate-50"
        >
          <FolderOpen size={16} /> <span className="hidden sm:inline">Открыть файл</span>
        </button>
      </header>

      <main className="relative min-h-0 flex-1">
        <div className={cn("h-full", tab !== "home" && "hidden")}>
          <Home onOpenTab={(k) => go(k)} onCreate={(k) => send(k, { create: true })} onOpenFile={pick} />
        </div>
        {visited.has("word") && (
          <div className={cn("h-full", tab !== "word" && "hidden")}>
            <WordEditor incoming={incoming} />
          </div>
        )}
        {visited.has("excel") && (
          <div className={cn("h-full", tab !== "excel" && "hidden")}>
            <SheetEditor incoming={incoming} />
          </div>
        )}
        {visited.has("slides") && (
          <div className={cn("h-full", tab !== "slides" && "hidden")}>
            <SlideEditor incoming={incoming} />
          </div>
        )}
        {visited.has("pdf") && (
          <div className={cn("h-full", tab !== "pdf" && "hidden")}>
            <PdfEditor incoming={incoming} />
          </div>
        )}
      </main>

      {dragging && (
        <div className="pointer-events-none fixed inset-0 z-[500] flex items-center justify-center bg-indigo-600/20 backdrop-blur-[2px]">
          <div className="rounded-3xl border-4 border-dashed border-indigo-500 bg-white/95 px-14 py-10 text-center shadow-2xl">
            <UploadCloud size={56} className="mx-auto text-indigo-500" />
            <div className="mt-3 text-xl font-semibold text-slate-800">Отпустите файл, чтобы открыть</div>
            <div className="mt-1 text-sm text-slate-500">docx · xlsx · csv · pptx · pdf</div>
          </div>
        </div>
      )}
    </div>
  );
}
