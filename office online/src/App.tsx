import { useState } from "react";
import { FileSignature, FileSpreadsheet, FileText, LayoutGrid, Presentation, Sparkles } from "lucide-react";
import WordEditor from "./editors/WordEditor";
import ExcelEditor from "./editors/ExcelEditor";
import PdfEditor from "./editors/PdfEditor";
import SlidesEditor from "./editors/SlidesEditor";
import { cn } from "./utils/cn";

type View = "home" | "word" | "excel" | "pdf" | "slides";

const APPS: {
  id: Exclude<View, "home">;
  title: string;
  desc: string;
  icon: typeof FileText;
  bg: string;
  tab: string;
  features: string[];
}[] = [
  {
    id: "word",
    title: "Документы",
    desc: "Текстовый редактор уровня Word",
    icon: FileText,
    bg: "from-blue-500 to-blue-700",
    tab: "border-blue-600 text-blue-700",
    features: ["Форматирование, стили, списки", "Таблицы, картинки, ссылки", "Импорт и экспорт DOCX", "Печать / сохранение в PDF"],
  },
  {
    id: "excel",
    title: "Таблицы",
    desc: "Электронные таблицы с формулами",
    icon: FileSpreadsheet,
    bg: "from-emerald-500 to-emerald-700",
    tab: "border-emerald-600 text-emerald-700",
    features: ["Формулы SUM, IF, AVERAGE и др.", "Несколько листов, сортировка", "Диаграммы по данным", "Импорт и экспорт XLSX / CSV"],
  },
  {
    id: "pdf",
    title: "PDF",
    desc: "Просмотр и редактирование PDF",
    icon: FileSignature,
    bg: "from-rose-500 to-rose-700",
    tab: "border-rose-600 text-rose-700",
    features: ["Текст, рисунок, маркер, фигуры", "Подписи и изображения", "Поворот, удаление, порядок страниц", "Объединение PDF, изображения в PDF"],
  },
  {
    id: "slides",
    title: "Презентации",
    desc: "Слайды с анимацией показа",
    icon: Presentation,
    bg: "from-orange-400 to-orange-600",
    tab: "border-orange-500 text-orange-600",
    features: ["Макеты слайдов и темы", "Фигуры, текст, изображения", "Показ на весь экран", "Импорт и экспорт PPTX"],
  },
];

export default function App() {
  const [view, setView] = useState<View>("home");
  const [visited, setVisited] = useState<Set<View>>(new Set());

  const go = (v: View) => {
    setView(v);
    setVisited((s) => new Set(s).add(v));
  };

  const pane = (id: View, node: React.ReactNode) =>
    visited.has(id) || view === id ? (
      <div key={id} className={cn("h-full", view === id ? "block" : "hidden")}>
        {node}
      </div>
    ) : null;

  return (
    <div className="h-full flex flex-col">
      <header className="h-12 bg-slate-900 text-slate-200 flex items-center px-3 gap-1 shrink-0">
        <button onClick={() => go("home")} className="flex items-center gap-2 pr-4 mr-2 border-r border-slate-700 h-8">
          <span className="w-7 h-7 rounded-lg bg-gradient-to-br from-violet-500 to-indigo-600 flex items-center justify-center">
            <Sparkles size={15} className="text-white" />
          </span>
          <span className="font-semibold text-white tracking-tight">Офис Онлайн</span>
        </button>
        <button onClick={() => go("home")} className={cn("h-8 px-3 rounded-md text-sm flex items-center gap-1.5 transition", view === "home" ? "bg-slate-700 text-white" : "hover:bg-slate-800")}>
          <LayoutGrid size={15} /> Главная
        </button>
        {APPS.map((a) => (
          <button key={a.id} onClick={() => go(a.id)} className={cn("h-8 px-3 rounded-md text-sm flex items-center gap-1.5 transition", view === a.id ? "bg-slate-700 text-white" : "hover:bg-slate-800")}>
            <a.icon size={15} /> {a.title}
          </button>
        ))}
        <span className="ml-auto text-xs text-slate-400 hidden md:block">Файлы обрабатываются прямо в браузере — ничего не отправляется на сервер</span>
      </header>

      <main className="flex-1 min-h-0 relative">
        <div className={cn("h-full overflow-auto bg-gradient-to-br from-slate-50 via-white to-indigo-50", view === "home" ? "block" : "hidden")}>
          <div className="max-w-6xl mx-auto px-6 py-12 fade-in">
            <div className="text-center mb-12">
              <h1 className="text-4xl md:text-5xl font-bold tracking-tight text-slate-900">
                Все офисные редакторы <span className="bg-gradient-to-r from-violet-600 to-indigo-600 bg-clip-text text-transparent">в одном окне</span>
              </h1>
              <p className="mt-4 text-lg text-slate-500 max-w-2xl mx-auto">
                Создавайте и редактируйте документы Word, таблицы Excel, PDF-файлы и презентации. Открывайте существующие файлы или начинайте с чистого листа.
              </p>
            </div>
            <div className="grid sm:grid-cols-2 lg:grid-cols-4 gap-5">
              {APPS.map((a) => (
                <button
                  key={a.id}
                  onClick={() => go(a.id)}
                  className="group text-left bg-white rounded-2xl border border-slate-200 shadow-sm hover:shadow-xl hover:-translate-y-1 transition-all overflow-hidden"
                >
                  <div className={cn("h-32 bg-gradient-to-br flex items-center justify-center", a.bg)}>
                    <a.icon size={56} className="text-white/95 group-hover:scale-110 transition-transform" strokeWidth={1.5} />
                  </div>
                  <div className="p-5">
                    <h2 className="text-xl font-semibold text-slate-900">{a.title}</h2>
                    <p className="text-sm text-slate-500 mb-3">{a.desc}</p>
                    <ul className="space-y-1.5">
                      {a.features.map((f) => (
                        <li key={f} className="text-sm text-slate-600 flex gap-2">
                          <span className="text-emerald-500">✓</span>
                          {f}
                        </li>
                      ))}
                    </ul>
                    <div className="mt-4 text-sm font-medium text-indigo-600 group-hover:underline">Открыть редактор →</div>
                  </div>
                </button>
              ))}
            </div>
            <p className="text-center text-sm text-slate-400 mt-10">Работа автоматически сохраняется в браузере. Для получения файла нажмите «Скачать».</p>
          </div>
        </div>

        {pane("word", <WordEditor />)}
        {pane("excel", <ExcelEditor />)}
        {pane("pdf", <PdfEditor active={view === "pdf"} />)}
        {pane("slides", <SlidesEditor active={view === "slides"} />)}
      </main>
    </div>
  );
}
