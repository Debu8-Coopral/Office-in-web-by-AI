import { useEffect, useRef, useState, type ReactNode } from "react";
import type { LucideIcon } from "lucide-react";
import { Ban, X } from "lucide-react";
import { cn } from "@/utils/cn";

export function TBtn({
  icon: Icon,
  title,
  onClick,
  active,
  disabled,
  text,
  className,
}: {
  icon?: LucideIcon;
  title: string;
  onClick?: () => void;
  active?: boolean;
  disabled?: boolean;
  text?: string;
  className?: string;
}) {
  return (
    <button
      type="button"
      title={title}
      disabled={disabled}
      onMouseDown={(e) => e.preventDefault()}
      onClick={onClick}
      className={cn(
        "inline-flex h-8 min-w-8 shrink-0 items-center justify-center gap-1.5 rounded-md px-1.5 text-[13px] text-slate-700 transition hover:bg-slate-200/80 disabled:pointer-events-none disabled:opacity-35",
        active && "bg-blue-100 text-blue-700 hover:bg-blue-100",
        className
      )}
    >
      {Icon && <Icon size={17} strokeWidth={2} />}
      {text && <span className="whitespace-nowrap">{text}</span>}
    </button>
  );
}

export function Sep() {
  return <div className="mx-1 h-5 w-px shrink-0 bg-slate-300" />;
}

export function Select({
  value,
  onChange,
  options,
  title,
  className,
}: {
  value: string;
  onChange: (v: string) => void;
  options: { value: string; label: string }[];
  title?: string;
  className?: string;
}) {
  return (
    <select
      title={title}
      value={value}
      onChange={(e) => onChange(e.target.value)}
      className={cn(
        "h-8 shrink-0 rounded-md border border-slate-300 bg-white px-1.5 text-[13px] text-slate-700 outline-none hover:border-slate-400 focus:border-blue-500",
        className
      )}
    >
      {options.map((o) => (
        <option key={o.value} value={o.value}>
          {o.label}
        </option>
      ))}
    </select>
  );
}

export function Dropdown({
  trigger,
  children,
  align = "left",
  panelClassName,
}: {
  trigger: (open: boolean, toggle: () => void) => ReactNode;
  children: (close: () => void) => ReactNode;
  align?: "left" | "right";
  panelClassName?: string;
}) {
  const [open, setOpen] = useState(false);
  const ref = useRef<HTMLDivElement>(null);
  useEffect(() => {
    if (!open) return;
    const h = (e: MouseEvent) => {
      if (!ref.current?.contains(e.target as Node)) setOpen(false);
    };
    document.addEventListener("mousedown", h);
    return () => document.removeEventListener("mousedown", h);
  }, [open]);
  return (
    <div ref={ref} className="relative shrink-0">
      {trigger(open, () => setOpen((o) => !o))}
      {open && (
        <div
          className={cn(
            "absolute top-full z-50 mt-1 min-w-48 rounded-lg border border-slate-200 bg-white p-1 shadow-xl",
            align === "right" ? "right-0" : "left-0",
            panelClassName
          )}
          onMouseDown={(e) => e.stopPropagation()}
        >
          {children(() => setOpen(false))}
        </div>
      )}
    </div>
  );
}

export function MenuItem({
  icon: Icon,
  label,
  onClick,
  hint,
  danger,
  disabled,
}: {
  icon?: LucideIcon;
  label: string;
  onClick: () => void;
  hint?: string;
  danger?: boolean;
  disabled?: boolean;
}) {
  return (
    <button
      type="button"
      disabled={disabled}
      onMouseDown={(e) => e.preventDefault()}
      onClick={onClick}
      className={cn(
        "flex w-full items-center gap-2.5 rounded-md px-2.5 py-1.5 text-left text-[13px] text-slate-700 hover:bg-slate-100 disabled:opacity-40",
        danger && "text-red-600 hover:bg-red-50"
      )}
    >
      {Icon ? <Icon size={16} className="shrink-0 opacity-70" /> : <span className="w-4" />}
      <span className="flex-1 whitespace-nowrap">{label}</span>
      {hint && <span className="ml-4 text-xs text-slate-400">{hint}</span>}
    </button>
  );
}

export function MenuSep() {
  return <div className="my-1 h-px bg-slate-200" />;
}

function hsl(h: number, s: number, l: number) {
  s /= 100;
  l /= 100;
  const k = (n: number) => (n + h / 30) % 12;
  const a = s * Math.min(l, 1 - l);
  const f = (n: number) => l - a * Math.max(-1, Math.min(k(n) - 3, Math.min(9 - k(n), 1)));
  const x = (v: number) => Math.round(v * 255).toString(16).padStart(2, "0");
  return `#${x(f(0))}${x(f(8))}${x(f(4))}`;
}

export const GRAYS = ["#000000", "#434343", "#666666", "#999999", "#b7b7b7", "#cccccc", "#efefef", "#ffffff"];
export const HUES = [0, 25, 45, 60, 120, 170, 200, 220, 265, 320];
export const PALETTE: string[] = [
  ...GRAYS,
  ...[28, 40, 55, 70, 85].flatMap((l) => HUES.map((h) => hsl(h, l > 70 ? 75 : 85, l))),
];

export function ColorMenu({
  icon: Icon,
  title,
  value,
  onChange,
  allowNone,
  align,
  label,
}: {
  icon: LucideIcon;
  title: string;
  value?: string;
  onChange: (c: string) => void;
  allowNone?: boolean;
  align?: "left" | "right";
  label?: string;
}) {
  return (
    <Dropdown
      align={align}
      trigger={(_o, toggle) => label ? (
        <button
          type="button"
          title={title}
          onMouseDown={(e) => e.preventDefault()}
          onClick={toggle}
          className="flex h-8 w-full items-center gap-2 rounded-md border border-slate-300 bg-white px-2 text-[13px] text-slate-700 hover:border-slate-400"
        >
          <span className="h-4 w-4 rounded-sm border border-slate-300" style={{ background: value || "transparent", backgroundImage: value ? undefined : "linear-gradient(45deg,#fff 45%,#ef4444 45%,#ef4444 55%,#fff 55%)" }} />
          <span className="flex-1 text-left">{label}</span>
          <Icon size={14} className="opacity-60" />
        </button>
      ) : (
        <button
          type="button"
          title={title}
          onMouseDown={(e) => e.preventDefault()}
          onClick={toggle}
          className="inline-flex h-8 w-8 flex-col items-center justify-center rounded-md text-slate-700 hover:bg-slate-200/80"
        >
          <Icon size={16} />
          <span className="mt-0.5 h-[3px] w-4 rounded-sm border border-slate-200" style={{ background: value || "transparent" }} />
        </button>
      )}
      panelClassName="w-[236px] p-2"
    >
      {(close) => (
        <div>
          {allowNone && (
            <button
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                onChange("");
                close();
              }}
              className="mb-2 flex w-full items-center gap-2 rounded-md px-2 py-1 text-[13px] text-slate-600 hover:bg-slate-100"
            >
              <Ban size={14} /> Без цвета
            </button>
          )}
          <div className="grid grid-cols-9 gap-1">
            {PALETTE.slice(0, 8).map((c) => (
              <Swatch key={c} c={c} onPick={(x) => (onChange(x), close())} />
            ))}
            <div />
            {PALETTE.slice(8).map((c) => (
              <Swatch key={c} c={c} onPick={(x) => (onChange(x), close())} />
            ))}
          </div>
          <label className="mt-2 flex cursor-pointer items-center justify-between rounded-md px-2 py-1 text-[13px] text-slate-600 hover:bg-slate-100">
            Другой цвет…
            <input
              type="color"
              value={/^#[0-9a-f]{6}$/i.test(value || "") ? value : "#000000"}
              onChange={(e) => onChange(e.target.value)}
              className="h-6 w-8 cursor-pointer border-0 bg-transparent p-0"
            />
          </label>
        </div>
      )}
    </Dropdown>
  );
}

function Swatch({ c, onPick }: { c: string; onPick: (c: string) => void }) {
  return (
    <button
      type="button"
      onMouseDown={(e) => e.preventDefault()}
      onClick={() => onPick(c)}
      title={c}
      className="h-5 w-5 rounded-sm border border-slate-300 transition hover:scale-125"
      style={{ background: c }}
    />
  );
}

export function Modal({
  title,
  onClose,
  children,
  width = 480,
}: {
  title: string;
  onClose: () => void;
  children: ReactNode;
  width?: number;
}) {
  useEffect(() => {
    const h = (e: KeyboardEvent) => e.key === "Escape" && onClose();
    window.addEventListener("keydown", h);
    return () => window.removeEventListener("keydown", h);
  }, [onClose]);
  return (
    <div className="fixed inset-0 z-[100] flex items-center justify-center bg-slate-900/40 p-4 backdrop-blur-[2px]" onMouseDown={onClose}>
      <div
        className="max-h-[90vh] w-full overflow-auto rounded-xl bg-white shadow-2xl"
        style={{ maxWidth: width }}
        onMouseDown={(e) => e.stopPropagation()}
      >
        <div className="flex items-center justify-between border-b border-slate-200 px-5 py-3">
          <h3 className="text-base font-semibold text-slate-800">{title}</h3>
          <button onClick={onClose} className="rounded-md p-1 text-slate-500 hover:bg-slate-100">
            <X size={18} />
          </button>
        </div>
        <div className="p-5">{children}</div>
      </div>
    </div>
  );
}

export function Btn({
  children,
  onClick,
  variant = "default",
  disabled,
  className,
}: {
  children: ReactNode;
  onClick?: () => void;
  variant?: "default" | "primary" | "danger";
  disabled?: boolean;
  className?: string;
}) {
  return (
    <button
      type="button"
      disabled={disabled}
      onClick={onClick}
      className={cn(
        "inline-flex h-9 items-center justify-center gap-2 rounded-lg px-4 text-sm font-medium transition disabled:opacity-50",
        variant === "default" && "border border-slate-300 bg-white text-slate-700 hover:bg-slate-50",
        variant === "primary" && "bg-blue-600 text-white hover:bg-blue-700",
        variant === "danger" && "bg-red-600 text-white hover:bg-red-700",
        className
      )}
    >
      {children}
    </button>
  );
}

export function Toast({ msg }: { msg: string | null }) {
  if (!msg) return null;
  return (
    <div className="pointer-events-none fixed bottom-6 left-1/2 z-[200] -translate-x-1/2 rounded-lg bg-slate-900 px-4 py-2 text-sm text-white shadow-xl">
      {msg}
    </div>
  );
}

export function useToast() {
  const [msg, setMsg] = useState<string | null>(null);
  const t = useRef<number | undefined>(undefined);
  const show = (m: string, ms = 2600) => {
    setMsg(m);
    window.clearTimeout(t.current);
    t.current = window.setTimeout(() => setMsg(null), ms);
  };
  return { msg, show };
}
