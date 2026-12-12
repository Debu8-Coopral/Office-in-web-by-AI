import type { ReactNode } from "react";
import { cn } from "../utils/cn";

export function Btn({
  title,
  onClick,
  active,
  disabled,
  children,
  className,
  accent = "blue",
}: {
  title?: string;
  onClick?: () => void;
  active?: boolean;
  disabled?: boolean;
  children: ReactNode;
  className?: string;
  accent?: "blue" | "green" | "red" | "orange";
}) {
  const act = {
    blue: "bg-blue-100 text-blue-700 hover:bg-blue-100",
    green: "bg-emerald-100 text-emerald-700 hover:bg-emerald-100",
    red: "bg-rose-100 text-rose-700 hover:bg-rose-100",
    orange: "bg-orange-100 text-orange-700 hover:bg-orange-100",
  }[accent];
  return (
    <button
      type="button"
      title={title}
      disabled={disabled}
      onMouseDown={(e) => e.preventDefault()}
      onClick={onClick}
      className={cn(
        "h-8 min-w-8 px-2 rounded-md inline-flex items-center justify-center gap-1.5 text-sm text-slate-700 hover:bg-slate-200/70 disabled:opacity-35 disabled:hover:bg-transparent transition shrink-0 whitespace-nowrap",
        active && act,
        className
      )}
    >
      {children}
    </button>
  );
}

export function PrimaryBtn({
  onClick,
  children,
  color = "bg-blue-600 hover:bg-blue-700",
  title,
}: {
  onClick?: () => void;
  children: ReactNode;
  color?: string;
  title?: string;
}) {
  return (
    <button
      type="button"
      title={title}
      onMouseDown={(e) => e.preventDefault()}
      onClick={onClick}
      className={cn(
        "h-8 px-3 rounded-md inline-flex items-center gap-1.5 text-sm font-medium text-white shrink-0 transition",
        color
      )}
    >
      {children}
    </button>
  );
}

export function Sep() {
  return <div className="w-px h-6 bg-slate-300 mx-1 shrink-0" />;
}

export function ColorPick({
  title,
  value,
  onChange,
  icon,
}: {
  title: string;
  value: string;
  onChange: (v: string) => void;
  icon: ReactNode;
}) {
  return (
    <label
      title={title}
      onMouseDown={(e) => e.preventDefault()}
      className="relative h-8 w-8 rounded-md inline-flex flex-col items-center justify-center hover:bg-slate-200/70 cursor-pointer shrink-0"
    >
      <span className="text-slate-700 leading-none">{icon}</span>
      <span className="h-1 w-4 rounded-sm mt-0.5 border border-black/10" style={{ background: value }} />
      <input
        type="color"
        value={value}
        onChange={(e) => onChange(e.target.value)}
        className="absolute inset-0 opacity-0 cursor-pointer w-full h-full"
      />
    </label>
  );
}

export function Select({
  value,
  onChange,
  options,
  title,
  width = "w-32",
}: {
  value: string;
  onChange: (v: string) => void;
  options: { value: string; label: string }[];
  title?: string;
  width?: string;
}) {
  return (
    <select
      title={title}
      value={value}
      onChange={(e) => onChange(e.target.value)}
      className={cn(
        "h-8 rounded-md border border-slate-300 bg-white text-sm px-1.5 text-slate-700 shrink-0 focus:outline-none focus:ring-2 focus:ring-blue-300",
        width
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

export function Toast({ msg }: { msg: string | null }) {
  if (!msg) return null;
  return (
    <div className="fixed bottom-6 left-1/2 -translate-x-1/2 z-50 bg-slate-900 text-white text-sm px-4 py-2 rounded-lg shadow-lg">
      {msg}
    </div>
  );
}
