import { useMemo, useRef, useState } from "react";
import { Download } from "lucide-react";
import { Btn, Modal, Select } from "@/components/ui";
import { downloadBlob } from "@/lib/files";

const COLORS = ["#2563eb", "#f97316", "#16a34a", "#dc2626", "#9333ea", "#0891b2", "#ca8a04", "#db2777", "#4b5563", "#65a30d"];

export interface ChartData {
  labels: string[];
  series: { name: string; values: number[] }[];
}

const fmt = (n: number) => n.toLocaleString("ru-RU", { maximumFractionDigits: 2 });

export function ChartModal({ data, onClose }: { data: ChartData; onClose: () => void }) {
  const [type, setType] = useState<"bar" | "line" | "pie">("bar");
  const [title, setTitle] = useState("Диаграмма");
  const svgRef = useRef<SVGSVGElement>(null);
  const W = 640;
  const H = 360;
  const pad = { l: 56, r: 20, t: 44, b: 56 };

  const geo = useMemo(() => {
    const all = data.series.flatMap((s) => s.values);
    let max = Math.max(0, ...all);
    let min = Math.min(0, ...all);
    if (max === min) max = min + 1;
    const step = Math.pow(10, Math.floor(Math.log10(max - min)));
    const nice = (v: number, up: boolean) => (up ? Math.ceil(v / step) * step : Math.floor(v / step) * step);
    max = nice(max, true);
    min = nice(min, false);
    return { max, min };
  }, [data]);

  const iw = W - pad.l - pad.r;
  const ih = H - pad.t - pad.b;
  const y = (v: number) => pad.t + ih - ((v - geo.min) / (geo.max - geo.min)) * ih;
  const n = data.labels.length;
  const ticks = Array.from({ length: 6 }, (_, i) => geo.min + ((geo.max - geo.min) * i) / 5);

  const save = () => {
    const svg = svgRef.current;
    if (!svg) return;
    const s = new XMLSerializer().serializeToString(svg);
    const img = new Image();
    img.onload = () => {
      const c = document.createElement("canvas");
      c.width = W * 2;
      c.height = H * 2;
      const ctx = c.getContext("2d")!;
      ctx.fillStyle = "#fff";
      ctx.fillRect(0, 0, c.width, c.height);
      ctx.drawImage(img, 0, 0, c.width, c.height);
      c.toBlob((b) => b && downloadBlob(b, "diagram.png"));
    };
    img.src = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(s);
  };

  const pieVals = data.series[0]?.values.map((v) => Math.max(0, v)) ?? [];
  const pieSum = pieVals.reduce((a, b) => a + b, 0) || 1;

  return (
    <Modal title="Диаграмма" onClose={onClose} width={720}>
      <div className="mb-3 flex flex-wrap items-center gap-3">
        <Select
          value={type}
          onChange={(v) => setType(v as "bar" | "line" | "pie")}
          options={[
            { value: "bar", label: "Гистограмма" },
            { value: "line", label: "График" },
            { value: "pie", label: "Круговая" },
          ]}
        />
        <input
          value={title}
          onChange={(e) => setTitle(e.target.value)}
          className="h-8 flex-1 rounded-md border border-slate-300 px-2 text-sm outline-none focus:border-blue-500"
          placeholder="Заголовок"
        />
        <Btn onClick={save}>
          <Download size={16} /> PNG
        </Btn>
      </div>
      <svg ref={svgRef} xmlns="http://www.w3.org/2000/svg" viewBox={`0 0 ${W} ${H}`} className="w-full rounded-lg border border-slate-200 bg-white" fontFamily="Roboto, Arial, sans-serif">
        <rect width={W} height={H} fill="#fff" />
        <text x={W / 2} y={26} textAnchor="middle" fontSize={16} fontWeight={600} fill="#1e293b">
          {title}
        </text>
        {type !== "pie" && (
          <g>
            {ticks.map((t, i) => (
              <g key={i}>
                <line x1={pad.l} x2={W - pad.r} y1={y(t)} y2={y(t)} stroke="#e2e8f0" />
                <text x={pad.l - 8} y={y(t) + 4} textAnchor="end" fontSize={11} fill="#64748b">
                  {fmt(t)}
                </text>
              </g>
            ))}
            {data.labels.map((l, i) => (
              <text key={i} x={pad.l + ((i + 0.5) * iw) / n} y={H - pad.b + 18} textAnchor="middle" fontSize={11} fill="#475569">
                {l.length > 12 ? l.slice(0, 11) + "…" : l}
              </text>
            ))}
            {type === "bar" &&
              data.series.map((s, si) =>
                s.values.map((v, i) => {
                  const gw = iw / n;
                  const bw = (gw * 0.7) / data.series.length;
                  const x = pad.l + i * gw + gw * 0.15 + si * bw;
                  const y0 = y(Math.max(0, geo.min));
                  return (
                    <rect key={si + "-" + i} x={x} y={Math.min(y(v), y0)} width={bw} height={Math.abs(y(v) - y0)} fill={COLORS[si % COLORS.length]} rx={2}>
                      <title>{`${s.name}: ${fmt(v)}`}</title>
                    </rect>
                  );
                })
              )}
            {type === "line" &&
              data.series.map((s, si) => (
                <g key={si}>
                  <polyline
                    fill="none"
                    stroke={COLORS[si % COLORS.length]}
                    strokeWidth={2.5}
                    points={s.values.map((v, i) => `${pad.l + ((i + 0.5) * iw) / n},${y(v)}`).join(" ")}
                  />
                  {s.values.map((v, i) => (
                    <circle key={i} cx={pad.l + ((i + 0.5) * iw) / n} cy={y(v)} r={3.5} fill="#fff" stroke={COLORS[si % COLORS.length]} strokeWidth={2} />
                  ))}
                </g>
              ))}
          </g>
        )}
        {type === "pie" && (
          <g>
            {(() => {
              let a0 = -Math.PI / 2;
              const cx = W / 2 - 80;
              const cy = H / 2 + 16;
              const R = 120;
              return pieVals.map((v, i) => {
                const a1 = a0 + (v / pieSum) * Math.PI * 2;
                const large = a1 - a0 > Math.PI ? 1 : 0;
                const d =
                  pieVals.length === 1
                    ? `M ${cx - R} ${cy} a ${R} ${R} 0 1 0 ${2 * R} 0 a ${R} ${R} 0 1 0 ${-2 * R} 0`
                    : `M ${cx} ${cy} L ${cx + R * Math.cos(a0)} ${cy + R * Math.sin(a0)} A ${R} ${R} 0 ${large} 1 ${cx + R * Math.cos(a1)} ${cy + R * Math.sin(a1)} Z`;
                a0 = a1;
                return (
                  <path key={i} d={d} fill={COLORS[i % COLORS.length]} stroke="#fff" strokeWidth={2}>
                    <title>{`${data.labels[i]}: ${fmt(v)}`}</title>
                  </path>
                );
              });
            })()}
            {data.labels.slice(0, 12).map((l, i) => (
              <g key={i} transform={`translate(${W - 190}, ${60 + i * 20})`}>
                <rect width={12} height={12} rx={2} fill={COLORS[i % COLORS.length]} />
                <text x={20} y={10} fontSize={12} fill="#334155">
                  {(l.length > 14 ? l.slice(0, 13) + "…" : l) + " — " + Math.round(((pieVals[i] ?? 0) / pieSum) * 100) + "%"}
                </text>
              </g>
            ))}
          </g>
        )}
        {type !== "pie" && data.series.length > 1 && (
          <g>
            {data.series.map((s, i) => (
              <g key={i} transform={`translate(${pad.l + i * 110}, ${H - 14})`}>
                <rect y={-9} width={10} height={10} rx={2} fill={COLORS[i % COLORS.length]} />
                <text x={15} y={0} fontSize={11} fill="#334155">
                  {s.name.length > 12 ? s.name.slice(0, 11) + "…" : s.name}
                </text>
              </g>
            ))}
          </g>
        )}
      </svg>
    </Modal>
  );
}
