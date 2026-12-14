// Workbook sessions per day for the last 7 days, stacked by result (no issues / review / alert).
// Colours passed the palette checker (CVD + normal vision); identity is never colour alone:
// legend + tooltip + a table for screen readers, and the total is written above each bar.
import { useEffect, useRef, useState } from "react";
import type { Session } from "../api";

const SERIES = [
  { key: "ok", label: "No issues", color: "#2f9e5b" },
  { key: "review", label: "Review", color: "#e8a317" },
  { key: "alert", label: "Alert", color: "#d23f3f" },
] as const;
type Key = (typeof SERIES)[number]["key"];
type Day = { label: string; long: string } & Record<Key, number>;

function days(sessions: Session[]): Day[] {
  const out: Day[] = [];
  for (let n = 6; n >= 0; n--) {
    const d = new Date();
    d.setHours(0, 0, 0, 0);
    d.setDate(d.getDate() - n);
    out.push({
      label: n === 0 ? "Today" : d.toLocaleDateString("en-GB", { weekday: "short" }),
      long: d.toLocaleDateString("en-GB", { weekday: "long", day: "numeric", month: "short" }),
      ok: 0, review: 0, alert: 0,
    });
  }
  const start = new Date();
  start.setHours(0, 0, 0, 0);
  start.setDate(start.getDate() - 6);
  for (const s of sessions) {
    const opened = new Date(s.opened_at);
    const i = Math.floor((opened.getTime() - start.getTime()) / 86_400_000);
    if (i < 0 || i > 6) continue;
    const key: Key = s.level === "Alert" ? "alert" : s.level === "Review" ? "review" : "ok";
    out[i][key]++;
  }
  return out;
}

const H = 220, TOP = 22, BOTTOM = 26, LEFT = 8, RIGHT = 8, GAP = 2;

export default function ActivityChart({ sessions }: { sessions: Session[] }) {
  const data = days(sessions);
  const [hover, setHover] = useState<number | null>(null);
  // Drawn at the real width, so text stays 12px on a phone and on a wide screen alike.
  const box = useRef<HTMLDivElement>(null);
  const [W, setW] = useState(640);
  useEffect(() => {
    const el = box.current;
    if (!el) return;
    const watch = new ResizeObserver(([e]) => setW(Math.max(280, Math.round(e.contentRect.width))));
    watch.observe(el);
    return () => watch.disconnect();
  }, []);
  const max = Math.max(1, ...data.map((d) => d.ok + d.review + d.alert));
  const slot = (W - LEFT - RIGHT) / data.length;
  const bar = Math.min(44, slot * 0.56);
  const plotH = H - TOP - BOTTOM;
  const y = (v: number) => (v / max) * plotH;

  return (
    <div className="chart">
      <div className="legend" aria-hidden="true">
        {SERIES.map((s) => <span key={s.key}><i style={{ background: s.color }} />{s.label}</span>)}
      </div>
      <div className="chart-plot" ref={box}>
        <svg viewBox={`0 0 ${W} ${H}`} width={W} height={H} role="img" aria-label="Workbook sessions per day, last 7 days">
          {[0.5, 1].map((f) => (
            <line key={f} x1={LEFT} x2={W - RIGHT} y1={TOP + plotH - plotH * f} y2={TOP + plotH - plotH * f} className="grid" />
          ))}
          <line x1={LEFT} x2={W - RIGHT} y1={TOP + plotH} y2={TOP + plotH} className="axis" />
          {data.map((d, i) => {
            const x = LEFT + slot * i + (slot - bar) / 2;
            let base = TOP + plotH;
            const total = d.ok + d.review + d.alert;
            const parts = SERIES.filter((s) => d[s.key] > 0);
            return (
              <g key={i} onMouseEnter={() => setHover(i)} onMouseLeave={() => setHover(null)}
                onClick={() => setHover(hover === i ? null : i)} className={hover === i ? "hot" : ""}>
                <rect x={LEFT + slot * i} y={TOP} width={slot} height={plotH + BOTTOM} fill="transparent" />
                {parts.map((s, k) => {
                  const h = Math.max(2, y(d[s.key]) - (k < parts.length - 1 ? GAP : 0));
                  base -= y(d[s.key]);
                  const top = k === parts.length - 1;
                  // Only the top segment gets rounded corners: it's the data end.
                  return top
                    ? <path key={s.key} d={roundedTop(x, base, bar, h, 4)} fill={s.color} />
                    : <rect key={s.key} x={x} y={base + GAP} width={bar} height={h} fill={s.color} />;
                })}
                {total > 0 && <text x={x + bar / 2} y={base - 6} className="bar-total">{total}</text>}
                <text x={x + bar / 2} y={H - 8} className="bar-label">{d.label}</text>
              </g>
            );
          })}
        </svg>
        {hover !== null && (
          <div className="tooltip" style={{ left: `${((LEFT + slot * hover + slot / 2) / W) * 100}%` }}>
            <b>{data[hover].long}</b>
            {SERIES.map((s) => (
              <span key={s.key}><i style={{ background: s.color }} />{s.label}<em>{data[hover][s.key]}</em></span>
            ))}
          </div>
        )}
      </div>
      <table className="sr-only">
        <caption>Workbook sessions per day</caption>
        <thead><tr><th>Day</th>{SERIES.map((s) => <th key={s.key}>{s.label}</th>)}</tr></thead>
        <tbody>{data.map((d) => <tr key={d.long}><td>{d.long}</td>{SERIES.map((s) => <td key={s.key}>{d[s.key]}</td>)}</tr>)}</tbody>
      </table>
    </div>
  );
}

function roundedTop(x: number, y: number, w: number, h: number, r: number): string {
  const rr = Math.min(r, h, w / 2);
  return `M${x},${y + h} V${y + rr} Q${x},${y} ${x + rr},${y} H${x + w - rr} Q${x + w},${y} ${x + w},${y + rr} V${y + h} Z`;
}
