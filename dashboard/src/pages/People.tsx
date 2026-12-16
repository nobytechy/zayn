// Staff and branches: who and where, over a period. Each row opens the matching reports.
import { useNavigate } from "react-router";
import { useState } from "react";
import { ago, api, dayTime } from "../api";
import type { Hours } from "../api";
import { Icon } from "../components/Icon";
import { Card, Empty, Loading, PageHeader, Problem } from "../components/ui";
import { useAuth, useData } from "../lib/data";

const DAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"];
const hoursText = (h: Hours) =>
  `outside ${String(h.from).padStart(2, "0")}:00–${String(h.to % 24).padStart(2, "0")}:00${h.days_off.length ? ` or on ${h.days_off.map((d) => DAYS[d]).join(", ")}` : ""}`;

function Period({ days, onChange }: { days: number; onChange: (d: number) => void }) {
  return (
    <select value={days} onChange={(e) => onChange(Number(e.target.value))} aria-label="Period">
      <option value={7}>Last 7 days</option><option value={30}>Last 30 days</option><option value={90}>Last 90 days</option>
    </select>
  );
}

/** A small bar behind the number, so the eye finds the biggest at once. */
function Bar({ value, max, tone }: { value: number; max: number; tone: "alert" | "review" | "late" }) {
  return (
    <span className="cell-bar">
      <span className={`cell-bar-fill ${tone}`} style={{ width: `${max ? (value / max) * 100 : 0}%` }} aria-hidden="true" />
      <b>{value}</b>
    </span>
  );
}

export function Staff() {
  const navigate = useNavigate();
  const { guard } = useAuth();
  const [days, setDays] = useState(30);
  const { data, error, reload } = useData(() => api.staff(days), [days]);
  const rows = data?.staff ?? [];
  const max = (k: "alerts" | "after_hours") => Math.max(0, ...rows.map((r) => r[k]));
  const sign = async (user: string, signed: boolean, e: React.MouseEvent) => {
    e.stopPropagation();   // don't open the reports while recording the sign-off
    await guard(api.signoff(user, signed)).catch(() => undefined);
    reload();
  };

  return (
    <>
      <PageHeader title="Staff" sub="Each Windows account that worked in a watched workbook. Most alerts first."
        actions={<Period days={days} onChange={setDays} />} />
      <Card>
        {error && <Problem text={error} />}
        {!data && !error && <Loading />}
        {data && rows.length === 0 && <Empty text="No sessions in this period." icon="user" />}
        {rows.length > 0 && (
          <div className="table-wrap">
            <table className="table">
              <thead><tr><th>Staff</th><th>Policy signed</th><th>PCs</th><th>Sessions</th><th>Changes</th><th>Alerts</th><th>Reviews</th><th>After hours</th><th>Last active</th><th /></tr></thead>
              <tbody>
                {rows.map((r) => (
                  <tr key={r.user} tabIndex={0} onClick={() => navigate(`/reports?user=${encodeURIComponent(r.user)}&days=${days}`)}
                    onKeyDown={(e) => e.key === "Enter" && navigate(`/reports?user=${encodeURIComponent(r.user)}&days=${days}`)}>
                    <td data-label="Staff"><b>{r.user}</b></td>
                    <td data-label="Policy signed">
                      {r.signed
                        ? <button className="link-chip signed" title={r.signed_at ? `Signed ${dayTime(r.signed_at)} — click to undo` : "Click to undo"}
                            onClick={(e) => sign(r.user, false, e)}><Icon name="check" size={14} /> Signed</button>
                        : <button className="link-chip mark" onClick={(e) => sign(r.user, true, e)}>Mark signed</button>}
                    </td>
                    <td data-label="PCs">{r.pcs.join(", ")}</td>
                    <td data-label="Sessions">{r.sessions} <small className="muted">· {r.workbooks} {r.workbooks === 1 ? "workbook" : "workbooks"}</small></td>
                    <td data-label="Changes">{r.changes}</td>
                    <td data-label="Alerts"><Bar value={r.alerts} max={max("alerts")} tone="alert" /></td>
                    <td data-label="Reviews">{r.reviews}</td>
                    <td data-label="After hours"><Bar value={r.after_hours} max={max("after_hours")} tone="late" /></td>
                    <td data-label="Last active">{ago(r.last)}</td>
                    <td className="go"><Icon name="arrow" size={16} /></td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
        {data && <p className="muted small table-foot">After hours = edits {hoursText(data.hours)}. Change it with an hours rule.</p>}
      </Card>
    </>
  );
}

export function Branches() {
  const navigate = useNavigate();
  const [days, setDays] = useState(30);
  const { data, error } = useData(() => api.branches(days), [days]);
  const rows = data?.branches ?? [];
  const maxAlerts = Math.max(0, ...rows.map((r) => r.alerts));

  return (
    <>
      <PageHeader title="Branches" sub="Where the problems are. Most alerts first."
        actions={<Period days={days} onChange={setDays} />} />
      {error && <Problem text={error} />}
      {!data && !error && <Loading />}
      {data && rows.length === 0 && <Empty text="No branches yet. Give each PC a branch under PCs." icon="pc" />}
      <div className="branch-grid">
        {rows.map((r) => {
          const key = r.branch || "-";
          return (
            <button key={key} className="branch" onClick={() => navigate(`/reports?branch=${encodeURIComponent(key)}&days=${days}`)}>
              <span className="branch-top">
                <b>{r.branch || "No branch"}</b>
                <small className="muted">{r.pcs.length} {r.pcs.length === 1 ? "PC" : "PCs"} · {r.staff} staff</small>
              </span>
              <span className="branch-alerts">
                <Bar value={r.alerts} max={maxAlerts} tone="alert" />
                <small>{r.alerts === 1 ? "alert" : "alerts"}</small>
              </span>
              <span className="branch-stats">
                <span><b>{r.sessions}</b> sessions</span>
                <span><b>{r.changes}</b> changes</span>
                <span><b>{r.reviews}</b> to review</span>
                <span><b>{r.after_hours}</b> after hours</span>
              </span>
              <small className="muted">Last activity {ago(r.last)}</small>
            </button>
          );
        })}
      </div>
    </>
  );
}
