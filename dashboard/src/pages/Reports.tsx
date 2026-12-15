// Every workbook session, searchable. Filters live in the address, so links can open a filtered view.
import { Link, useNavigate, useSearchParams } from "react-router";
import { api, dayTime, download, duration, plural } from "../api";
import type { Session } from "../api";
import { Icon } from "../components/Icon";
import { Badge, Card, DownloadButton, Empty, Loading, PageHeader, Problem } from "../components/ui";
import { useData } from "../lib/data";

const LEVELS = [["", "All"], ["Alert", "Alerts"], ["Review", "Review"], ["Info", "All good"], ["Open", "Open now"]];

export default function Reports() {
  const [params, setParams] = useSearchParams();
  const navigate = useNavigate();
  const q = params.get("q") ?? "";
  const level = params.get("level") ?? "";
  const days = Number(params.get("days") ?? 30);
  const device = params.get("device") ?? "";
  const workbook = params.get("workbook") ?? "";
  const workbookName = params.get("name") ?? "";
  const user = params.get("user") ?? "";
  const branch = params.get("branch") ?? "";

  const set = (key: string, value: string) => {
    const next = new URLSearchParams(params);
    if (value) next.set(key, value); else next.delete(key);
    if (key === "workbook" && !value) next.delete("name");
    setParams(next, { replace: true });
  };

  const pcs = useData(api.devices).data ?? [];
  // "Open now" isn't a stored level: fetch all and keep the ones still open.
  const { data, error } = useData(
    () => api.sessions({ q, level: level === "Open" ? "" : level, days, device, workbook_id: workbook, user, branch }),
    [q, level, days, device, workbook, user, branch]);
  const rows = (data ?? []).filter((s) => level !== "Open" || !s.closed_at);

  return (
    <>
      <PageHeader title={workbookName || (user && `Reports by ${user}`) || (branch && `Reports at ${branch === "-" ? "PCs without a branch" : branch}`) || "Reports"}
        sub={workbookName ? "Every session of this workbook, on any PC." : "One report per workbook session: who opened it, what changed, and when."}
        actions={<>
          {(workbook || user || branch) && (
            <button onClick={() => { const n = new URLSearchParams(params); ["workbook", "name", "user", "branch"].forEach((k) => n.delete(k)); setParams(n, { replace: true }); }}>
              <Icon name="close" size={16} /> All reports
            </button>
          )}
          <DownloadButton label="Excel" icon="sheet" run={() => {
            const f = new URLSearchParams();
            Object.entries({ q, level: level === "Open" ? "" : level, days: String(days), device, workbook_id: workbook, user, branch })
              .forEach(([k, v]) => v && f.set(k, v));
            return download(`/v1/owner/export/reports.xlsx?${f}`, "Zayn reports.xlsx");
          }} />
        </>} />

      <Card>
        <div className="filters">
          <label className="search">
            <Icon name="search" size={18} />
            <input type="search" placeholder="Search workbooks…" value={q} onChange={(e) => set("q", e.target.value)} aria-label="Search workbooks" />
          </label>
          <select value={days} onChange={(e) => set("days", e.target.value)} aria-label="Period">
            <option value={1}>Today</option><option value={7}>Last 7 days</option>
            <option value={30}>Last 30 days</option><option value={90}>Last 90 days</option>
          </select>
          <select value={device} onChange={(e) => set("device", e.target.value)} aria-label="PC">
            <option value="">All PCs</option>
            {pcs.map((d) => <option key={d.id} value={d.id}>{d.name}{d.branch && ` · ${d.branch}`}</option>)}
          </select>
        </div>
        <div className="chips">
          {LEVELS.map(([v, label]) => (
            <button key={v} className={`chip ${level === v ? "on" : ""}`} onClick={() => set("level", v)}>{label}</button>
          ))}
        </div>

        {error && <Problem text={error} />}
        {!data && !error && <Loading />}
        {data && rows.length === 0 && <Empty text="No reports match. Try a longer period or clear the search." icon="search" />}

        {rows.length > 0 && (
          <div className="table-wrap">
            <table className="table">
              <thead>
                <tr><th>Result</th><th>Workbook</th><th>PC</th><th>User</th><th>Opened</th><th>Time open</th><th>What happened</th><th /></tr>
              </thead>
              <tbody>
                {rows.map((s) => (
                  <tr key={s.id} onClick={() => navigate(`/reports/${s.id}`)} tabIndex={0}
                    onKeyDown={(e) => e.key === "Enter" && navigate(`/reports/${s.id}`)}>
                    <td data-label="Result"><Badge level={s.closed_at ? s.level : "Open"} /></td>
                    <td data-label="Workbook"><b>{s.workbook}</b></td>
                    <td data-label="PC"><span>{s.pc}{s.branch && <small className="muted"> · {s.branch}</small>}</span></td>
                    <td data-label="User">{s.user}</td>
                    <td data-label="Opened">{dayTime(s.opened_at)}</td>
                    <td data-label="Time open">{duration(s.opened_at, s.closed_at)}{!s.closed_at && " so far"}</td>
                    <td data-label="What happened">{summary(s)}</td>
                    <td className="go"><Link to={`/reports/${s.id}`} aria-label="Open report"><Icon name="arrow" size={16} /></Link></td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
        {rows.length > 0 && <p className="muted small table-foot">{plural(rows.length, "report")}</p>}
      </Card>
    </>
  );
}

function summary(s: Session): string {
  if (!s.closed_at) return "Still open";
  if (s.findings) return `${plural(s.findings, "change")} to existing data`;
  if (s.new_entries) return plural(s.new_entries, "new entry", "new entries");
  return "No changes";
}
