import { useState } from "react";
import { Link } from "react-router";
import { ago, api, plural } from "../api";
import { Icon } from "../components/Icon";
import { Badge, Empty, Loading, PageHeader, Problem } from "../components/ui";
import { useData } from "../lib/data";

export default function Workbooks() {
  const { data, error } = useData(api.workbooks);
  const [q, setQ] = useState("");
  const list = (data ?? []).filter((w) => [w.name, ...w.other_names, ...w.pcs].join(" ").toLowerCase().includes(q.toLowerCase()));

  return (
    <>
      <PageHeader title="Workbooks" sub="Each workbook Zayn knows, even when it's renamed or saved as a copy." />
      <label className="search wide">
        <Icon name="search" size={18} />
        <input type="search" placeholder="Search workbooks or PCs…" value={q} onChange={(e) => setQ(e.target.value)} aria-label="Search workbooks" />
      </label>
      {error && <Problem text={error} />}
      {!data && !error && <Loading />}
      {data && list.length === 0 && <Empty text={data.length ? "No workbook matches." : "No workbooks yet. They appear after a PC syncs."} icon="book" />}
      <div className="book-grid">
        {list.map((w) => (
          <Link key={w.workbook_id} className="book" to={`/reports?workbook=${w.workbook_id}&name=${encodeURIComponent(w.name)}&days=90`}>
            <div className="book-top">
              <span className="book-icon"><Icon name="sheet" size={22} /></span>
              <Badge level={w.alerts ? "Alert" : w.reviews ? "Review" : "Info"} />
            </div>
            <b className="book-name">{w.name}</b>
            {w.other_names.length > 0 && <small className="muted">Also saved as {w.other_names.join(", ")}</small>}
            <div className="book-stats">
              <span><b>{w.sessions}</b> {w.sessions === 1 ? "session" : "sessions"}</span>
              <span><b>{w.alerts}</b> {w.alerts === 1 ? "alert" : "alerts"}</span>
              <span><b>{w.reviews}</b> to review</span>
            </div>
            <small className="muted"><Icon name="pc" size={14} /> {w.pcs.join(", ")} · last opened {ago(w.last)}</small>
          </Link>
        ))}
      </div>
      {list.length > 0 && <p className="muted small">{plural(list.length, "workbook")} · last 90 days</p>}
    </>
  );
}
