import { useState } from "react";
import { Link } from "react-router";
import { ago, api, dayTime } from "../api";
import type { Event } from "../api";
import { Icon } from "../components/Icon";
import { Decision, OutcomeTag } from "../components/Decision";
import { Badge, Card, Empty, Loading, PageHeader, Problem } from "../components/ui";
import { useAuth, useData } from "../lib/data";
import { useNotices } from "../layout/Shell";

export default function Alerts() {
  const { guard } = useAuth();
  const notices = useNotices();
  const { data, error, reload } = useData(() => api.events());
  const [tab, setTab] = useState<"new" | "seen">("new");
  const [open, setOpen] = useState<number | null>(null);

  const refresh = () => { reload(); notices.reload(); };
  const seen = async (e: Event) => { await guard(api.seen(e.id)).catch(() => undefined); refresh(); };
  const allSeen = async () => { await guard(api.seenAll()).catch(() => undefined); refresh(); };

  const list = (data ?? []).filter((e) => (tab === "new" ? !e.seen : e.seen));
  const newCount = (data ?? []).filter((e) => !e.seen).length;

  return (
    <>
      <PageHeader title="Alerts" sub="Changes to existing figures, tampered records and other things Zayn wants you to see."
        actions={newCount > 0 && <button onClick={allSeen}><Icon name="check" size={18} /> Mark all as seen</button>} />
      <Card>
        <div className="tabs" role="tablist">
          <button role="tab" aria-selected={tab === "new"} className={tab === "new" ? "on" : ""} onClick={() => setTab("new")}>
            Needs attention {newCount > 0 && <span className="tab-count">{newCount}</span>}
          </button>
          <button role="tab" aria-selected={tab === "seen"} className={tab === "seen" ? "on" : ""} onClick={() => setTab("seen")}>Seen</button>
        </div>
        {error && <Problem text={error} />}
        {!data && !error && <Loading />}
        {data && list.length === 0 && <Empty text={tab === "new" ? "Nothing needs you. All caught up." : "Nothing here yet."} />}
        <ul className="alert-list">
          {list.map((e) => (
            <li key={e.id} className={`alert-item ${e.level.toLowerCase()}`}>
              <div className="alert-row">
                <Badge level={e.level} />
                <div className="alert-main">
                  <b>{e.title}</b>
                  <small>{e.pc} · {dayTime(e.at)} · {ago(e.at)}</small>
                  {(e.outcome || e.seen) && (
                    <span className="alert-outcome">
                      <OutcomeTag outcome={e.outcome} />
                      {e.notes.length > 0 && e.notes[e.notes.length - 1].note && <em>“{e.notes[e.notes.length - 1].note}”</em>}
                    </span>
                  )}
                </div>
                <div className="alert-actions">
                  {e.session_id
                    ? <Link className="button small" to={`/reports/${e.session_id}`}>Open report</Link>
                    : <button className="small" onClick={() => setOpen(open === e.id ? null : e.id)}>{open === e.id ? "Hide" : "Details"}</button>}
                  {!e.seen && <button className="small primary" onClick={() => seen(e)}><Icon name="check" size={16} /> Seen</button>}
                </div>
              </div>
              {open === e.id && (
                <div className="alert-open">
                  {e.detail && <pre className="raw">{e.detail}</pre>}
                  <Decision eventId={e.id} notes={e.notes} onSaved={refresh} />
                </div>
              )}
            </li>
          ))}
        </ul>
      </Card>
    </>
  );
}
