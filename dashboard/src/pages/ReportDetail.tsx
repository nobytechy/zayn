// One workbook session, laid out: what to look at first, the facts, then every edit with its time.
import { useState } from "react";
import { Link, useParams } from "react-router";
import { api, clock, dayTime, download, duration, plural } from "../api";
import type { Finding, ReportDetail as Detail, TimelineItem } from "../api";
import { Icon } from "../components/Icon";
import { Decision } from "../components/Decision";
import { Badge, Card, Change, DownloadButton, Empty, Loading, Pct, Problem } from "../components/ui";
import { useAuth, useData } from "../lib/data";
import { useNotices } from "../layout/Shell";

const headline: Record<string, string> = {
  Alert: "Look at this now",
  Review: "Worth a look",
  Info: "Nothing to report",
  Open: "Open now: edits so far",
};

export default function ReportDetail() {
  const { id = "" } = useParams();
  const { data, error } = useData(() => api.session(id), [id]);
  if (error) return <Problem text={error} />;
  if (!data) return <Loading />;
  return <Report r={data} />;
}

function Report({ r }: { r: Detail }) {
  const { guard } = useAuth();
  const notices = useNotices();
  const level = r.closed_at ? r.level : "Open";
  const unseen = notices.unseen.find((e) => e.session_id === r.id);
  const markSeen = async () => {
    if (!unseen) return;
    await guard(api.seen(unseen.id)).catch(() => undefined);
    notices.reload();
  };

  return (
    <div className="report-page">
      <Link to="/reports" className="back"><Icon name="back" size={16} /> Reports</Link>

      <section className={`report-hero ${level.toLowerCase()}`}>
        <div className="report-hero-main">
          <Badge level={level} />
          <h1>{r.workbook}</h1>
          <p className="report-headline">{headline[level] ?? r.level}</p>
          {r.path && <p className="path"><Icon name="folder" size={15} /> {r.path}</p>}
        </div>
        <div className="report-hero-actions">
          {unseen && <button className="primary" onClick={markSeen}><Icon name="check" size={18} /> Mark as seen</button>}
          <DownloadButton label="PDF" icon="report" run={() => download(`/v1/owner/export/reports/${r.id}.pdf`, "Zayn report.pdf")} />
          <DownloadButton label="Excel" icon="sheet" run={() => download(`/v1/owner/export/reports/${r.id}.xlsx`, "Zayn report.xlsx")} />
        </div>
      </section>

      <dl className="facts">
        <Fact icon="clock" label="Opened" value={dayTime(r.opened_at)} />
        <Fact icon="clock" label="Closed" value={r.closed_at ? dayTime(r.closed_at) : "Still open"} />
        <Fact icon="spark" label="Time open" value={duration(r.opened_at, r.closed_at) + (r.closed_at ? "" : " so far")} />
        <Fact icon="user" label="Windows user" value={r.user || "—"} />
        <Fact icon="pc" label="PC" value={`${r.pc}${r.branch ? ` · ${r.branch}` : ""}`} />
        <Fact icon="check" label="Policy signed?" value={r.policy_signed ? `Yes, ${dayTime(r.policy_signed)}` : "Not recorded"}
          tone={r.policy_signed ? "" : "warn"} />
        <Fact icon="save" label="Saved?" value={r.closed_at ? capital(r.save_status) || "—" : "Not yet closed"}
          tone={/without|not saved/i.test(r.save_status) ? "warn" : ""} />
      </dl>

      {r.recovered && !r.items.some((f) => f.text.startsWith("Excel closed without Zayn")) && (
        <p className="callout warn">
          <Icon name="alert" size={18} />
          Excel closed without Zayn (crash, power cut, or forced closed in Task Manager). Zayn rebuilt this report from its signed records.
        </p>
      )}

      {r.closed_at && (
        <Card title={r.items.length ? `${plural(r.items.length + r.items_more, "thing")} to note` : "Things to note"}>
          {r.items.length === 0 && <Empty text="No changes to existing data. Only normal data entry." />}
          <ul className="findings">
            {r.items.map((f, i) => <FindingRow key={i} f={f} />)}
          </ul>
          {r.items_more > 0 && <p className="muted small">… and {r.items_more} more: see every edit below.</p>}
          {r.notes.length > 0 && (
            <div className="notes">{r.notes.map((n) => <span key={n} className="note-chip">{capital(n)}</span>)}</div>
          )}
        </Card>
      )}

      {r.rule_hits.length > 0 && (
        <Card title="Your rules found">
          <ul className="rule-hits">
            {r.rule_hits.map((h) => (
              <li key={h.rule_id}>
                <span className="rule-hit-head"><Badge level={h.level} /> <b>{h.rule}</b> <span className="muted">({h.count})</span></span>
                <ul>{h.examples.map((x) => <li key={x}>{x}</li>)}</ul>
              </li>
            ))}
          </ul>
        </Card>
      )}

      {r.alerts.filter((a) => a.level !== "Info").map((a) => (
        <Card key={a.id} title="Your decision" className="decision-card">
          <p className="muted small">{a.title}</p>
          <Decision eventId={a.id} notes={a.notes} onSaved={notices.reload} />
        </Card>
      ))}

      <Timeline items={r.timeline} more={r.timeline_more} open={!r.closed_at} />

      {r.report && (
        <details className="raw-report">
          <summary>Report as the PC sent it</summary>
          <pre className="raw">{r.report}</pre>
        </details>
      )}
    </div>
  );
}

function Fact({ icon, label, value, tone = "" }: { icon: Parameters<typeof Icon>[0]["name"]; label: string; value: string; tone?: string }) {
  return (
    <div className={`fact ${tone}`}>
      <dt><Icon name={icon} size={15} /> {label}</dt>
      <dd>{value}</dd>
    </div>
  );
}

function FindingRow({ f }: { f: Finding }) {
  return (
    <li className={`finding ${f.high ? "high" : ""}`}>
      <span className="finding-icon"><Icon name={f.high ? "alert" : "spark"} size={18} /></span>
      <div className="finding-body">
        {f.what ? (
          <>
            <b>{f.what}</b>
            <div className="finding-change">
              {f.kind === "formula-replaced" && <span className="tag">Formula replaced by a typed number</span>}
              <Change before={f.before} after={f.after} />
              <Pct value={f.change} />
            </div>
          </>
        ) : <span>{f.text}</span>}
        {(f.outside || f.via_zayn) && (
          <div className="tags">
            {f.outside && <span className="tag warn">While Zayn wasn't watching</span>}
            {f.via_zayn && <span className="tag">Done through the Zayn chat</span>}
          </div>
        )}
      </div>
    </li>
  );
}

function Timeline({ items, more, open }: { items: TimelineItem[]; more: boolean; open: boolean }) {
  const [all, setAll] = useState(false);
  const edits = items.filter((t) => t.type === "edit" || t.type === "finding");
  const changes = edits.filter((t) => t.type === "finding" || t.kind !== "added");
  // "Changes" hides plain new entries (typing into empty cells); everything else always shows.
  const shown = items.filter((t) => all || t.type !== "edit" || t.kind !== "added");

  return (
    <Card title={open ? "Edits so far" : "Every edit, in order"}
      action={edits.length > 0 && (
        <div className="segmented" role="group" aria-label="Which edits">
          <button className={!all ? "on" : ""} onClick={() => setAll(false)}>Changes ({changes.length})</button>
          <button className={all ? "on" : ""} onClick={() => setAll(true)}>All ({edits.length})</button>
        </div>
      )}>
      {open && <p className="muted small">Updates as the PC syncs (about every 2 minutes).</p>}
      {edits.length === 0 && <Empty text={open ? "No edits yet." : "No edits were recorded for this session."} icon="sheet" />}
      {edits.length > 0 && (
        <ol className="timeline">
          {shown.map((t, i) => <TimelineRow key={i} t={t} />)}
        </ol>
      )}
      {!all && edits.length > changes.length && (
        <button className="link" onClick={() => setAll(true)}>
          Show {plural(edits.length - changes.length, "new entry", "new entries")} too
        </button>
      )}
      {more && <p className="muted small">Showing the first 1,000 edits.</p>}
    </Card>
  );
}

const kindText: Record<string, string> = { changed: "Changed", added: "Added", deleted: "Deleted" };

function TimelineRow({ t }: { t: TimelineItem }) {
  if (t.type === "session-start" || t.type === "session-end") {
    return (
      <li className="tl marker">
        <time>{clock(t.at)}</time>
        <span className="tl-dot" />
        <span className="tl-body"><b>{t.type === "session-start" ? "Workbook opened" : "Workbook closed"}</b></span>
      </li>
    );
  }
  const kind = t.type === "finding" ? "finding" : t.kind ?? "changed";
  return (
    <li className={`tl ${kind}`}>
      <time>{clock(t.at)}</time>
      <span className="tl-dot" />
      <span className="tl-body">
        <span className="tl-head">
          <span className="tag kind">{kindText[kind] ?? findingText(t.kind)}</span>
          {t.sheet && <code>{t.sheet}!{t.cell}</code>}
          {t.via_zayn && <span className="tag">Zayn chat</span>}
        </span>
        {t.what && <b className="tl-what">{t.what}</b>}
        {t.type === "edit" ? <Change before={t.before} after={t.after} /> : t.after && <span>{t.after}</span>}
      </span>
    </li>
  );
}

function findingText(kind?: string): string {
  switch (kind) {
    case "RowsOrColumns": return "Rows or columns";
    case "BulkChange": return "Many cells at once";
    case "SavedAs": return "Saved as";
    case "CopyOf": return "Copy";
    case "RecordTampered": return "Record edited";
    default: return kind ?? "Event";
  }
}

const capital = (s: string) => (s ? s[0].toUpperCase() + s.slice(1) : s);
