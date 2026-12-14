// The landing page: how things stand, at a glance, then the latest of each.
import { Link } from "react-router";
import { ago, api, dayTime, longDate, plural } from "../api";
import type { Session } from "../api";
import ActivityChart from "../components/ActivityChart";
import { Icon } from "../components/Icon";
import { Badge, Card, Empty, Loading, PageHeader, Problem, Stat } from "../components/ui";
import { useData } from "../lib/data";
import { useNotices } from "../layout/Shell";

function greeting(): string {
  const h = new Date().getHours();
  return h < 12 ? "Good morning" : h < 17 ? "Good afternoon" : "Good evening";
}

export default function Home() {
  const overview = useData(api.overview);
  const week = useData(() => api.sessions({ days: 7 }));
  const pcs = useData(api.devices);
  const { unseen } = useNotices();

  if (overview.error) return <Problem text={overview.error} />;
  const o = overview.data;
  if (!o) return <Loading />;

  const tone = o.alerts ? "alert" : o.reviews ? "review" : "clear";
  const sessions = week.data ?? [];
  const openNow = sessions.filter((s) => !s.closed_at);

  return (
    <>
      <PageHeader title={greeting()} sub={longDate(new Date())}
        actions={<Link className="button primary" to="/reports"><Icon name="report" size={18} /> All reports</Link>} />

      <Link to={tone === "clear" ? "/reports" : "/alerts"} className={`banner ${tone}`}>
        <span className="banner-icon"><Icon name={tone === "clear" ? "check" : "alert"} size={26} /></span>
        <span className="banner-text">
          <b>{o.headline}</b>
          <small>{tone === "clear" ? "Nothing needs you right now. Every workbook is being watched."
            : "Changes to existing figures were found. Open them to see what changed, who and when."}</small>
        </span>
        <span className="banner-go">{tone === "clear" ? "See reports" : "Open alerts"} <Icon name="arrow" size={16} /></span>
      </Link>

      <div className="stats">
        <Stat icon="alert" label="Alerts" value={o.alerts} sub="need you" tone={o.alerts ? "alert" : ""} />
        <Stat icon="clock" label="To review" value={o.reviews} sub="not urgent" tone={o.reviews ? "review" : ""} />
        <Stat icon="pc" label="PCs online" value={`${o.pcs_online}/${o.pcs}`} sub={o.pcs_silent.length ? `${o.pcs_silent.length} quiet over a day` : "all reporting"} tone={o.pcs_silent.length ? "review" : ""} />
        <Stat icon="sheet" label="Sessions this week" value={o.sessions_7d} sub={`${o.changes_7d} changes · ${o.entries_7d} new entries`} />
      </div>

      <div className="grid-2">
        <Card title="Activity, last 7 days" action={<Link to="/reports" className="link">Reports</Link>} className="span-2-wide">
          {week.data ? <ActivityChart sessions={sessions} /> : <Loading />}
        </Card>

        <Card title="Needs you" action={<Link to="/alerts" className="link">All alerts</Link>}>
          {unseen.length === 0 && <Empty text="Nothing new. All caught up." />}
          <ul className="list">
            {unseen.slice(0, 5).map((e) => (
              <li key={e.id}>
                <Link to={e.session_id ? `/reports/${e.session_id}` : "/alerts"}>
                  <Badge level={e.level} />
                  <span className="list-main"><b>{e.title}</b><small>{e.pc} · {ago(e.at)}</small></span>
                  <Icon name="arrow" size={16} className="list-go" />
                </Link>
              </li>
            ))}
          </ul>
        </Card>

        <Card title="Open right now" action={<span className="muted small">{plural(openNow.length, "workbook")}</span>}>
          {openNow.length === 0 && <Empty text="No workbook is open on any PC." icon="book" />}
          <ul className="list">
            {openNow.slice(0, 5).map((s: Session) => (
              <li key={s.id}>
                <Link to={`/reports/${s.id}`}>
                  <span className="live-dot" aria-label="open now" />
                  <span className="list-main"><b>{s.workbook}</b><small>{s.user} on {s.pc} · since {dayTime(s.opened_at)}</small></span>
                  <Icon name="arrow" size={16} className="list-go" />
                </Link>
              </li>
            ))}
          </ul>
        </Card>

        <Card title="PCs" action={<Link to="/pcs" className="link">Manage</Link>} className="span-2-wide">
          {!pcs.data && <Loading />}
          {pcs.data?.length === 0 && <Empty text="No PCs connected yet." icon="pc" />}
          <div className="pc-strip">
            {pcs.data?.filter((d) => d.active).map((d) => (
              <Link key={d.id} to={`/reports?device=${d.id}`} className="pc-chip">
                <span className={`dot ${d.online ? "on" : ""}`} />
                <span><b>{d.name}</b><small>{d.branch || "No branch"} · {d.online ? "Online" : `seen ${ago(d.last_seen)}`}</small></span>
              </Link>
            ))}
            <Link to="/pcs/connect" className="pc-chip add"><Icon name="plus" size={18} /> Connect a PC</Link>
          </div>
        </Card>
      </div>
    </>
  );
}
