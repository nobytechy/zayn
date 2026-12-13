import { useCallback, useEffect, useState } from "react";
import type { ReactNode } from "react";
import { ago, api, auth, LoggedOut, when } from "./api";
import type { Device, Event, Overview, Session, Workbook } from "./api";

// One screen at a time; Menu to move between them. Phone first (Samsung, portrait).
type Screen =
  | { name: "home" }
  | { name: "alerts" }
  | { name: "alert"; event: Event }
  | { name: "reports"; workbook?: Workbook }
  | { name: "report"; id: string }
  | { name: "workbooks" }
  | { name: "pcs" }
  | { name: "connect" }
  | { name: "rename"; device: Device };

export default function App() {
  const [loggedIn, setLoggedIn] = useState(!!auth.get());
  const [screen, setScreen] = useState<Screen>({ name: "home" });
  const [menu, setMenu] = useState(false);

  const go = (s: Screen) => {
    setScreen(s);
    setMenu(false);
    window.scrollTo(0, 0);
  };

  // Any call that finds the session expired brings the login back.
  const guard = useCallback(<T,>(promise: Promise<T>) =>
    promise.catch((e: unknown) => {
      if (e instanceof LoggedOut) setLoggedIn(false);
      throw e;
    }), []);

  if (!loggedIn) return <Login onDone={() => setLoggedIn(true)} />;

  return (
    <div className="app">
      <header className="bar">
        <button className="brand" onClick={() => go({ name: "home" })} aria-label="Home">
          <img src="/zayn.svg" alt="" /> Zayn
        </button>
        <button className="menu-button" onClick={() => setMenu(!menu)}>{menu ? "Close" : "Menu"}</button>
      </header>

      {menu && (
        <nav className="menu">
          <button onClick={() => go({ name: "alerts" })}>Alerts</button>
          <button onClick={() => go({ name: "reports" })}>Reports</button>
          <button onClick={() => go({ name: "workbooks" })}>Workbooks</button>
          <button onClick={() => go({ name: "pcs" })}>PCs</button>
          <button className="quiet" onClick={() => { auth.clear(); setLoggedIn(false); }}>Log out</button>
        </nav>
      )}

      <main>
        {screen.name === "home" && <Home guard={guard} go={go} />}
        {screen.name === "alerts" && <Alerts guard={guard} go={go} />}
        {screen.name === "alert" && <AlertDetail guard={guard} go={go} event={screen.event} />}
        {screen.name === "reports" && <Reports guard={guard} go={go} workbook={screen.workbook} />}
        {screen.name === "report" && <ReportDetail guard={guard} go={go} id={screen.id} />}
        {screen.name === "workbooks" && <Workbooks guard={guard} go={go} />}
        {screen.name === "pcs" && <Pcs guard={guard} go={go} />}
        {screen.name === "connect" && <Connect guard={guard} go={go} />}
        {screen.name === "rename" && <Rename guard={guard} go={go} device={screen.device} />}
      </main>
    </div>
  );
}

type Guard = <T>(p: Promise<T>) => Promise<T>;
interface Props { guard: Guard; go: (s: Screen) => void }

/** Loads data, refreshes every minute, and shows a friendly message on failure. */
function useData<T>(load: () => Promise<T>, guard: Guard, deps: unknown[] = []) {
  const [data, setData] = useState<T | null>(null);
  const [error, setError] = useState("");
  const reload = useCallback(() => {
    guard(load()).then((d) => { setData(d); setError(""); })
      .catch((e: unknown) => { if (!(e instanceof LoggedOut)) setError("Can't reach Zayn's server. Check the internet, then try again."); });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, deps);
  useEffect(() => {
    reload();
    const timer = setInterval(reload, 60_000);
    return () => clearInterval(timer);
  }, [reload]);
  return { data, error, reload };
}

// ───────────────────────────── login ─────────────────────────────

function Login({ onDone }: { onDone: () => void }) {
  const [password, setPassword] = useState("");
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const submit = async () => {
    setBusy(true);
    setError("");
    try {
      await api.login(password);
      onDone();
    } catch (e) {
      setError(e instanceof Error ? e.message : "Couldn't log in.");
    } finally {
      setBusy(false);
    }
  };
  return (
    <div className="login">
      <img src="/zayn.svg" alt="" className="logo" />
      <h1>Zayn</h1>
      <p className="muted">Owner's dashboard</p>
      <input type="password" autoFocus placeholder="Password" value={password}
        onChange={(e) => setPassword(e.target.value)} onKeyDown={(e) => e.key === "Enter" && submit()} />
      {error && <p className="error">{error}</p>}
      <button className="primary big" disabled={busy || !password} onClick={submit}>{busy ? "…" : "Log in"}</button>
    </div>
  );
}

// ───────────────────────────── home: one button ─────────────────────────────

function Home({ guard, go }: Props) {
  const { data, error } = useData<Overview>(api.overview, guard);
  if (error) return <Problem text={error} />;
  if (!data) return <Loading />;
  const tone = data.alerts ? "alert" : data.reviews ? "review" : "clear";
  return (
    <div className="home">
      <button className={`status ${tone}`} onClick={() => go(tone === "clear" ? { name: "reports" } : { name: "alerts" })}>
        <span className="status-icon">{tone === "clear" ? "✓" : data.alerts || data.reviews}</span>
        <span className="status-text">{data.headline}</span>
        <span className="status-hint">{tone === "clear" ? "See this week's reports" : "Tap to see them"}</span>
      </button>
      <p className="muted center">
        {data.pcs_online} of {data.pcs} PC{data.pcs === 1 ? "" : "s"} online · {data.sessions_7d} workbook session{data.sessions_7d === 1 ? "" : "s"} this week
      </p>
      {data.pcs_silent.length > 0 && (
        <button className="note" onClick={() => go({ name: "pcs" })}>
          ⚠ {data.pcs_silent.map((d) => d.name).join(", ")} quiet for over a day
        </button>
      )}
      {data.pcs === 0 && <button className="primary" onClick={() => go({ name: "connect" })}>Connect your first PC</button>}
    </div>
  );
}

// ───────────────────────────── alerts ─────────────────────────────

function Alerts({ guard, go }: Props) {
  const { data, error } = useData(() => api.events(), guard);
  if (error) return <Problem text={error} />;
  if (!data) return <Loading />;
  const open = data.filter((e) => !e.seen);
  const seen = data.filter((e) => e.seen);
  return (
    <section>
      <h2>Alerts</h2>
      {data.length === 0 && <Empty text="Nothing to worry about." />}
      {open.map((e) => <EventRow key={e.id} event={e} onClick={() => go({ name: "alert", event: e })} />)}
      {seen.length > 0 && <h3>Seen</h3>}
      {seen.map((e) => <EventRow key={e.id} event={e} onClick={() => go({ name: "alert", event: e })} />)}
    </section>
  );
}

function EventRow({ event, onClick }: { event: Event; onClick: () => void }) {
  return (
    <button className={`row ${event.seen ? "dim" : ""}`} onClick={onClick}>
      <Badge level={event.level} />
      <span className="row-main">
        <span className="row-title">{event.title}</span>
        <span className="row-sub">{ago(event.at)}</span>
      </span>
    </button>
  );
}

function AlertDetail({ guard, go, event }: Props & { event: Event }) {
  const [busy, setBusy] = useState(false);
  const markSeen = async () => {
    setBusy(true);
    await guard(api.seen(event.id)).catch(() => undefined);
    go({ name: "alerts" });
  };
  return (
    <section>
      <Back onClick={() => go({ name: "alerts" })} />
      <p><Badge level={event.level} /> <span className="muted">{when(event.at)} · {event.pc}</span></p>
      <h2>{event.title}</h2>
      {event.detail && <pre className="report">{event.detail}</pre>}
      <div className="actions">
        {event.session_id && <button onClick={() => go({ name: "report", id: event.session_id! })}>Full report</button>}
        {!event.seen && <button className="primary" disabled={busy} onClick={markSeen}>Mark as seen</button>}
      </div>
    </section>
  );
}

// ───────────────────────────── reports ─────────────────────────────

function Reports({ guard, go, workbook }: Props & { workbook?: Workbook }) {
  const [q, setQ] = useState("");
  const [level, setLevel] = useState("");
  const [days, setDays] = useState(30);
  const [device, setDevice] = useState("");
  const pcs = useData(api.devices, guard).data ?? [];
  const { data, error } = useData(() => api.sessions({ q, level, days, device, workbook_id: workbook?.workbook_id }), guard,
    [q, level, days, device, workbook?.workbook_id]);
  return (
    <section>
      {workbook && <Back onClick={() => go({ name: "workbooks" })} />}
      <h2>{workbook ? workbook.name : "Reports"}</h2>
      <input type="search" placeholder="Search workbooks" value={q} onChange={(e) => setQ(e.target.value)} />
      <div className="filters">
        <div className="chips">
          {["", "Alert", "Review", "Info"].map((l) => (
            <button key={l} className={`chip ${level === l ? "on" : ""}`} onClick={() => setLevel(l)}>{l || "All"}</button>
          ))}
        </div>
        <div className="selects">
          <select value={days} onChange={(e) => setDays(Number(e.target.value))}>
            <option value={1}>Today</option><option value={7}>7 days</option><option value={30}>30 days</option><option value={90}>90 days</option>
          </select>
          <select value={device} onChange={(e) => setDevice(e.target.value)}>
            <option value="">All PCs</option>
            {pcs.map((d) => <option key={d.id} value={d.id}>{d.name}</option>)}
          </select>
        </div>
      </div>
      {error && <Problem text={error} />}
      {!data && !error && <Loading />}
      {data?.length === 0 && <Empty text="No reports for this search." />}
      {data?.map((s) => <SessionRow key={s.id} session={s} onClick={() => go({ name: "report", id: s.id })} />)}
    </section>
  );
}

function SessionRow({ session, onClick }: { session: Session; onClick: () => void }) {
  const what = session.findings ? `${session.findings} change${session.findings === 1 ? "" : "s"} to existing data`
    : session.new_entries ? `${session.new_entries} new entries` : "no changes";
  return (
    <button className="row" onClick={onClick}>
      <Badge level={session.level} />
      <span className="row-main">
        <span className="row-title">{session.workbook}</span>
        <span className="row-sub">{session.pc} · {session.user} · {ago(session.opened_at)} · {what}</span>
      </span>
    </button>
  );
}

function ReportDetail({ guard, go, id }: Props & { id: string }) {
  const { data, error } = useData(() => api.session(id), guard, [id]);
  if (error) return <Problem text={error} />;
  if (!data) return <Loading />;
  return (
    <section>
      <Back onClick={() => go({ name: "reports" })} />
      <p><Badge level={data.level} /> <span className="muted">{data.pc}{data.branch && ` · ${data.branch}`} · {data.user}</span></p>
      <h2>{data.workbook}</h2>
      <p className="muted">
        Opened {when(data.opened_at)}{data.closed_at && `, closed ${when(data.closed_at)}`} · {data.save_status}
        {data.recovered && " · Excel closed abnormally"}
      </p>
      <pre className="report">{data.report || "No report yet: the workbook is still open."}</pre>
      {data.path && <p className="muted small">{data.path}</p>}
    </section>
  );
}

// ───────────────────────────── workbooks ─────────────────────────────

function Workbooks({ guard, go }: Props) {
  const { data, error } = useData(api.workbooks, guard);
  if (error) return <Problem text={error} />;
  if (!data) return <Loading />;
  return (
    <section>
      <h2>Workbooks</h2>
      {data.length === 0 && <Empty text="No workbooks yet. They appear after a PC syncs." />}
      {data.map((w) => (
        <button key={w.workbook_id} className="row" onClick={() => go({ name: "reports", workbook: w })}>
          <Badge level={w.alerts ? "Alert" : w.reviews ? "Review" : "Info"} />
          <span className="row-main">
            <span className="row-title">{w.name}</span>
            <span className="row-sub">
              {w.pcs.join(", ")} · {w.sessions} session{w.sessions === 1 ? "" : "s"} · {ago(w.last)}
              {w.other_names.length > 0 && ` · also saved as ${w.other_names.join(", ")}`}
            </span>
          </span>
        </button>
      ))}
    </section>
  );
}

// ───────────────────────────── PCs ─────────────────────────────

function Pcs({ guard, go }: Props) {
  const { data, error } = useData(api.devices, guard);
  if (error) return <Problem text={error} />;
  if (!data) return <Loading />;
  return (
    <section>
      <h2>PCs</h2>
      <button className="primary" onClick={() => go({ name: "connect" })}>Connect a PC</button>
      {data.length === 0 && <Empty text="No PCs connected yet." />}
      {data.map((d) => (
        <button key={d.id} className={`row ${d.active ? "" : "dim"}`} onClick={() => go({ name: "rename", device: d })}>
          <span className={`dot ${d.online ? "on" : ""}`} aria-label={d.online ? "online" : "offline"} />
          <span className="row-main">
            <span className="row-title">{d.name}{d.branch && ` · ${d.branch}`}</span>
            <span className="row-sub">
              {d.active ? (d.online ? "Online" : `Last seen ${ago(d.last_seen)}`) : "Switched off"} · {d.user} · Zayn {d.version} · {d.records} records
            </span>
          </span>
        </button>
      ))}
    </section>
  );
}

/** Wizard: one question per screen, Back / Next / Cancel only. */
function Wizard({ steps, onCancel }: { steps: { question: string; field?: ReactNode; next?: () => void; nextLabel?: string; ready?: boolean }[]; onCancel: () => void }) {
  const [i, setI] = useState(0);
  const step = steps[i];
  return (
    <section className="wizard">
      <p className="muted">Step {i + 1} of {steps.length}</p>
      <h2>{step.question}</h2>
      {step.field}
      <div className="wizard-buttons">
        <button onClick={() => (i === 0 ? onCancel() : setI(i - 1))}>{i === 0 ? "Cancel" : "Back"}</button>
        {step.next && (
          <button className="primary" disabled={step.ready === false} onClick={() => { step.next!(); if (i < steps.length - 1) setI(i + 1); }}>
            {step.nextLabel ?? "Next"}
          </button>
        )}
      </div>
    </section>
  );
}

function Connect({ guard, go }: Props) {
  const [branch, setBranch] = useState("");
  const [code, setCode] = useState<{ code: string; expires_at: string } | null>(null);
  const [error, setError] = useState("");
  const make = () => {
    setError("");
    guard(api.pairingCode(branch.trim())).then(setCode).catch(() => setError("Couldn't make a code. Try again."));
  };
  return (
    <Wizard onCancel={() => go({ name: "pcs" })} steps={[
      {
        question: "Which branch is this PC at?",
        field: <input autoFocus placeholder="e.g. Msasa" value={branch} onChange={(e) => setBranch(e.target.value)} />,
        next: make, nextLabel: "Get a code",
      },
      {
        question: code ? "Type this code on the PC" : "Making a code…",
        field: (
          <>
            {error && <p className="error">{error}</p>}
            {code && <p className="code">{code.code}</p>}
            {code && (
              <p className="muted">
                On the PC: Excel → Zayn tab → Help → <b>Connect to the owner's dashboard</b>. The code works once, until {when(code.expires_at)}.
              </p>
            )}
          </>
        ),
        next: () => go({ name: "pcs" }), nextLabel: "Done", ready: !!code,
      },
    ]} />
  );
}

function Rename({ guard, go, device }: Props & { device: Device }) {
  const [name, setName] = useState(device.name);
  const [branch, setBranch] = useState(device.branch);
  const save = (change: Partial<Device>) => guard(api.changeDevice(device.id, change)).then(() => go({ name: "pcs" })).catch(() => undefined);
  return (
    <Wizard onCancel={() => go({ name: "pcs" })} steps={[
      { question: "What should this PC be called?", field: <input autoFocus value={name} onChange={(e) => setName(e.target.value)} />, ready: name.trim().length > 0, next: () => undefined },
      { question: "Which branch is it at?", field: <input autoFocus value={branch} onChange={(e) => setBranch(e.target.value)} />, next: () => undefined },
      {
        question: device.active ? "Save, or switch this PC off?" : "Save, or switch this PC back on?",
        field: (
          <>
            <p className="muted">A switched-off PC can't send anything until you switch it back on.</p>
            <button className={device.active ? "danger" : ""} onClick={() => save({ name: name.trim(), branch: branch.trim(), active: !device.active })}>
              {device.active ? "Switch off" : "Switch on"}
            </button>
          </>
        ),
        next: () => save({ name: name.trim(), branch: branch.trim() }), nextLabel: "Save",
      },
    ]} />
  );
}

// ───────────────────────────── small pieces ─────────────────────────────

function Badge({ level }: { level: string }) {
  return <span className={`badge ${level.toLowerCase()}`}>{level === "Info" ? "OK" : level}</span>;
}
const Back = ({ onClick }: { onClick: () => void }) => <button className="back" onClick={onClick}>← Back</button>;
const Loading = () => <p className="muted center">Loading…</p>;
const Empty = ({ text }: { text: string }) => <p className="muted center">{text}</p>;
const Problem = ({ text }: { text: string }) => <p className="error center">{text}</p>;
