import { useEffect, useState } from "react";
import { Link } from "react-router";
import { ago, api } from "../api";
import { Icon } from "../components/Icon";
import { PoweredBy } from "../components/PoweredBy";
import { Card, Loading, PageHeader, Problem } from "../components/ui";
import { AppUpdates } from "../components/AppUpdates";
import { useAuth, useData } from "../lib/data";

export default function Settings() {
  const { guard } = useAuth();
  const { data, error, reload } = useData(api.settings, [], 3_600_000);   // no refresh while typing
  const outbox = useData(api.outbox);
  const [email, setEmail] = useState("");
  const [note, setNote] = useState<{ ok: boolean; text: string } | null>(null);
  const [busy, setBusy] = useState(false);

  useEffect(() => { if (data) setEmail(data.email); }, [data]);

  if (error) return <Problem text={error} />;
  if (!data) return <Loading />;

  const run = async (work: () => Promise<unknown>, success: string) => {
    setBusy(true);
    setNote(null);
    try {
      await guard(work());
      setNote({ ok: true, text: success });
      reload();
      outbox.reload();
    } catch (e) {
      setNote({ ok: false, text: e instanceof Error ? e.message : "Something went wrong." });
    } finally {
      setBusy(false);
    }
  };
  const toggle = (key: "email_alerts" | "email_reviews", value: boolean) =>
    run(() => api.changeSettings({ [key]: value }), "Saved.");

  return (
    <>
      <PageHeader title="Settings" />

      <Card title="Sign-in PIN">
        {!data.pin_set && (
          <p className="callout warn"><Icon name="alert" size={18} /> You're still using the first PIN from the server. Choose your own.</p>
        )}
        <p className="muted">Your 4-digit PIN signs you in. After 5 wrong tries, signing in is locked for a while, so guessing doesn't work.</p>
        <Link className="button primary" to={data.pin_set ? "/settings/pin" : "/settings/pin?first=1"}>
          <Icon name="edit" size={18} /> {data.pin_set ? "Change PIN" : "Choose my PIN"}
        </Link>
      </Card>

      <Card title="Email alerts">
        {!data.mail_ready && (
          <p className="callout warn">
            <Icon name="alert" size={18} />
            Sending email isn't switched on at the server yet. Your developer sets SMTP_HOST, SMTP_USER, SMTP_PASSWORD and SMTP_FROM. Your choices below are kept meanwhile.
          </p>
        )}
        <p className="muted">Each alert arrives as an email you can read without opening the dashboard.</p>
        <label className="field-label" htmlFor="email">Send to</label>
        <div className="inline-field">
          <input id="email" type="email" inputMode="email" placeholder="you@example.com" value={email} onChange={(e) => setEmail(e.target.value)} />
          <button className="primary" disabled={busy || email.trim() === data.email} onClick={() => run(() => api.changeSettings({ email: email.trim() }), "Email address saved.")}>
            Save
          </button>
        </div>
        <label className="switch">
          <input type="checkbox" checked={data.email_alerts} disabled={busy} onChange={(e) => toggle("email_alerts", e.target.checked)} />
          <span className="switch-track" aria-hidden="true" />
          <span><b>Alerts</b><small>Changes to existing figures: look at these now.</small></span>
        </label>
        <label className="switch">
          <input type="checkbox" checked={data.email_reviews} disabled={busy} onChange={(e) => toggle("email_reviews", e.target.checked)} />
          <span className="switch-track" aria-hidden="true" />
          <span><b>Reviews too</b><small>Less urgent things worth a look.</small></span>
        </label>
        <div className="row-actions">
          <button disabled={busy || !data.email || !data.mail_ready} onClick={() => run(api.testEmail, `Test email sent to ${data.email}. Check your inbox (and spam).`)}>
            <Icon name="arrow" size={18} /> Send a test email
          </button>
        </div>
        {note && <p className={note.ok ? "ok-note" : "error"} role="status">{note.text}</p>}

        {outbox.data && outbox.data.length > 0 && (
          <>
            <h3 className="sub-title">Recent emails</h3>
            <ul className="list">
              {outbox.data.slice(0, 5).map((m) => (
                <li key={m.id} className="outbox-row">
                  <span className={`badge ${m.status === "sent" ? "info" : m.status === "failed" ? "alert" : "review"}`}>
                    {m.status === "sent" ? "Sent" : m.status === "failed" ? "Failed" : "Waiting"}
                  </span>
                  <span className="list-main"><b>{m.subject}</b><small>{m.to} · {ago(m.at)}{m.error && ` · ${m.error}`}</small></span>
                </li>
              ))}
            </ul>
          </>
        )}
      </Card>

      <Card title="Daily summary">
        <p className="muted">One email a day with the whole business: sessions, alerts and PCs that went quiet.</p>
        <label className="switch">
          <input type="checkbox" checked={data.daily_summary} disabled={busy || !data.email}
            onChange={(e) => run(() => api.changeSettings({ daily_summary: e.target.checked }), "Saved.")} />
          <span className="switch-track" aria-hidden="true" />
          <span><b>Send me a daily summary</b><small>{data.email ? `To ${data.email}` : "Add your email address above first."}</small></span>
        </label>
        <label className="field-label" htmlFor="hour">At</label>
        <select id="hour" value={data.daily_hour} disabled={busy}
          onChange={(e) => run(() => api.changeSettings({ daily_hour: Number(e.target.value) }), "Saved.")}>
          {Array.from({ length: 24 }, (_, h) => <option key={h} value={h}>{String(h).padStart(2, "0")}:00</option>)}
        </select>
        <div className="row-actions">
          <button disabled={busy || !data.email || !data.mail_ready} onClick={() => run(api.testSummary, `Today's summary sent to ${data.email}.`)}>
            <Icon name="arrow" size={18} /> Send today's summary now
          </button>
        </div>
      </Card>

      <AppUpdates />

      <Card title="About">
        <p className="muted">Zayn for Excel: the owner's dashboard.</p>
        <PoweredBy className="left" />
      </Card>
    </>
  );
}
