// Small building blocks shared by every page.
import { useEffect, useState } from "react";
import type { ReactNode } from "react";
import { Icon } from "./Icon";
import type { IconName } from "./Icon";

const levelText: Record<string, string> = { Alert: "Alert", Review: "Review", Info: "All good", Open: "Open now" };

/** Level with icon + word: never colour alone. */
export function Badge({ level }: { level: string }) {
  const icon = level === "Alert" ? "alert" : level === "Review" ? "clock" : level === "Open" ? "spark" : "check";
  return (
    <span className={`badge ${level.toLowerCase()}`}>
      <Icon name={icon} size={13} /> {levelText[level] ?? level}
    </span>
  );
}

export function PageHeader({ title, sub, actions }: { title: string; sub?: ReactNode; actions?: ReactNode }) {
  return (
    <div className="page-header">
      <div>
        <h1>{title}</h1>
        {sub && <p className="muted">{sub}</p>}
      </div>
      {actions && <div className="page-actions">{actions}</div>}
    </div>
  );
}

export function Card({ title, action, children, className = "" }: { title?: ReactNode; action?: ReactNode; children: ReactNode; className?: string }) {
  return (
    <section className={`card ${className}`}>
      {(title || action) && (
        <header className="card-head">
          {title && <h2>{title}</h2>}
          {action}
        </header>
      )}
      {children}
    </section>
  );
}

export function Stat({ icon, label, value, sub, tone = "" }: { icon: IconName; label: string; value: ReactNode; sub?: ReactNode; tone?: string }) {
  return (
    <div className={`stat ${tone}`}>
      <span className="stat-icon"><Icon name={icon} size={20} /></span>
      <span className="stat-label">{label}</span>
      <span className="stat-value">{value}</span>
      {sub && <span className="stat-sub">{sub}</span>}
    </div>
  );
}

/** True once `ms` have passed: for "this is taking a while" messages. */
export function useSlow(active: boolean, ms = 4000): boolean {
  const [slow, setSlow] = useState(false);
  useEffect(() => {
    setSlow(false);
    if (!active) return;
    const timer = setTimeout(() => setSlow(true), ms);
    return () => clearTimeout(timer);
  }, [active, ms]);
  return slow;
}

/** The free cloud server sleeps after 15 quiet minutes and takes about a minute to wake: say so. */
export const WAKING = "Waking up the server. The first visit after a quiet spell can take up to a minute.";

export function Loading() {
  const slow = useSlow(true);
  return (
    <div className="state" role="status">
      <span className="spinner" aria-hidden="true" /> {slow ? WAKING : "Loading…"}
    </div>
  );
}
export const Empty = ({ text, icon = "check" }: { text: string; icon?: IconName }) => (
  <div className="state"><Icon name={icon} size={28} /> {text}</div>
);
export const Problem = ({ text }: { text: string }) => <div className="state problem"><Icon name="alert" size={28} /> {text}</div>;

/** "480 → 100" with the old value struck through. */
export function Change({ before, after }: { before?: string | null; after?: string | null }) {
  return (
    <span className="change">
      {before ? <span className="was">{before}</span> : <span className="none">empty</span>}
      <Icon name="arrow" size={14} />
      {after && after !== "(deleted)" ? <span className="now">{after}</span> : <span className="none">deleted</span>}
    </span>
  );
}

/** "-79%". Up isn't good and down isn't bad (a salary jump is the worry): size, not direction, sets the tone. */
export function Pct({ value }: { value: number | null }) {
  if (value === null) return null;
  return <span className={`pct ${Math.abs(value) >= 20 ? "big" : ""}`}>{value > 0 ? "+" : ""}{value}%</span>;
}

/** A button that downloads an export, with its own busy state and error. */
export function DownloadButton({ label, icon, run }: { label: string; icon: IconName; run: () => Promise<void> }) {
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  return (
    <span className="download">
      <button disabled={busy} title={error || undefined}
        onClick={async () => {
          setBusy(true);
          setError("");
          try { await run(); } catch (e) { setError(e instanceof Error ? e.message : "Couldn't download."); } finally { setBusy(false); }
        }}>
        <Icon name={icon} size={18} /> {busy ? "Making…" : label}
      </button>
      {error && <small className="error">{error}</small>}
    </span>
  );
}
