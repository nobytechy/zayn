// The owner's decision on an alert: one tap for the outcome, an optional note, and the history.
import { useState } from "react";
import { api, dayTime } from "../api";
import type { Note, Outcome } from "../api";
import { useAuth } from "../lib/data";
import { Icon } from "./Icon";

export const OUTCOMES: { value: Exclude<Outcome, "note">; label: string; hint: string }[] = [
  { value: "explained", label: "Explained", hint: "It was right, e.g. an approved raise" },
  { value: "checking", label: "Being checked", hint: "You've asked someone" },
  { value: "fixed", label: "Mistake fixed", hint: "It was wrong and has been corrected" },
];
const LABEL: Record<Outcome, string> = { explained: "Explained", checking: "Being checked", fixed: "Mistake fixed", note: "Note" };

export function OutcomeTag({ outcome }: { outcome: Outcome | null }) {
  if (!outcome) return <span className="outcome none">No decision yet</span>;
  return <span className={`outcome ${outcome}`}><Icon name={outcome === "checking" ? "clock" : "check"} size={13} /> {LABEL[outcome]}</span>;
}

export function Decision({ eventId, notes: start, onSaved }: { eventId: number; notes: Note[]; onSaved?: () => void }) {
  const { guard } = useAuth();
  const [notes, setNotes] = useState(start);
  const [choice, setChoice] = useState<Outcome | null>(null);
  const [text, setText] = useState("");
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");

  const save = async () => {
    const outcome = choice ?? "note";
    setBusy(true);
    setError("");
    try {
      const r = await guard(api.addNote(eventId, outcome, text));
      setNotes(r.notes);
      setChoice(null);
      setText("");
      onSaved?.();
    } catch (e) {
      setError(e instanceof Error ? e.message : "Couldn't save.");
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="decision">
      <div className="outcome-choices" role="radiogroup" aria-label="Decision">
        {OUTCOMES.map((o) => (
          <button key={o.value} role="radio" aria-checked={choice === o.value} className={`choice ${choice === o.value ? "on" : ""}`}
            onClick={() => setChoice(choice === o.value ? null : o.value)}>
            <b>{o.label}</b><small>{o.hint}</small>
          </button>
        ))}
      </div>
      <textarea rows={2} maxLength={2000} placeholder="Note (optional), e.g. Approved raise for Nyasha" value={text}
        onChange={(e) => setText(e.target.value)} aria-label="Note" />
      <div className="decision-actions">
        {error && <span className="error">{error}</span>}
        <span className="grow" />
        <button className="primary" disabled={busy || (!choice && !text.trim())} onClick={save}>
          {busy ? "Saving…" : choice ? `Save: ${LABEL[choice]}` : "Add note"}
        </button>
      </div>
      {notes.length > 0 && (
        <ol className="history">
          {[...notes].reverse().map((n) => (
            <li key={n.id}>
              <span className="history-head"><OutcomeTag outcome={n.outcome} /><time>{dayTime(n.at)}</time></span>
              {n.note && <p>{n.note}</p>}
            </li>
          ))}
        </ol>
      )}
    </div>
  );
}
