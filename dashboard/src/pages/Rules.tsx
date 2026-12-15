// The owner's rules: a list with on/off switches, and a wizard to add one (one question per screen).
import { useState } from "react";
import { useNavigate } from "react-router";
import { api } from "../api";
import type { RuleIn, RuleKind } from "../api";
import { Icon } from "../components/Icon";
import { Card, Empty, Loading, PageHeader, Problem } from "../components/ui";
import { useAuth, useData } from "../lib/data";

export function Rules() {
  const { guard } = useAuth();
  const navigate = useNavigate();
  const { data, error, reload } = useData(api.rules);

  const flip = async (id: number, active: boolean) => { await guard(api.switchRule(id, active)).catch(() => undefined); reload(); };
  const remove = async (id: number) => {
    if (!window.confirm("Delete this rule? Reports already checked keep what it found.")) return;
    await guard(api.deleteRule(id)).catch(() => undefined);
    reload();
  };

  return (
    <>
      <PageHeader title="Rules" sub="Your own checks, on top of Zayn's. Every workbook report is checked against them when it arrives."
        actions={<button className="primary" onClick={() => navigate("/rules/new")}><Icon name="plus" size={18} /> Add a rule</button>} />
      <Card>
        {error && <Problem text={error} />}
        {!data && !error && <Loading />}
        {data?.length === 0 && <Empty text="No rules yet. Add one, e.g. any change to Gross is an alert." icon="spark" />}
        <ul className="rules">
          {data?.map((r) => (
            <li key={r.id} className={r.active ? "" : "off"}>
              <label className="switch compact">
                <input type="checkbox" checked={r.active} onChange={(e) => flip(r.id, e.target.checked)} aria-label={`Rule on: ${r.text}`} />
                <span className="switch-track" aria-hidden="true" />
              </label>
              <span className="rule-text"><b>{r.text}</b><small>Makes it {r.level === "Alert" ? "an alert" : "a review"}</small></span>
              <button className="ghost small" onClick={() => remove(r.id)} aria-label={`Delete rule: ${r.text}`}><Icon name="close" size={16} /></button>
            </li>
          ))}
        </ul>
      </Card>
    </>
  );
}

const KINDS: { kind: RuleKind; title: string; example: string }[] = [
  { kind: "column", title: "Any change in a column", example: "e.g. any change to Gross or Price" },
  { kind: "percent", title: "A big change in a number", example: "e.g. a price changed by more than 10%" },
  { kind: "hours", title: "Edits outside working hours", example: "e.g. after 22:00, or on Sunday" },
];
const DAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"];

export function NewRule() {
  const { guard } = useAuth();
  const navigate = useNavigate();
  const [step, setStep] = useState(0);
  const [rule, setRule] = useState<RuleIn>({ kind: "column", column: "", workbook: "", percent: 10, from_hour: 7, to_hour: 22, days_off: [], level: "Alert" });
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const set = (change: Partial<RuleIn>) => setRule((r) => ({ ...r, ...change }));

  const save = async () => {
    setBusy(true);
    setError("");
    try {
      await guard(api.addRule(rule));
      navigate("/rules");
    } catch (e) {
      setError(e instanceof Error ? e.message : "Couldn't save the rule.");
    } finally {
      setBusy(false);
    }
  };

  const steps = [
    {
      question: "What should Zayn watch for?",
      ready: true,
      field: (
        <div className="kind-choices">
          {KINDS.map((k) => (
            <button key={k.kind} className={`choice ${rule.kind === k.kind ? "on" : ""}`} onClick={() => { set({ kind: k.kind }); setStep(1); }}>
              <b>{k.title}</b><small>{k.example}</small>
            </button>
          ))}
        </div>
      ),
    },
    rule.kind === "column" ? {
      question: "Which column?",
      ready: rule.column.trim().length > 0,
      field: <>
        <input autoFocus placeholder="e.g. Gross" value={rule.column} onChange={(e) => set({ column: e.target.value })} />
        <p className="muted small">The heading as it is in the workbook. Capitals don't matter.</p>
      </>,
    } : rule.kind === "percent" ? {
      question: "Bigger than what change?",
      ready: rule.percent > 0,
      field: <>
        <div className="inline-field narrow">
          <input type="number" inputMode="numeric" min={1} max={1000} value={rule.percent} onChange={(e) => set({ percent: Number(e.target.value) })} />
          <span className="unit">%</span>
        </div>
        <label className="field-label" htmlFor="col">Only in this column (optional)</label>
        <input id="col" placeholder="Any column" value={rule.column} onChange={(e) => set({ column: e.target.value })} />
      </>,
    } : {
      question: "What are the working hours?",
      ready: rule.from_hour < rule.to_hour,
      field: <>
        <div className="hours">
          <label>From <select value={rule.from_hour} onChange={(e) => set({ from_hour: Number(e.target.value) })}>
            {Array.from({ length: 24 }, (_, h) => <option key={h} value={h}>{String(h).padStart(2, "0")}:00</option>)}</select></label>
          <label>to <select value={rule.to_hour} onChange={(e) => set({ to_hour: Number(e.target.value) })}>
            {Array.from({ length: 24 }, (_, h) => h + 1).map((h) => <option key={h} value={h}>{String(h % 24).padStart(2, "0")}:00</option>)}</select></label>
        </div>
        <p className="field-label">Days off (any edit counts)</p>
        <div className="chips">
          {DAYS.map((d, i) => (
            <button key={d} className={`chip ${rule.days_off.includes(i) ? "on" : ""}`}
              onClick={() => set({ days_off: rule.days_off.includes(i) ? rule.days_off.filter((x) => x !== i) : [...rule.days_off, i] })}>{d}</button>
          ))}
        </div>
      </>,
    },
    {
      question: "Which workbooks?",
      ready: true,
      field: <>
        <input autoFocus placeholder="All workbooks" value={rule.workbook} onChange={(e) => set({ workbook: e.target.value })} />
        <p className="muted small">Leave empty for every workbook, or type part of a name, e.g. Salaries.</p>
      </>,
    },
    {
      question: "When it happens, make it…",
      ready: true,
      field: <div className="kind-choices two">
        <button className={`choice ${rule.level === "Alert" ? "on" : ""}`} onClick={() => set({ level: "Alert" })}>
          <b>An alert</b><small>Look at it now. Emailed if alert emails are on.</small></button>
        <button className={`choice ${rule.level === "Review" ? "on" : ""}`} onClick={() => set({ level: "Review" })}>
          <b>A review</b><small>Worth a look, not urgent.</small></button>
      </div>,
    },
  ];
  const current = steps[step];
  const last = step === steps.length - 1;

  return (
    <>
      <PageHeader title="Add a rule" />
      <section className="wizard card">
        <div className="wizard-progress" aria-hidden="true">{steps.map((_, k) => <span key={k} className={k <= step ? "on" : ""} />)}</div>
        <p className="muted small">Step {step + 1} of {steps.length}</p>
        <h2>{current.question}</h2>
        <div className="wizard-field">{current.field}</div>
        {error && <p className="error">{error}</p>}
        <div className="wizard-buttons">
          <button onClick={() => navigate("/rules")}>Cancel</button>
          <span className="grow" />
          {step > 0 && <button onClick={() => setStep(step - 1)}>Back</button>}
          {step > 0 && (
            <button className="primary" disabled={!current.ready || busy} onClick={() => (last ? save() : setStep(step + 1))}>
              {last ? (busy ? "Saving…" : "Save rule") : "Next"}
            </button>
          )}
        </div>
      </section>
    </>
  );
}
