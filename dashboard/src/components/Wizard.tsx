// One question per screen, Back / Next / Cancel only.
import { useState } from "react";
import type { ReactNode } from "react";

export interface Step { question: string; field?: ReactNode; next?: () => void; nextLabel?: string; ready?: boolean }

export function Wizard({ steps, onCancel }: { steps: Step[]; onCancel: () => void }) {
  const [i, setI] = useState(0);
  const step = steps[i];
  return (
    <section className="wizard card">
      <div className="wizard-progress" aria-hidden="true">
        {steps.map((_, k) => <span key={k} className={k <= i ? "on" : ""} />)}
      </div>
      <p className="muted small">Step {i + 1} of {steps.length}</p>
      <h2>{step.question}</h2>
      <div className="wizard-field">{step.field}</div>
      <div className="wizard-buttons">
        <button onClick={onCancel}>Cancel</button>
        <span className="grow" />
        {i > 0 && <button onClick={() => setI(i - 1)}>Back</button>}
        {step.next && (
          <button className="primary" disabled={step.ready === false}
            onClick={() => { step.next!(); if (i < steps.length - 1) setI(i + 1); }}>
            {step.nextLabel ?? "Next"}
          </button>
        )}
      </div>
    </section>
  );
}
