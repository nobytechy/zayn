// Wizard: current PIN → new PIN → the new PIN again. Each step moves on by itself at the 4th digit.
import { useState } from "react";
import { useNavigate, useSearchParams } from "react-router";
import { api } from "../api";
import { Icon } from "../components/Icon";
import { PinInput } from "../components/PinInput";
import { PageHeader } from "../components/ui";
import { useAuth } from "../lib/data";

const QUESTIONS = ["Type your current PIN", "Choose a new PIN", "Type the new PIN again"];

export default function ChangePin() {
  const { guard } = useAuth();
  const navigate = useNavigate();
  const first = useSearchParams()[0].get("first") === "1";
  const [step, setStep] = useState(0);
  const [pins, setPins] = useState(["", "", ""]);
  const [error, setError] = useState("");
  const [shake, setShake] = useState(false);
  const [busy, setBusy] = useState(false);
  const [done, setDone] = useState(false);

  const setPin = (i: number, v: string) => setPins((p) => p.map((x, k) => (k === i ? v : x)));
  const wrong = (message: string, backTo: number, clear: number[]) => {
    setError(message);
    setPins((p) => p.map((x, k) => (clear.includes(k) ? "" : x)));
    setStep(backTo);
    setShake(true);
    setTimeout(() => setShake(false), 450);
  };

  const complete = async (i: number, value: string) => {
    setError("");
    if (i < 2) { setStep(i + 1); return; }
    if (value !== pins[1]) { wrong("The two new PINs don't match. Choose it again.", 1, [1, 2]); return; }
    setBusy(true);
    try {
      await guard(api.changePin(pins[0], value));
      setDone(true);
    } catch (e) {
      const message = e instanceof Error ? e.message : "Couldn't change the PIN.";
      if (message.includes("current")) wrong(message, 0, [0, 1, 2]);
      else wrong(message, 1, [1, 2]);
    } finally {
      setBusy(false);
    }
  };

  if (done) {
    return (
      <section className="wizard card">
        <div className="done-icon"><Icon name="check" size={30} /></div>
        <h2>Your PIN is changed</h2>
        <p className="muted">Use it next time you sign in. Any other phone or computer signed in to the dashboard has been signed out.</p>
        <div className="wizard-buttons"><span className="grow" /><button className="primary" onClick={() => navigate("/")}>Done</button></div>
      </section>
    );
  }

  return (
    <>
      <PageHeader title={first ? "Choose your own PIN" : "Change PIN"}
        sub={first ? "You signed in with the first PIN from the server. Choose one only you know." : "Changing it signs out every other browser."} />
      <section className="wizard card">
        <div className="wizard-progress" aria-hidden="true">{QUESTIONS.map((_, k) => <span key={k} className={k <= step ? "on" : ""} />)}</div>
        <p className="muted small">Step {step + 1} of 3</p>
        <h2>{QUESTIONS[step]}</h2>
        <div className="wizard-field">
          <PinInput key={step} label={QUESTIONS[step]} value={pins[step]} onChange={(v) => setPin(step, v)}
            onComplete={(v) => complete(step, v)} autoFocus disabled={busy} error={shake} />
          <p className={`pin-help ${error ? "error" : "muted"}`} role="status">
            {busy ? "Saving…" : error || (step === 1 ? "Avoid 1234, 0000 or a birthday." : " ")}
          </p>
        </div>
        <div className="wizard-buttons">
          <button onClick={() => navigate(-1)}>Cancel</button>
          <span className="grow" />
          {step > 0 && <button onClick={() => { setError(""); setStep(step - 1); }}>Back</button>}
        </div>
      </section>
    </>
  );
}
