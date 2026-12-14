import { useState } from "react";
import { api } from "../api";
import { Icon } from "../components/Icon";
import { PinInput } from "../components/PinInput";
import { PoweredBy } from "../components/PoweredBy";
import { useSlow, WAKING } from "../components/ui";

/** onDone(true) = signed in with the server's first PIN: time to choose their own. */
export default function Login({ onDone }: { onDone: (mustSetPin: boolean) => void }) {
  const [pin, setPin] = useState("");
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const [shake, setShake] = useState(false);
  const slow = useSlow(busy, 3000);

  const submit = async (value: string) => {
    setBusy(true);
    setError("");
    try {
      onDone(await api.login(value));
    } catch (err) {
      setError(err instanceof Error ? err.message : "Couldn't sign in.");
      setPin("");
      setShake(true);
      setTimeout(() => setShake(false), 450);
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="login">
      <aside className="login-art">
        <img src="/zayn.svg" alt="" />
        <h1>Zayn</h1>
        <p>Every change in your Excel workbooks, checked and reported to you.</p>
        <ul>
          <li><Icon name="check" size={18} /> Alerts when existing figures change</li>
          <li><Icon name="check" size={18} /> Every edit with its time</li>
          <li><Icon name="check" size={18} /> All your PCs in one place</li>
        </ul>

      </aside>
      <div className="login-side">
        <div className="login-form">
          <img src="/zayn.svg" alt="" className="only-small login-logo" />
          <h2>Enter your PIN</h2>
          <p className="muted">Owner's dashboard</p>
          <PinInput label="PIN" value={pin} onChange={setPin} onComplete={submit} autoFocus disabled={busy} error={shake} />
          <p className={`login-status ${error ? "error" : "muted"}`} role="status">
            {busy ? (slow ? WAKING : "Checking…") : error || "Signs you in at the 4th digit."}
          </p>
        </div>
        <PoweredBy />
      </div>
    </div>
  );
}
