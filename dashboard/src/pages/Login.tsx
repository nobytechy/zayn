import { useState } from "react";
import { api } from "../api";
import { Icon } from "../components/Icon";

export default function Login({ onDone }: { onDone: () => void }) {
  const [password, setPassword] = useState("");
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);

  const submit = async (e: React.FormEvent) => {
    e.preventDefault();
    setBusy(true);
    setError("");
    try {
      await api.login(password);
      onDone();
    } catch (err) {
      setError(err instanceof Error ? err.message : "Couldn't sign in.");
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
      <form className="login-form" onSubmit={submit}>
        <img src="/zayn.svg" alt="" className="only-small login-logo" />
        <h2>Sign in</h2>
        <p className="muted">Owner's dashboard</p>
        <label htmlFor="password">Password</label>
        <input id="password" type="password" autoFocus autoComplete="current-password" value={password}
          onChange={(e) => setPassword(e.target.value)} />
        {error && <p className="error">{error}</p>}
        <button className="primary big" disabled={busy || !password}>{busy ? "Signing in…" : "Sign in"}</button>
      </form>
    </div>
  );
}
