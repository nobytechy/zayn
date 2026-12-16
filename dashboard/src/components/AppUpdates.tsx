// Upload a new add-in build. Connected PCs pick it up on their next sync and update themselves.
import { useRef, useState } from "react";
import { api, uploadRelease } from "../api";
import { Icon } from "./Icon";
import { Card, Empty, Loading, Problem } from "./ui";
import { ago } from "../api";
import { useAuth, useData } from "../lib/data";

const mb = (bytes: number) => `${(bytes / 1024 / 1024).toFixed(1)} MB`;

export function AppUpdates() {
  const { guard } = useAuth();
  const { data, error, reload } = useData(api.releases, [], 3_600_000);
  const [version, setVersion] = useState("");
  const [notes, setNotes] = useState("");
  const [file, setFile] = useState<File | null>(null);
  const [busy, setBusy] = useState(false);
  const [note, setNote] = useState<{ ok: boolean; text: string } | null>(null);
  const fileInput = useRef<HTMLInputElement>(null);

  const upload = async () => {
    if (!file) return;
    setBusy(true);
    setNote(null);
    try {
      const r = await guard(uploadRelease(file, version.trim(), notes.trim()));
      setNote({ ok: true, text: `Uploaded ${r.version}. Branch PCs will update themselves within a few minutes of their next sync.` });
      setVersion(""); setNotes(""); setFile(null);
      if (fileInput.current) fileInput.current.value = "";
      reload();
    } catch (e) {
      setNote({ ok: false, text: e instanceof Error ? e.message : "Upload failed." });
    } finally {
      setBusy(false);
    }
  };

  const remove = async (v: string) => {
    if (!window.confirm(`Remove build ${v}? PCs already on it keep running; it just can't be downloaded again.`)) return;
    await guard(api.deleteRelease(v)).catch(() => undefined);
    reload();
  };

  return (
    <Card title="App updates">
      <p className="muted">
        Build the add-in on your PC, then upload the <code>.xll</code> here. Each connected PC checks on every sync,
        downloads a newer build in the background, and swaps it in when Excel next closes — no visit, no re-setup.
      </p>
      <label className="field-label" htmlFor="ver">Version</label>
      <div className="inline-field narrow">
        <input id="ver" placeholder="e.g. 0.26.2" value={version} onChange={(e) => setVersion(e.target.value)} />
      </div>
      <label className="field-label" htmlFor="notes">What changed (optional)</label>
      <input id="notes" placeholder="e.g. faster on big sheets" value={notes} onChange={(e) => setNotes(e.target.value)} />
      <label className="field-label" htmlFor="xll">Add-in file (.xll)</label>
      <input id="xll" ref={fileInput} type="file" accept=".xll" onChange={(e) => setFile(e.target.files?.[0] ?? null)} />
      <div className="row-actions">
        <button className="primary" disabled={busy || !file || !version.trim()} onClick={upload}>
          <Icon name="arrow" size={18} /> {busy ? "Uploading…" : "Upload build"}
        </button>
      </div>
      {note && <p className={note.ok ? "ok-note" : "error"} role="status">{note.text}</p>}

      <h3 className="sub-title">Builds on the server</h3>
      {error && <Problem text={error} />}
      {!data && !error && <Loading />}
      {data?.length === 0 && <Empty text="No build uploaded yet." icon="arrow" />}
      <ul className="list">
        {data?.map((r) => (
          <li key={r.version} className="release-row">
            <span className="list-main">
              <b>{r.version} {r.is_latest && <span className="badge info">Latest</span>}</b>
              <small>{mb(r.size)} · uploaded {ago(r.uploaded_at)}{r.notes && ` · ${r.notes}`}</small>
            </span>
            <button className="ghost small" onClick={() => remove(r.version)} aria-label={`Remove ${r.version}`}><Icon name="close" size={16} /></button>
          </li>
        ))}
      </ul>
    </Card>
  );
}
