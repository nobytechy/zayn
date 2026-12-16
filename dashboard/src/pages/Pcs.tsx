import { Link, useNavigate } from "react-router";
import { ago, api } from "../api";
import { Icon } from "../components/Icon";
import type { Device } from "../api";
import { Card, Empty, Loading, PageHeader, Problem } from "../components/ui";
import { useData } from "../lib/data";

function PcHealth({ d }: { d: Device }) {
  if (!d.active) return <span className="muted">—</span>;
  const quiet = !d.online && (!d.last_seen || Date.now() - new Date(d.last_seen).getTime() > 86_400_000);
  if (d.health_ok === false) return <span className="health bad" title={d.last_error}><Icon name="alert" size={14} /> Problem</span>;
  if (quiet) return <span className="health warn" title="No report for over a day"><Icon name="clock" size={14} /> Quiet</span>;
  if (d.health_ok === null) return <span className="muted">—</span>;
  return <span className="health ok"><Icon name="check" size={14} /> OK</span>;
}

export default function Pcs() {
  const { data, error } = useData(api.devices);
  const navigate = useNavigate();
  const online = (data ?? []).filter((d) => d.active && d.online).length;

  return (
    <>
      <PageHeader title="PCs" sub={data ? `${online} of ${data.filter((d) => d.active).length} online now` : "The computers that send Zayn's records."}
        actions={<Link className="button primary" to="/pcs/connect"><Icon name="plus" size={18} /> Connect a PC</Link>} />
      <Card>
        {error && <Problem text={error} />}
        {!data && !error && <Loading />}
        {data?.length === 0 && <Empty text="No PCs connected yet. Connect the first one." icon="pc" />}
        {data && data.length > 0 && (
          <div className="table-wrap">
            <table className="table">
              <thead><tr><th>Status</th><th>Health</th><th>PC</th><th>Branch</th><th>Windows user</th><th>Last seen</th><th>Zayn</th><th>Records</th><th /></tr></thead>
              <tbody>
                {data.map((d) => (
                  <tr key={d.id} className={d.active ? "" : "dim"} onClick={() => navigate(`/pcs/${d.id}`)} tabIndex={0}
                    onKeyDown={(e) => e.key === "Enter" && navigate(`/pcs/${d.id}`)}>
                    <td data-label="Status">
                      <span className="status-text"><span className={`dot ${d.active && d.online ? "on" : ""}`} />
                        {!d.active ? "Switched off" : d.online ? "Online" : "Offline"}</span>
                    </td>
                    <td data-label="Health"><PcHealth d={d} /></td>
                    <td data-label="PC"><span><b>{d.name}</b>{d.machine !== d.name && <small className="muted"> · {d.machine}</small>}</span></td>
                    <td data-label="Branch">{d.branch || "—"}</td>
                    <td data-label="Windows user">{d.user}</td>
                    <td data-label="Last seen">{ago(d.last_seen)}</td>
                    <td data-label="Zayn">
                      {d.version || "—"}
                      {d.updating_to
                        ? <span className="upd pending" title={`Update to ${d.updating_to} waiting for Excel to close`}>updating…</span>
                        : d.behind && <span className="upd behind" title={`Latest is ${d.latest_version}`}>update {d.latest_version}</span>}
                    </td>
                    <td data-label="Records">{d.records.toLocaleString()}</td>
                    <td className="go"><Link to={`/pcs/${d.id}`} aria-label={`Edit ${d.name}`}><Icon name="edit" size={16} /></Link></td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </Card>
    </>
  );
}
