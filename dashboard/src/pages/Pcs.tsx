import { Link, useNavigate } from "react-router";
import { ago, api, dayTime } from "../api";
import { Icon } from "../components/Icon";
import { Card, Empty, Loading, PageHeader, Problem } from "../components/ui";
import { useData } from "../lib/data";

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
              <thead><tr><th>Status</th><th>PC</th><th>Branch</th><th>Windows user</th><th>Last seen</th><th>Staff told</th><th>Zayn</th><th>Records</th><th /></tr></thead>
              <tbody>
                {data.map((d) => (
                  <tr key={d.id} className={d.active ? "" : "dim"} onClick={() => navigate(`/pcs/${d.id}`)} tabIndex={0}
                    onKeyDown={(e) => e.key === "Enter" && navigate(`/pcs/${d.id}`)}>
                    <td data-label="Status">
                      <span className="status-text"><span className={`dot ${d.active && d.online ? "on" : ""}`} />
                        {!d.active ? "Switched off" : d.online ? "Online" : "Offline"}</span>
                    </td>
                    <td data-label="PC"><span><b>{d.name}</b>{d.machine !== d.name && <small className="muted"> · {d.machine}</small>}</span></td>
                    <td data-label="Branch">{d.branch || "—"}</td>
                    <td data-label="Windows user">{d.user}</td>
                    <td data-label="Last seen">{ago(d.last_seen)}</td>
                    <td data-label="Staff told" title={d.staff_told.map((t) => `${t.user}: ${dayTime(t.at)}`).join("\n")}>
                      {d.staff_told.length
                        ? <span className="told"><Icon name="check" size={14} /> {d.staff_told.map((t) => t.user).join(", ")}</span>
                        : <span className="not-told">Not yet</span>}
                    </td>
                    <td data-label="Zayn">{d.version}</td>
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
