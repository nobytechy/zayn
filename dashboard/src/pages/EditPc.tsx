import { useState } from "react";
import { useNavigate, useParams } from "react-router";
import { api } from "../api";
import type { Device } from "../api";
import { Loading, PageHeader, Problem } from "../components/ui";
import { Wizard } from "../components/Wizard";
import { useAuth, useData } from "../lib/data";

export default function EditPc() {
  const { id } = useParams();
  const { data, error } = useData(api.devices, [], 3_600_000);   // no refresh while typing
  if (error) return <Problem text={error} />;
  if (!data) return <Loading />;
  const device = data.find((d) => d.id === id);
  if (!device) return <Problem text="This PC isn't connected any more." />;
  return <Edit device={device} />;
}

function Edit({ device }: { device: Device }) {
  const { guard } = useAuth();
  const navigate = useNavigate();
  const [name, setName] = useState(device.name);
  const [branch, setBranch] = useState(device.branch);
  const save = (change: Partial<Device>) =>
    guard(api.changeDevice(device.id, change)).then(() => navigate("/pcs")).catch(() => undefined);

  return (
    <>
      <PageHeader title={device.name} sub={`${device.user} · Zayn ${device.version}`} />
      <Wizard onCancel={() => navigate("/pcs")} steps={[
        { question: "What should this PC be called?", field: <input autoFocus value={name} onChange={(e) => setName(e.target.value)} />,
          ready: name.trim().length > 0, next: () => undefined },
        { question: "Which branch is it at?", field: <input autoFocus value={branch} onChange={(e) => setBranch(e.target.value)} />, next: () => undefined },
        {
          question: device.active ? "Save, or switch this PC off?" : "Save, or switch this PC back on?",
          field: (
            <>
              <p className="muted">A switched-off PC can't send anything until you switch it back on.</p>
              <button className={device.active ? "danger" : ""} onClick={() => save({ name: name.trim(), branch: branch.trim(), active: !device.active })}>
                {device.active ? "Switch off" : "Switch on"}
              </button>
            </>
          ),
          next: () => save({ name: name.trim(), branch: branch.trim() }), nextLabel: "Save",
        },
      ]} />
    </>
  );
}
