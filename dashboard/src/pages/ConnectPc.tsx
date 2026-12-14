import { useState } from "react";
import { useNavigate } from "react-router";
import { api, when } from "../api";
import { PageHeader } from "../components/ui";
import { Wizard } from "../components/Wizard";
import { useAuth } from "../lib/data";

export default function ConnectPc() {
  const { guard } = useAuth();
  const navigate = useNavigate();
  const [branch, setBranch] = useState("");
  const [code, setCode] = useState<{ code: string; expires_at: string } | null>(null);
  const [error, setError] = useState("");

  const make = () => {
    setError("");
    guard(api.pairingCode(branch.trim())).then(setCode).catch(() => setError("Couldn't make a code. Try again."));
  };

  return (
    <>
      <PageHeader title="Connect a PC" sub="Two steps. The code works once." />
      <Wizard onCancel={() => navigate("/pcs")} steps={[
        {
          question: "Which branch is this PC at?",
          field: <input autoFocus placeholder="e.g. Msasa" value={branch} onChange={(e) => setBranch(e.target.value)} />,
          next: make, nextLabel: "Get a code",
        },
        {
          question: code ? "Type this code on the PC" : "Making a code…",
          field: (
            <>
              {error && <p className="error">{error}</p>}
              {code && <p className="code">{code.code}</p>}
              {code && (
                <p className="muted">
                  On the PC: Excel → <b>Zayn</b> tab → <b>Help</b> → <b>Connect to the owner's dashboard</b>.
                  The code works once, until {when(code.expires_at)}.
                </p>
              )}
            </>
          ),
          next: () => navigate("/pcs"), nextLabel: "Done", ready: !!code,
        },
      ]} />
    </>
  );
}
