// Pages and who may see them. Adding a page: a file in pages/, a <Route> here, a line in layout/nav.ts.
import { useCallback, useMemo, useState } from "react";
import { Navigate, Route, Routes, useNavigate } from "react-router";
import { auth, LoggedOut } from "./api";
import Shell from "./layout/Shell";
import { AuthContext } from "./lib/data";
import Alerts from "./pages/Alerts";
import ChangePin from "./pages/ChangePin";
import ConnectPc from "./pages/ConnectPc";
import EditPc from "./pages/EditPc";
import Home from "./pages/Home";
import Login from "./pages/Login";
import NotFound from "./pages/NotFound";
import { Branches, Staff } from "./pages/People";
import Pcs from "./pages/Pcs";
import ReportDetail from "./pages/ReportDetail";
import Reports from "./pages/Reports";
import { NewRule, Rules } from "./pages/Rules";
import Settings from "./pages/Settings";
import Workbooks from "./pages/Workbooks";

export default function App() {
  const [signedIn, setSignedIn] = useState(!!auth.get());
  const navigate = useNavigate();

  const signOut = useCallback(() => { auth.clear(); setSignedIn(false); }, []);
  const guard = useCallback(<T,>(p: Promise<T>) =>
    p.catch((e: unknown) => {
      if (e instanceof LoggedOut) setSignedIn(false);
      throw e;
    }), []);
  const value = useMemo(() => ({ signOut, guard }), [signOut, guard]);

  if (!signedIn) {
    return <Login onDone={(mustSetPin) => {
      setSignedIn(true);
      if (mustSetPin) navigate("/settings/pin?first=1");   // first sign-in: choose a PIN only the owner knows
    }} />;
  }

  return (
    <AuthContext.Provider value={value}>
      <Routes>
        <Route element={<Shell />}>
          <Route index element={<Home />} />
          <Route path="alerts" element={<Alerts />} />
          <Route path="reports" element={<Reports />} />
          <Route path="reports/:id" element={<ReportDetail />} />
          <Route path="workbooks" element={<Workbooks />} />
          <Route path="staff" element={<Staff />} />
          <Route path="branches" element={<Branches />} />
          <Route path="pcs" element={<Pcs />} />
          <Route path="pcs/connect" element={<ConnectPc />} />
          <Route path="pcs/:id" element={<EditPc />} />
          <Route path="rules" element={<Rules />} />
          <Route path="rules/new" element={<NewRule />} />
          <Route path="settings" element={<Settings />} />
          <Route path="settings/pin" element={<ChangePin />} />
          <Route path="login" element={<Navigate to="/" replace />} />
          <Route path="*" element={<NotFound />} />
        </Route>
      </Routes>
    </AuthContext.Provider>
  );
}
