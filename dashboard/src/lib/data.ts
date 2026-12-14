// Loading data for a page: one hook, one behaviour everywhere.
import { createContext, useCallback, useContext, useEffect, useState } from "react";
import { LoggedOut } from "../api";

/** The signed-in owner. Any call that finds the session expired signs out, wherever it happens. */
export interface Auth {
  signOut: () => void;
  guard: <T>(p: Promise<T>) => Promise<T>;
}
export const AuthContext = createContext<Auth | null>(null);

export function useAuth(): Auth {
  const auth = useContext(AuthContext);
  if (!auth) throw new Error("useAuth outside AuthContext");
  return auth;
}

/** Loads, refreshes every minute, and turns failures into one plain sentence. */
export function useData<T>(load: () => Promise<T>, deps: unknown[] = [], every = 60_000) {
  const { guard } = useAuth();
  const [data, setData] = useState<T | null>(null);
  const [error, setError] = useState("");
  const reload = useCallback(() => {
    guard(load())
      .then((d) => { setData(d); setError(""); })
      .catch((e: unknown) => {
        if (!(e instanceof LoggedOut)) setError("Can't reach Zayn's server. Check the internet, then try again.");
      });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, deps);
  useEffect(() => {
    reload();
    const timer = setInterval(reload, every);
    return () => clearInterval(timer);
  }, [reload, every]);
  return { data, error, reload };
}
