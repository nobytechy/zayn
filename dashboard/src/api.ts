// Talks to the Zayn backend. The owner's session token lives in this browser only.

const BASE = (import.meta.env.VITE_API_URL as string | undefined)?.replace(/\/$/, "") || "http://127.0.0.1:8765";
const TOKEN = "zayn.owner";

export type Level = "Alert" | "Review" | "Info" | "Open";

export interface Overview {
  headline: string; alerts: number; reviews: number; pcs: number; pcs_online: number;
  pcs_silent: Device[]; sessions_7d: number; changes_7d: number; entries_7d: number;
}
export interface Event {
  id: number; at: string; level: Level; kind: string; title: string; detail: string;
  session_id: string | null; seen: boolean; pc: string;
}
export interface Session {
  id: string; workbook: string; workbook_id: string; pc: string; branch: string; user: string;
  opened_at: string; closed_at: string | null; level: Level; findings: number; new_entries: number;
  save_status: string; recovered: boolean; report?: string; path?: string;
}
export interface Device {
  id: string; name: string; branch: string; machine: string; user: string; version: string;
  active: boolean; online: boolean; last_seen: string | null; records: number;
}
export interface Workbook {
  workbook_id: string; name: string; other_names: string[]; pcs: string[];
  sessions: number; alerts: number; reviews: number; last: string;
}

export class LoggedOut extends Error {}

export const auth = {
  get: () => localStorage.getItem(TOKEN),
  set: (t: string) => localStorage.setItem(TOKEN, t),
  clear: () => localStorage.removeItem(TOKEN),
};

async function call<T>(path: string, init: RequestInit = {}): Promise<T> {
  const response = await fetch(BASE + path, {
    ...init,
    headers: { "Content-Type": "application/json", Authorization: `Bearer ${auth.get() ?? ""}`, ...(init.headers ?? {}) },
  });
  if (response.status === 401) {
    auth.clear();
    throw new LoggedOut();
  }
  if (!response.ok) {
    const body = await response.json().catch(() => ({}));
    throw new Error(body.detail ?? `Something went wrong (${response.status}).`);
  }
  return response.json() as Promise<T>;
}

export const api = {
  login: async (password: string) => {
    const { token } = await call<{ token: string }>("/v1/owner/login", { method: "POST", body: JSON.stringify({ password }) });
    auth.set(token);
  },
  overview: () => call<Overview>("/v1/owner/overview"),
  events: (unseen = false) => call<Event[]>(`/v1/owner/events?days=90${unseen ? "&unseen=true" : ""}`),
  seen: (id: number) => call(`/v1/owner/events/${id}/seen`, { method: "POST" }),
  sessions: (f: { level?: string; device?: string; workbook_id?: string; days?: number; q?: string }) => {
    const p = new URLSearchParams();
    Object.entries(f).forEach(([k, v]) => v !== undefined && v !== "" && p.set(k, String(v)));
    return call<Session[]>(`/v1/owner/sessions?${p}`);
  },
  session: (id: string) => call<Session>(`/v1/owner/sessions/${encodeURIComponent(id)}`),
  devices: () => call<Device[]>("/v1/owner/devices"),
  changeDevice: (id: string, change: Partial<Pick<Device, "name" | "branch" | "active">>) =>
    call<Device>(`/v1/owner/devices/${id}`, { method: "PATCH", body: JSON.stringify(change) }),
  pairingCode: (branch: string) =>
    call<{ code: string; branch: string; expires_at: string }>("/v1/owner/pairing-codes", { method: "POST", body: JSON.stringify({ branch }) }),
  workbooks: () => call<Workbook[]>("/v1/owner/workbooks"),
};

// ── plain-language times ──
export function ago(iso: string | null): string {
  if (!iso) return "never";
  const minutes = Math.round((Date.now() - new Date(iso).getTime()) / 60000);
  if (minutes < 1) return "just now";
  if (minutes < 60) return `${minutes} min ago`;
  const hours = Math.round(minutes / 60);
  if (hours < 24) return `${hours} h ago`;
  const days = Math.round(hours / 24);
  return days === 1 ? "yesterday" : `${days} days ago`;
}

export const when = (iso: string) =>
  new Date(iso).toLocaleString(undefined, { weekday: "short", day: "numeric", month: "short", hour: "2-digit", minute: "2-digit" });
