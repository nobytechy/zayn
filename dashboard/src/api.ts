// Talks to the Zayn backend. The owner's session token lives in this browser only.

const BASE = (import.meta.env.VITE_API_URL as string | undefined)?.replace(/\/$/, "") || "http://127.0.0.1:8765";
const TOKEN = "zayn.owner";

export type Level = "Alert" | "Review" | "Info" | "Open";

export interface Overview {
  headline: string; alerts: number; reviews: number; pcs: number; pcs_online: number;
  pcs_silent: Device[]; sessions_7d: number; changes_7d: number; entries_7d: number;
}
export type Outcome = "explained" | "checking" | "fixed" | "note";
export interface Note { id: number; at: string; outcome: Outcome; note: string }
export interface Event {
  id: number; at: string; level: Level; kind: string; title: string; detail: string;
  session_id: string | null; seen: boolean; pc: string; notes: Note[]; outcome: Outcome | null;
}
export interface SessionAlert { id: number; level: Level; title: string; seen: boolean; notes: Note[]; outcome: Outcome | null }
export interface Session {
  id: string; workbook: string; workbook_id: string; pc: string; branch: string; user: string;
  opened_at: string; closed_at: string | null; level: Level; findings: number; new_entries: number;
  save_status: string; recovered: boolean; report?: string; path?: string;
}
export interface Finding {
  text: string; high: boolean; what: string | null; before: string | null; after: string | null;
  change: number | null; outside: boolean; via_zayn: boolean; kind: "changed" | "deleted" | "formula-replaced" | "note";
}
export interface TimelineItem {
  at: string; type: "edit" | "finding" | "session-start" | "session-end"; kind?: string; sheet?: string; cell?: string;
  what?: string; before?: string; after?: string; formula?: boolean; via_zayn?: boolean;
}
export interface ReportDetail extends Session {
  report: string; path: string; machine: string; items: Finding[]; items_more: number; notes: string[];
  timeline: TimelineItem[]; timeline_more: boolean; policy_signed: string | null;
  alerts: SessionAlert[]; rule_hits: RuleHit[];
}
export interface Device {
  id: string; name: string; branch: string; machine: string; user: string; version: string;
  active: boolean; online: boolean; last_seen: string | null; records: number;
  health_ok: boolean | null; last_error: string; behind: boolean; latest_version: string;
  updating_to: string | null; attention: boolean;
}
export interface Workbook {
  workbook_id: string; name: string; other_names: string[]; pcs: string[];
  sessions: number; alerts: number; reviews: number; last: string;
}

export interface Settings {
  email: string; email_alerts: boolean; email_reviews: boolean; mail_ready: boolean; pin_set: boolean;
  daily_summary: boolean; daily_hour: number;
}
export interface OutboxItem { id: number; at: string; to: string; subject: string; status: "pending" | "sent" | "failed"; attempts: number; error: string }

export type RuleKind = "column" | "percent" | "hours";
export interface Rule {
  id: number; kind: RuleKind; column: string; workbook: string; percent: number; from_hour: number; to_hour: number;
  days_off: number[]; level: "Alert" | "Review"; active: boolean; text: string;
}
export type RuleIn = Omit<Rule, "id" | "active" | "text">;
export interface RuleHit { rule_id: number; rule: string; level: Level; count: number; examples: string[] }

interface Tally {
  sessions: number; workbooks: number; changes: number; entries: number; alerts: number; reviews: number;
  edits: number; after_hours: number; pcs: string[]; last: string | null;
}
export interface StaffRow extends Tally { user: string; signed: boolean; signed_at: string | null }
export interface BranchRow extends Tally { branch: string; staff: number }
export interface Hours { from: number; to: number; days_off: number[] }

export interface Release { version: string; sha256: string; size: number; notes: string; uploaded_at: string; is_latest: boolean }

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
  if (response.status === 401 && !path.endsWith("/login")) {
    auth.clear();
    throw new LoggedOut();
  }
  if (!response.ok) {
    const body = await response.json().catch(() => ({}));
    // FastAPI: a sentence for our own errors, a list for invalid input ("Value error, Which column?").
    const detail = Array.isArray(body.detail) ? String(body.detail[0]?.msg ?? "").replace(/^Value error, /, "") : body.detail;
    throw new Error(detail || `Something went wrong (${response.status}).`);
  }
  return response.json() as Promise<T>;
}

/** Downloads a file the server makes (Excel, PDF). Signed in, so a plain link can't do it. */
export async function download(path: string, fallbackName: string): Promise<void> {
  const response = await fetch(`${BASE}${path}`, { headers: { Authorization: `Bearer ${auth.get() ?? ""}` } });
  if (response.status === 401) {
    auth.clear();
    throw new LoggedOut();
  }
  if (!response.ok) throw new Error(`Couldn't make the file (${response.status}).`);
  const name = /filename="([^"]+)"/.exec(response.headers.get("Content-Disposition") ?? "")?.[1] ?? fallbackName;
  const url = URL.createObjectURL(await response.blob());
  const a = document.createElement("a");
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10_000);
}

/** Uploads a new add-in build (multipart). Signed in; the browser sets the form boundary itself. */
export async function uploadRelease(file: File, version: string, notes: string): Promise<Release> {
  const form = new FormData();
  form.append("version", version);
  form.append("notes", notes);
  form.append("file", file);
  const response = await fetch(`${BASE}/v1/owner/release`, {
    method: "POST", headers: { Authorization: `Bearer ${auth.get() ?? ""}` }, body: form,
  });
  if (response.status === 401) { auth.clear(); throw new LoggedOut(); }
  const body = await response.json().catch(() => ({}));
  if (!response.ok) throw new Error(body.detail ?? `Upload failed (${response.status}).`);
  return body as Release;
}

export const api = {
  /** Signs in; true when the owner still uses the first PIN from the server and should choose their own. */
  login: async (pin: string) => {
    const { token, must_set_pin } = await call<{ token: string; must_set_pin: boolean }>("/v1/owner/login", { method: "POST", body: JSON.stringify({ pin }) });
    auth.set(token);
    return must_set_pin;
  },
  changePin: async (current: string, pin: string) => {
    const { token } = await call<{ token: string }>("/v1/owner/pin", { method: "POST", body: JSON.stringify({ current, new: pin }) });
    auth.set(token);   // this browser stays signed in; every other one is signed out
  },
  settings: () => call<Settings>("/v1/owner/settings"),
  changeSettings: (change: Partial<Pick<Settings, "email" | "email_alerts" | "email_reviews" | "daily_summary" | "daily_hour">>) =>
    call<Settings>("/v1/owner/settings", { method: "PATCH", body: JSON.stringify(change) }),
  testSummary: () => call<{ ok: boolean; to: string }>("/v1/owner/settings/test-summary", { method: "POST" }),
  testEmail: () => call<{ ok: boolean; to: string }>("/v1/owner/settings/test-email", { method: "POST" }),
  outbox: () => call<OutboxItem[]>("/v1/owner/outbox"),
  releases: () => call<Release[]>("/v1/owner/releases"),
  deleteRelease: (version: string) => call(`/v1/owner/release/${encodeURIComponent(version)}`, { method: "DELETE" }),
  rules: () => call<Rule[]>("/v1/owner/rules"),
  staff: (days: number) => call<{ hours: Hours; staff: StaffRow[] }>(`/v1/owner/staff?days=${days}`),
  signoff: (user: string, signed: boolean) => call(`/v1/owner/staff/${encodeURIComponent(user)}/signoff`, { method: "POST", body: JSON.stringify({ signed }) }),
  branches: (days: number) => call<{ hours: Hours; branches: BranchRow[] }>(`/v1/owner/branches?days=${days}`),
  addRule: (rule: RuleIn) => call<Rule>("/v1/owner/rules", { method: "POST", body: JSON.stringify(rule) }),
  switchRule: (id: number, active: boolean) => call<Rule>(`/v1/owner/rules/${id}`, { method: "PATCH", body: JSON.stringify({ active }) }),
  deleteRule: (id: number) => call(`/v1/owner/rules/${id}`, { method: "DELETE" }),
  overview: () => call<Overview>("/v1/owner/overview"),
  events: (unseen = false) => call<Event[]>(`/v1/owner/events?days=90${unseen ? "&unseen=true" : ""}`),
  seen: (id: number) => call(`/v1/owner/events/${id}/seen`, { method: "POST" }),
  addNote: (id: number, outcome: Outcome, note: string) =>
    call<{ notes: Note[]; outcome: Outcome | null }>(`/v1/owner/events/${id}/notes`, { method: "POST", body: JSON.stringify({ outcome, note }) }),
  sessions: (f: { level?: string; device?: string; workbook_id?: string; days?: number; q?: string; user?: string; branch?: string }) => {
    const p = new URLSearchParams();
    Object.entries(f).forEach(([k, v]) => v !== undefined && v !== "" && p.set(k, String(v)));
    return call<Session[]>(`/v1/owner/sessions?${p}`);
  },
  seenAll: () => call("/v1/owner/events/seen", { method: "POST" }),
  session: (id: string) => call<ReportDetail>(`/v1/owner/sessions/${encodeURIComponent(id)}`),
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

// Day-month and 24-hour times, as in Zayn's reports in Excel ("Mon 14 Dec, 07:40").
const LOCALE = "en-GB";

export const when = (iso: string) =>
  new Date(iso).toLocaleString(LOCALE, { weekday: "short", day: "numeric", month: "short", hour: "2-digit", minute: "2-digit" });

/** "Mon 14 Dec, 07:40" */
export const dayTime = (iso: string) => when(iso);

/** "Monday 14 December 2026" */
export const longDate = (d: Date) => d.toLocaleDateString(LOCALE, { weekday: "long", day: "numeric", month: "long", year: "numeric" });

/** "07:40:12": edits within a session are minutes apart, so seconds help. */
export const clock = (iso: string) =>
  new Date(iso).toLocaleTimeString(LOCALE, { hour: "2-digit", minute: "2-digit", second: "2-digit" });

/** "3 min", "1 h 20 min" */
export function duration(from: string, to: string | null): string {
  const minutes = Math.max(0, Math.round(((to ? new Date(to) : new Date()).getTime() - new Date(from).getTime()) / 60000));
  if (minutes < 1) return "under a minute";
  if (minutes < 60) return `${minutes} min`;
  const h = Math.floor(minutes / 60), m = minutes % 60;
  return m ? `${h} h ${m} min` : `${h} h`;
}

export const plural = (n: number, word: string, many = word + "s") => `${n} ${n === 1 ? word : many}`;
