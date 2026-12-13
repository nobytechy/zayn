# 0006: Sync to the owner's dashboard

- **Status:** Accepted
- **Date:** 2026-12-14

## Context
Reports and evidence lived only on each PC, where a determined clerk could wipe them, and the
owner had to sit at that PC to see them. The owner needs one place, on a phone, that shows what
happened on every PC, and that can't be rewritten from a PC.

## Decision
1. **Pairing with a one-time code.** The owner makes an 8-character code in the dashboard
   (valid 24 h, one use). The PC sends it with its journal key; it gets a device token, stored
   encrypted with DPAPI. The server keeps only the token's SHA-256. A clerk can't connect a
   made-up PC, and a leaked database can't be used to impersonate one.
2. **The server re-checks every signature** (same HMAC chain as ADR 0004) before keeping a line.
   Once received, a line can't be changed on the PC without an alert: a changed line, a gap,
   or a restarted chain ("epoch" = signature of entry 1) each raises one. This is the cloud
   anchor ADR 0004 promised.
3. **Offline-first, idempotent.** Every 2 minutes (and 15 s after Excel starts) a background
   thread sends what the server hasn't got, in batches of 500. Offline: it waits on disk.
   Resending is harmless. Only lines that verify are sent (torn lines from a crash never are).
4. **Every sync is a heartbeat.** The dashboard shows each PC online/offline and flags PCs quiet
   for over a day (Zayn switched off, uninstalled, or the PC unused).
5. **Owner-only dashboard**: one password (OWNER_PASSWORD) for now, a signed 12-hour session;
   proper accounts (Supabase Auth) come with the cloud deployment. CORS limited to the
   dashboard's address.
6. **One codebase, local then cloud**: SQLite on the PC while developing; DATABASE_URL points it
   at PostgreSQL (Supabase) in the cloud. The dashboard is a static React build for Netlify.
7. **Times in UTC** in the database (SQLite keeps no time zone); the browser shows local time.

## Consequences
- The journal key leaves the PC once (over HTTPS in production) so the server can verify. It's
  stored server-side; protect the database accordingly.
- Reports contain cell values (salaries): HTTPS and owner-only access are required in production.
- Not yet: several owners/companies (multi-tenant), push notifications, retention rules.
