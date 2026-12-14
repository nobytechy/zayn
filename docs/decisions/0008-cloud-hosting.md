# 0008: Cloud hosting on Supabase, Render and Netlify

Date: 2026-12-14. Status: accepted.

## Context
The owner must see the dashboard from his phone anywhere, and the PCs must sync over the internet.
We start on free plans with fictional data, and must be able to grow without rewriting.

## Decision
- **Supabase PostgreSQL**, through the **Session pooler** (IPv4; Render can't reach Supabase's
  IPv6-only direct connection). SQLAlchemy + psycopg 3; the same code runs on SQLite locally, and
  the whole test suite runs on both (`ZAYN_TEST_DATABASE_URL`).
- **Render** web service from `render.yaml` (Frankfurt, near Supabase's Frankfurt region).
  Small connection pool, pre-ping and recycle: idle connections across the internet get dropped.
- **Netlify** for the dashboard from `netlify.toml`, with strict security headers (CSP, no framing).
- The server **refuses to start** on a cloud database without `ZAYN_SECRET_KEY` (a lost key file
  would sign the owner out at every restart; Render's disk isn't kept).
- All times leave the server in UTC, whatever zone the database session uses.
- On the internet, `/v1/brain` serves **connected PCs only** (it spends the Gemini quota).
- The add-in sends records **only over https** (or to its own PC in development).

## Consequences
- Free Render sleeps after 15 idle minutes (about 1 minute to wake). The dashboard shows a "waking up"
  message; the add-in waits 90 s when connecting a PC, and a sync that times out retries 2 minutes later.
- Tables are created on start (`create_all`). Before the first schema change on live data, add
  Alembic migrations.
- Real data needs paid plans (no sleep; Supabase daily backups) and a decision on data location.
