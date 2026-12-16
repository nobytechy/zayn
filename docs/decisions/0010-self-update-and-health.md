# 0010: Self-update and PC health

Date: 2026-12-16. Status: accepted.

## Context
Rolling out to 40+ branches, a release can't mean visiting every PC, and the owner must know when
Zayn stops working on a PC (switched off, crashed, Excel disabled it) — the moment records stop.

## Decision
- **Self-update.** The owner uploads a new packed .xll in the dashboard (Settings → App updates);
  bytes are kept in the database (survives free-host restarts). Each PC learns the latest version
  from its normal sync answer, downloads a newer build in the background, checks its SHA-256, and
  swaps it in when Excel next closes (a small helper waits for the file to unlock, keeps a .bak).
  Setup stays one-time per PC; only the program file changes.
- **No certificate yet (cost).** The add-in downloads the file itself, so Windows doesn't tag it
  "from the internet" (what Excel 2024 blocks); it also strips that tag if present. The SHA-256
  from the owner's own https server guards against a corrupt or partial download. Code signing is
  a later hardening step, not a blocker.
- **Health.** Each sync carries a small self-report (records running, last error, update pending).
  The dashboard flags PCs that are faulty, quiet for over a day, or mid-update, and shows which are
  behind the latest version.

## Consequences
- Without signing, integrity rests on https + the server's SHA-256, not a signature. Good enough
  for the owner's own fleet now; sign before selling to third parties.
- The .xll lives in the database (a few MB per build; only the newest few are kept).
- A behind/quiet/faulty PC is visible at a glance, which is the main defense against someone
  quietly turning Zayn off.
