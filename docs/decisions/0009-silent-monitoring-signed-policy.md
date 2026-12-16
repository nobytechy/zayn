# 0009: No in-app notice; disclose monitoring through a signed policy

Date: 2026-12-16. Status: accepted. Replaces 0007's staff-notice popup.

## Context
The owner wants Zayn to run quietly on branch PCs and present as a data-analyst assistant, with
no popup announcing monitoring. But monitoring with no disclosure at all can make the records
unusable in a disciplinary or legal process, defeating the point.

## Decision
- The add-in shows no monitoring popup and no "what Zayn records" item (0.26.1). Day to day it is
  just the assistant; sync and journaling stay silent as before.
- Disclosure moves to a one-time **signed policy** (docs/monitoring-policy.md / .pdf): company
  devices and business files may be monitored and audited. Staff sign on joining.
- The owner records each sign-off in the dashboard (Staff → Mark signed), kept per Windows user
  and shown on every report ("Policy signed?"). New table policy_signoffs (migration 0005).
- The old per-device StaffNotice path is retired (table kept, no destructive migration).

## Consequences
- Records stay usable because disclosure exists, in writing, signed — stronger evidence than a
  popup nobody reads.
- Owner-facing ribbon items (Connect to dashboard, Check Zayn's records, Open logs) are still
  visible to anyone who opens the Help menu; hiding them behind an owner check is a separate,
  still-open decision.
