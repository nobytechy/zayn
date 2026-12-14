# 0007: Owner signs in with a PIN; alerts are also emailed

Date: 2026-12-14. Status: accepted. Refines 0006 (point 5, owner password).

## Context
The owner wants a 4-digit PIN (four boxes that fill as he types), a way to change it inside the
dashboard, and each alert by email so he can read it without opening the dashboard. WhatsApp
will follow.

## Decision
1. **PIN, guarded.** 10,000 possible PINs is little, so the server locks sign-in after 5 wrong
   tries: 15 minutes, doubling each time up to a day. The PIN is stored only as a scrypt hash.
   The first PIN comes from `OWNER_PIN`; once the owner chooses one, only the stored hash counts.
2. **Changing the PIN signs out everywhere else.** Session tokens carry a version; a change bumps
   it, so a lost phone that was signed in loses access at once.
3. **Emails through an outbox.** An alert's email is written in the same database transaction as
   the alert, then sent in the background, retried with growing waits (2, 4, 8… minutes, 6 tries).
   The PC's sync never waits for the mail server. SMTP settings are environment variables; the
   address and which levels to send are the owner's choice in Settings.
4. **Everything from a PC is escaped** in emails: a PC can't put HTML or links into them.

## Consequences
- One lock for one owner: someone guessing can delay the owner (never get in). Per-user accounts
  with their own limits come with the cloud (Supabase Auth).
- Emails contain figures (e.g. salaries). Email is less private than the dashboard; the owner
  opts in. Use a sending service with TLS; the code refuses to send without STARTTLS/SSL.
- The outbox is ready for WhatsApp: a second channel, same table, same retries.
