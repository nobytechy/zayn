# Zayn backend (AI brain)

Holds the Gemini key so the Excel add-in never has to. The add-in sends a **sheet profile**
(column names and meanings, category values, 5 sample rows, recent chat); Gemini returns a
**plan**; the add-in computes every number itself.

## Run it on your PC (development)

```powershell
cd C:\dev\zayn\backend
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
uvicorn app.main:app --host 127.0.0.1 --port 8765
```

Leave that window open while you use Zayn. Check it: open http://127.0.0.1:8765/health,
which shows `"brain": "GeminiPlanner"` when your key was found.

Next time, only the last line is needed (after `cd backend` and `.venv\Scripts\activate`).

## Settings (environment variables, never in code)

| Variable | Meaning |
|---|---|
| `GEMINI_API_KEY` | Your key. Set once: `setx GEMINI_API_KEY "..."`, then open a new terminal |
| `GEMINI_MODEL` | Optional; defaults to a fast Flash-Lite model (planning is routing/extraction work) |
| `GEMINI_FALLBACK_MODELS` | Optional; comma-separated models tried when the main one is busy (503), rate-limited (429) or slow. Default: two Flash models. A busy (503), rate-limited (429) or slow model is skipped for 5 minutes |
| `GEMINI_THINKING` | Optional; `low` (default, fast), `medium`, `high`. Flash-Lite models also accept `minimal` |
| `ZAYN_FAKE_BRAIN=1` | Use a fake planner (no key, no internet) for testing |

⚠ The free Gemini tier may use requests to improve Google's products: test with the
fictional data in `samples/` only, never real client data.

## Tests

```powershell
pip install anyio
python -m pytest -q
```

## Sync and the owner's dashboard

Putting it online (Supabase + Render + Netlify): see `docs/deploy.md`.
Staff monitoring is disclosed through a signed policy, not an in-app popup: see `docs/monitoring-policy.md`.
Self-update and PC health: the owner uploads new builds in the dashboard (Settings -> App updates); PCs update themselves. See decision 0010.

The same backend receives the PCs' journals and serves the dashboard (see `dashboard/README.md`).

- `OWNER_PIN`: the first 4-digit dashboard PIN. The owner chooses their own inside the dashboard;
  from then on only that one works (stored as a scrypt hash). `OWNER_PASSWORD` still works the same way.
- Alert emails (optional): `SMTP_HOST`, `SMTP_PORT` (587 STARTTLS / 465 SSL), `SMTP_USER`, `SMTP_PASSWORD`,
  `SMTP_FROM`, `DASHBOARD_URL` (where "Open the full report" links), `OWNER_TIMEZONE` (default Africa/Harare).
  The owner's address and choices are in the dashboard → Settings. For testing, a Gmail account with an
  App Password works (`smtp.gmail.com`, port 587); for real use, a sending service (Brevo, Resend, …).
- `DATABASE_URL`: default `sqlite:///./zayn.db` (a file here). PostgreSQL in the cloud.
- `DASHBOARD_ORIGINS`: addresses allowed to call the owner API (default `http://localhost:5173`).
- `ZAYN_SECRET_KEY`: signs owner sessions (development makes `.zayn_secret` automatically).

Fill it with a realistic fictional week: `python tools/demo_sync.py --password <OWNER_PIN>`.
