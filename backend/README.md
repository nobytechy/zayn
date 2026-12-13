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

The same backend receives the PCs' journals and serves the dashboard (see `dashboard/README.md`).

- `OWNER_PASSWORD`: the dashboard password (no password = no login).
- `DATABASE_URL`: default `sqlite:///./zayn.db` (a file here). PostgreSQL in the cloud.
- `DASHBOARD_ORIGINS`: addresses allowed to call the owner API (default `http://localhost:5173`).
- `ZAYN_SECRET_KEY`: signs owner sessions (development makes `.zayn_secret` automatically).

Fill it with a realistic fictional week: `python tools/demo_sync.py --password <OWNER_PASSWORD>`.
