# Zayn: owner's dashboard

What happened in Excel on every PC, for the owner only. Phone first: the home screen is one
button ("2 alerts need you" / "All clear"); everything else is behind **Menu**.

## Run on your PC

1. Start the backend with an owner password (in `backend/`, with the venv active):
   ```
   $env:OWNER_PASSWORD = "choose-a-strong-password"
   uvicorn app.main:app --host 127.0.0.1 --port 8765
   ```
2. Optional: fill it with a realistic, FICTIONAL week (second terminal, in the repo folder):
   ```
   python tools/demo_sync.py --password choose-a-strong-password
   ```
3. Start the dashboard (third terminal, in `dashboard/`):
   ```
   npm install
   npm run dev
   ```
   Open http://localhost:5173 and log in with the password. On your phone (same Wi-Fi):
   `npm run dev -- --host`, then open the address it shows (add it to DASHBOARD_ORIGINS).

## Connect a real PC

Dashboard → Menu → PCs → **Connect a PC** → branch → a one-time code. On that PC:
Excel → Zayn tab → Help → **Connect to the owner's dashboard** → type the code. From then on
the PC sends its journal every 2 minutes when online (and keeps it safely when offline).

## Build for Netlify (later)

`npm run build` makes `dist/`. Set `VITE_API_URL` to the cloud backend's address first.

## How it's built

- `src/layout/Shell.tsx`: the frame. Left menu, top bar (notifications, sign out), and a drawer behind the hamburger below 1024 px wide.
- `src/layout/nav.ts`: the menu groups. To add a page, add a file in `src/pages/`, a `<Route>` in `src/App.tsx`, and a line here.
- `src/pages/`: one file per page (Home, Alerts, Reports, ReportDetail, Workbooks, Pcs, ConnectPc, EditPc).
- Report filters are kept in the address (`/reports?level=Alert&days=7`), so any filtered view can be linked.
- `public/_redirects` lets Netlify serve the app for every address (`/reports/…` opened directly).
