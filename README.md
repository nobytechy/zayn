# Zayn for Excel

An analyst and an auditor inside every spreadsheet.

- **Ask in plain language**: get answers, summaries and fixes, calculated by Excel itself.
- **Check my sheet**: finds broken formulas, typed-over totals and silent errors.
- **Watch the numbers**: records every change to protected cells, even offline, and
  flags suspicious edits on the owner's dashboard.

## Repository layout

| Folder | What it is | Tech |
|---|---|---|
| `desktop-addin/` | Excel add-in for desktop Excel 2013 → Microsoft 365 | C#, .NET Framework 4.8, Excel-DNA |
| `backend/` | AI brain (Gemini planner) now; sync and fraud rules next | Python, FastAPI |
| `dashboard/` | Owner dashboard | React, TypeScript, Vite (Netlify) |
| `shared/` | Contracts shared by all parts (event format, AI operations) | JSON Schema |
| `docs/` | Setup notes and architecture decisions | Markdown |
| `samples/` | `Zayn_Test_Workbook.xlsx`: one sheet per feature, planted mistakes, test checklist | Excel |
| `tools/` | `make_test_workbook.py` regenerates the test workbook | Python + openpyxl |

## Developer setup (Windows)

| Tool | Check | Install |
|---|---|---|
| .NET SDK 10 | `dotnet --list-sdks` | `winget install Microsoft.DotNet.SDK.10` |
| .NET Framework 4.8+ runtime | `(Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full").Release` ≥ 528040 | built into Windows 10/11 |
| Git / GitHub Desktop | `git --version` | `winget install GitHub.GitHubDesktop` |
| VS Code + C# Dev Kit | `code --version` | `winget install Microsoft.VisualStudioCode` |
| Python 3.12+ | `python --version` | `winget install Python.Python.3.12` |
| Node.js LTS | `node --version` | `winget install OpenJS.NodeJS.LTS` |

## Working rules

1. `main` must always build and run. Small commits, one purpose each.
2. Never commit secrets. Real values go in `.env` (ignored); `.env.example` shows the names.
3. Every significant technical choice gets a short note in `docs/decisions/`.

© Zayn. All rights reserved. Proprietary and confidential.
