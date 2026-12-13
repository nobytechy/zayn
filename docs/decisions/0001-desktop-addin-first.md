# 0001: Build the desktop (Excel-DNA) add-in first

- **Status:** Accepted
- **Date:** 2026-12-13

## Context
Target clients are SMEs that often run Excel 2013, 2016 or 2019 on Windows, sometimes
offline. Office.js (web) add-ins need Excel 2016+ for any Excel-specific API, and older
perpetual versions run them in an Internet Explorer 11 engine. Fraud monitoring needs to
see every workbook, start with Excel, and keep working without internet.

## Decision
Build the first client as a COM add-in using Excel-DNA, targeting .NET Framework 4.8
(runs on Windows 7 SP1 → 11 and Excel 2013 → Microsoft 365, 32- and 64-bit).
An Office.js add-in for Excel on the web/Mac comes later and shares the same backend.

## Consequences
- ✅ Works on the Excel versions clients actually have, fully offline, loads at startup.
- ✅ Strongest monitoring: application-level events for every workbook.
- ❌ Windows only. We distribute our own installer and need a code-signing certificate.
- ❌ .NET Framework 4.8 limits some newer library choices (modern C# syntax still works).
