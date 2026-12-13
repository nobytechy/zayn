# 0002: A small in-house logger instead of a logging library

- **Status:** Accepted
- **Date:** 2026-12-13

## Context
We need file logging from day one: on a client's PC the log is our only window into
what happened. The usual choice in .NET is a library such as Serilog or NLog.

But Zayn is an *in-process* add-in: our DLLs load inside EXCEL.EXE, next to every
other add-in the client has installed. If another add-in loaded a different version of
the same library (or of its dependencies), .NET Framework can load the wrong one and one
of the add-ins breaks. Binding redirects, the usual fix, don't apply cleanly inside
Excel. Fewer dependencies means fewer of these conflicts.

## Decision
Write a ~100-line, dependency-free logger (`Diagnostics/Log.cs`):
- one readable text file per day in `%LOCALAPPDATA%\Zayn\logs\`
- levels Debug / Info / Warn / Error (Debug only in Debug builds)
- thread-safe, and it can never throw into the add-in
- old files deleted after 14 days
- privacy rule: never log cell values or user content, only actions, addresses and errors

## Consequences
- ✅ Zero extra DLLs inside Excel; nothing to conflict with.
- ✅ Easy to read and fully understood by the team.
- ❌ No advanced features (structured sinks, remote shipping). If we need them, wrap a
  library behind the same `Log` API without touching callers.
