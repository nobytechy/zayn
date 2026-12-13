# 0004: A tamper-evident journal, crash recovery and outside-change detection

- **Status:** Accepted
- **Date:** 2026-12-13

## Context
Activity reports (0003) were held in memory until a workbook closed. The first thing a
clever clerk tries, killing Excel in Task Manager, threw the evidence away. Two more gaps:
a file edited where Zayn isn't running (another PC, a phone, Google Sheets, add-in disabled)
looked untouched, and anything Zayn stored locally could simply be edited or deleted.

## Decision
1. **Journal every event the moment it happens** (`Evidence/JournalStore`): session start,
   every edit (before/after, header, row label, whether done through the Zayn chat),
   structural findings, session end with the full report. One JSON line per entry in
   `%LOCALAPPDATA%\Zayn\journal\journal-YYYY-MM.zlog`, flushed to disk per Excel event.
2. **Chain and sign every line**: `HMAC-SHA256(key, previous signature + line)`, with a
   sequence number. Editing, deleting or reordering a line breaks the chain. The 32-byte key
   is random per PC/user and stored encrypted with Windows DPAPI.
3. **Tolerate crashes, not tampering.** A line cut short by a crash (no full signature) is
   allowed once and skipped; a *complete* line that doesn't verify is tampering.
4. **Second copy of the head** (sequence + signature) in the registry. Fewer entries on disk
   than the registry says = entries cut off the end or files deleted.
5. **When tampering is found**, the damaged files are moved to `journal\broken-<time>\`
   (kept as evidence) and a fresh chain starts whose first entry records the problem. One
   incident must not blind Zayn to everything after it.
6. **Crash recovery** (`Activity/Recovery`): at startup, sessions with a start but no end,
   whose Excel process (id + start time) is gone, get their report rebuilt from the journal,
   with a "closed abnormally" finding. Live sessions of another Excel are left alone.
7. **Outside-change detection** (`Activity/FileSnapshots`): on close, Zayn stores the file's
   SHA-256 and the cell contents it knows (edits up to the last save), DPAPI-encrypted. On the
   next open, a different hash means the file changed outside Zayn; every differing cell is
   reported ("Gross for Nyasha Phiri: 480 → 900 while Zayn wasn't watching"). An unreadable
   (edited) snapshot is itself reported.
8. **Help → Check Zayn's records** re-verifies every signature on demand.

## Honest limits
Everything on a PC the clerk controls can, with enough effort, be wiped: the journal, the key,
the registry copy, the snapshots. Locally, Zayn makes tampering *detectable* and turns
deletion into a visible event. The real anchor is step 8: the head signature synced to the
owner's cloud. A journal that resets or shrinks then contradicts what the server already has.

Files edited on another PC are only compared if Zayn on *this* PC saw them close before.
Sheets with inserted/deleted rows aren't fingerprinted that session (positions moved).

## Privacy
Unlike the log, the journal and snapshots hold cell values: they are the owner's evidence.
They stay on the PC (encrypted where they contain whole sheets) until synced to the owner.
Staff must be told monitoring is on.
