# 0005: A permanent ID inside every workbook

- **Status:** Accepted
- **Date:** 2026-12-13

## Context
Zayn recognised files by their path. "Save As", a rename, a copy on a USB stick or the same
file on two PCs all looked like different workbooks. The dashboard (step 8) must know "this is
the Msasa stock sheet" wherever it travels, and see when work moves to a copy, a known way to
leave a clean-looking original behind (threat model 3.4, 4.9).

## Decision
1. **A hidden workbook name `_ZaynId` = "wb_<32 hex>"**, written on first sight. Hidden names
   work in every Excel format (.xlsx/.xlsm/.xlsb/.xls), survive Save As and copying, don't show
   in Name Manager, and need macro code to remove. (Custom XML parts were the alternative:
   just as hidden, but not supported by .xls.)
2. **No save prompt caused by Zayn:** if the workbook was unchanged, it is set back to
   "unchanged" after the name is added. The ID reaches the file with the user's next save.
3. **This PC's index** (`%LOCALAPPDATA%\Zayn\workbooks.json`, path → ID) keeps view-only files
   stable until then. An ID in the file always wins over the index.
4. **Copies keep the ID** (one workbook, several files). The first time a copy opens while the
   original still exists, the report notes "This file is a copy of …" (Info). Save As is noted
   the same way and journaled (`saved-as`), so the dashboard can follow the workbook.
5. Every journal session carries `workbookId`; reports carry it too.

## Consequences
- A workbook whose structure is protected may refuse the name; the PC index still identifies it
  on this PC (logged).
- Someone with macro skills can delete the name. The file then looks new, and its next outside-
  change check still compares by path. The dashboard will flag a known path appearing with a
  new ID (step 8).
- Old copies made before Zayn was installed share nothing; they're simply separate workbooks.
