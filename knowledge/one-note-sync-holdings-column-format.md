---
title: OneNote Sync — Holdings column formatting
tags: [OneNoteSync, OneNotePage, holdings, display-format]
date: 2026-07-14
---

# OneNote Sync — Holdings column formatting

## Context
The OneNote summary table (built by `PageXml` in `OneNoteSync/OneNotePage.cs`) renders the
Holdings column from LLM-extracted `Holding` records (`Quantity` and `Value` are raw strings
taken from statement PDFs, so their format is inconsistent — a `$` sign is sometimes present,
sometimes not, and signs may sit in different places).

## Change (commit `2073435`, 2026-07-14)
`HoldingsCell` in `OneNotePage.cs`:

- **Quantity and value are now on separate lines** (previously joined on one line with a `—` separator):
  ```
  VBIAX VANGUARD INTERMEDIATE TERM BOND INDEX ADMIRAL CL
     17,711.4510
     $177,468.73
  ```
- **New `Money(string)` helper** normalizes the value:
  - if the value already contains a `$` → returned unchanged (prevents `$$17.06`, which
    happened because the old code unconditionally prepended `"$"` — that bug was introduced
    in commit `616a237` "add $ sign to OneNote balances in holdings").
  - otherwise a `$` is prepended (`17.06` → `$17.06`, `-1,234` → `$-1,234`).
  - Result: exactly one `$` is guaranteed to be present.
- Quantity line is `Trim()`-ed before display.

## Why it matters / gotchas
- `Holding.Value` is a free-form string from PDF extraction — never assume a consistent
  currency prefix. Always format through `Money()`.
- The `Core.cs` `Money(decimal?)` overload is a different helper (for typed balances) and is
  unaffected.
- Existing OneNote pages keep the old formatting until re-synced; only newly written/updated
  pages pick up the new layout.

## Files
- `OneNoteSync/OneNotePage.cs` — `HoldingsCell`, `Money` (around lines 169–199)
- `OneNoteSync/Models.cs` — `Holding` type (raw string `Quantity`/`Value`)
