# QC Report Automation

Google Apps Script automation that replaces a manual daily task: copying
each team member's numbers from a shared report into their own
spreadsheet, then calculating team averages by hand.

## What it does

- Finds each day's report automatically in a nested Drive folder
  structure (root → year → month).
- Splits the report into teams and writes each person's numbers into
  their own individual spreadsheet (creating it automatically if it's
  a new team member).
- Calculates daily and month-to-date averages.
- Color-codes each person's daily performance relative to their team,
  and does the same for month-to-date totals.
- Automatically creates the next year's folder structure when a new
  year starts — no manual setup required each January.
- Sends a summary email whenever something unusual happens (a new
  folder/spreadsheet being auto-created, a name that doesn't match
  anything, a missing report) — silent on a routine day.
- Skips known non-employee rows (e.g. "Grand Total" summary rows) so
  they never pollute the calculations.

## Files

- `qc_report_import.gs` — the main daily automation. Run
  `runDailyImport` on a daily trigger; it always pulls the most recent
  day that would actually have a report (skipping weekends
  automatically).
- `rename_report_names.gs` — a separate, occasional-use utility for
  normalizing name mismatches at the source (e.g. a nickname or typo
  that would otherwise cause the main script to treat one person as
  two). Always run in preview mode first.

## Setup

1. Create a Google Apps Script project at
   [script.google.com](https://script.google.com) and paste in
   `qc_report_import.gs`.
2. Fill in your own folder IDs and alert email addresses in the
   `CONFIG` block at the top of the file.
3. Run `runDailyImport` once manually to authorize Drive/Sheets
   access.
4. Add a daily time-driven trigger (Triggers → Add Trigger →
   `runDailyImport` → Day timer) for a time after your report source
   usually finishes generating the day's file.

`rename_report_names.gs` is meant to live in its own separate Apps
Script project, run occasionally, not on a trigger.

## Design notes

A few things worth knowing if you're adapting this for your own use:

- Folder and file lookups fall back to a normalized match (trimmed,
  lowercased, accents stripped) before giving up, to absorb small
  formatting inconsistencies in the source data.
- Auto-creation (new folders, new employee spreadsheets) trades a
  small risk — a typo silently creating something new — for zero
  manual setup on the common path. The email alert system exists
  specifically to catch that tradeoff quickly rather than let it go
  unnoticed for weeks.
- Coloring is computed by the script itself, not native spreadsheet
  conditional formatting, since it compares values across different
  files (each team member's own spreadsheet) rather than within a
  single sheet.

## License

MIT — use, adapt, and share freely.
