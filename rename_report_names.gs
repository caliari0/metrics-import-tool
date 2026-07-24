/**
 * Report Name Normalizer
 * ------------------------------------------------------------
 * Walks a nested Drive folder structure (root / year / month), and for
 * every matching report file found, replaces any known name mismatches
 * in column A with the corrected version.
 *
 * This is meant to be run occasionally, whenever a new naming
 * mismatch is noticed — it's safe to re-run any time, since it only
 * changes cells that still contain an old name; already-corrected
 * cells are left untouched.
 *
 * SETUP:
 * 1. Open script.google.com > New project (a separate project from
 *    the daily import script), paste this whole file in.
 * 2. Add or edit entries in RENAME_MAP below.
 * 3. Run `previewRenames` first — it only logs what it *would*
 *    change, without touching anything. Check the log.
 * 4. Once the preview looks right, run `applyRenames` to actually
 *    make the changes.
 */

const CONFIG = {
  DAILY_REPORTS_ROOT_FOLDER_ID: 'YOUR_DAILY_REPORTS_ROOT_FOLDER_ID',
};

// Only report files dated on or after this date get checked/renamed.
// Anything earlier is skipped entirely, left exactly as-is.
const CUTOFF_DATE = new Date(2026, 0, 1);

// Add one entry per mismatch you've found. Matching is exact after
// trimming whitespace, but IS case-sensitive on purpose — this avoids
// accidentally rewriting a name that only coincidentally matches.
// Example entries below — replace with your own.
const RENAME_MAP = [
  { from: 'Jon Smith', to: 'Jonathan Smith' },
  { from: 'A. Rodriguez', to: 'Ana Rodriguez' },
];

function previewRenames() {
  runRenames(false);
}

function applyRenames() {
  runRenames(true);
}

function runRenames(actuallyWrite) {
  const root = DriveApp.getFolderById(CONFIG.DAILY_REPORTS_ROOT_FOLDER_ID);
  let filesChecked = 0;
  let filesSkippedTooOld = 0;
  let cellsChanged = 0;

  const yearFolders = root.getFolders();
  while (yearFolders.hasNext()) {
    const yearFolder = yearFolders.next();
    const monthFolders = yearFolder.getFolders();

    while (monthFolders.hasNext()) {
      const monthFolder = monthFolders.next();
      const files = monthFolder.getFilesByType(MimeType.GOOGLE_SHEETS);

      while (files.hasNext()) {
        const file = files.next();
        if (file.getName().indexOf('QC Report') !== 0) continue; // only touch actual report files

        const fileDate = parseDateFromReportName(file.getName());
        if (!fileDate) {
          Logger.log('Could not parse a date from filename "' + file.getName() + '" — skipping it entirely rather than guessing.');
          continue;
        }
        if (fileDate < CUTOFF_DATE) {
          filesSkippedTooOld++;
          continue;
        }

        filesChecked++;
        cellsChanged += processReportFile(file, yearFolder.getName(), monthFolder.getName(), actuallyWrite);
      }
    }
  }

  const verb = actuallyWrite ? 'Applied' : 'Would apply';
  Logger.log(verb + ' ' + cellsChanged + ' change(s) across ' + filesChecked + ' report file(s) (skipped ' +
    filesSkippedTooOld + ' file(s) dated before ' + CUTOFF_DATE.toDateString() + ').' +
    (actuallyWrite ? '' : ' Run applyRenames() to make it real.'));
}

/** Extracts the date from a "QC Report MM/DD/YY" file name. Returns null if the name doesn't match that pattern. */
function parseDateFromReportName(name) {
  const match = name.match(/QC Report\s+(\d{2})\/(\d{2})\/(\d{2})/);
  if (!match) return null;

  const month = parseInt(match[1], 10);
  const day = parseInt(match[2], 10);
  const year = 2000 + parseInt(match[3], 10);
  return new Date(year, month - 1, day);
}

/** Checks column A of every sheet in one report file, renaming matches. Returns count of cells changed. */
function processReportFile(file, yearName, monthName, actuallyWrite) {
  const ss = SpreadsheetApp.openById(file.getId());
  let changed = 0;

  ss.getSheets().forEach((sheet) => {
    const lastRow = sheet.getLastRow();
    if (lastRow === 0) return;

    const range = sheet.getRange(1, 1, lastRow, 1); // column A only
    const values = range.getValues();

    let anyChangeOnSheet = false;
    for (let i = 0; i < values.length; i++) {
      const original = values[i][0];
      if (typeof original !== 'string') continue;

      const trimmed = original.trim();
      const match = RENAME_MAP.find((m) => m.from === trimmed);
      if (!match) continue;

      Logger.log('[' + yearName + '/' + monthName + '/' + file.getName() + '] Row ' + (i + 1) +
        ': "' + trimmed + '" -> "' + match.to + '"');

      values[i][0] = match.to;
      anyChangeOnSheet = true;
      changed++;
    }

    if (anyChangeOnSheet && actuallyWrite) {
      range.setValues(values);
    }
  });

  return changed;
}
