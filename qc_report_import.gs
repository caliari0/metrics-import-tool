/**
 * QC Report Daily Import
 * ------------------------------------------------------------
 * Reads yesterday's "QC Report MM/DD/YY" file from the daily reports
 * folder (the trigger runs today, but the report it finds contains
 * yesterday's numbers), and writes each employee's numbers into their
 * own fixed spreadsheet (one tab per month), then computes and writes
 * each team's daily Team_Average across all of that team's members.
 *
 * SETUP:
 * 1. Open script.google.com > New project, paste this whole file in.
 * 2. Fill in the two folder IDs in CONFIG below (already filled in
 *    from the links you shared).
 * 3. Run `runDailyImport` once manually to authorize Drive/Sheets access.
 * 4. Set a time-driven trigger (Triggers icon on the left > Add Trigger)
 *    to run `runDailyImport` daily, after the report tool generates
 *    the day's file.
 */

const CONFIG = {
  // Root folder ("Chat Quantity Metrics"). The actual daily report
  // lives two levels deeper: ROOT / <year> / <month number>.<Month name> / QC Report MM/DD/YY
  DAILY_REPORTS_ROOT_FOLDER_ID: 'YOUR_DAILY_REPORTS_ROOT_FOLDER_ID',

  // "0-line team" folder. Inside it lives a "Team's numbers (<year>)"
  // folder (e.g. "Team's numbers (2026)"), which in turn contains "PT"
  // and "ES" subfolders holding each team's employee spreadsheets. All
  // three are created automatically if missing, using the current year.
  EMPLOYEE_TEAM_ROOT_FOLDER_ID: 'YOUR_EMPLOYEE_TEAM_ROOT_FOLDER_ID',

  // Where to send a summary email whenever a run does anything outside
  // the ordinary (creates a folder/spreadsheet, can't find something
  // expected). Silent when a run is fully routine — no daily spam.
  // Set to false to stop sending alert emails entirely (the log still
  // records everything either way — this only controls the email).
  ALERTS_ENABLED: false,

  ALERT_EMAILS: ['your-team-lead@example.com', 'your-manager@example.com'],
};

// The report's first manager_name table is PT, the second is ES.
const TEAM_SUBFOLDERS = ['PT', 'ES'];

// Collects anything noteworthy during a single importForDate run, so
// it can be emailed as one summary at the end instead of only living
// in the execution log where it's easy to miss.
let RUN_NOTICES = [];

function notice(message) {
  RUN_NOTICES.push(message);
  Logger.log(message);
}

function sendRunNoticesEmailIfAny(reportName) {
  if (RUN_NOTICES.length === 0) return;
  if (!CONFIG.ALERTS_ENABLED) return;

  const subject = 'QC Import — ' + RUN_NOTICES.length + ' item(s) to review (' + reportName + ')';
  const body = 'The QC Report import for ' + reportName + ' finished, but the following ' +
    (RUN_NOTICES.length === 1 ? 'thing is' : 'things are') + ' worth a quick look:\n\n' +
    RUN_NOTICES.map(function (n, i) { return (i + 1) + '. ' + n; }).join('\n\n') +
    '\n\nThis is usually either expected (a real new employee or a new year\'s folder being created for the first time) or a typo in a name/folder that caused something unexpected to be created or skipped. Worth checking the Drive folders if anything above looks unfamiliar.';

  MailApp.sendEmail(CONFIG.ALERT_EMAILS.join(','), subject, body);
}

function runDailyImport() {
  importForDate(getYesterday());
}

/**
 * Returns the last day a report would actually exist for — normally
 * just yesterday, but on a Monday it reaches back to Friday instead,
 * since no report gets generated on Saturday or Sunday.
 */
function getYesterday() {
  const d = new Date();
  const dayOfWeek = d.getDay(); // 0 = Sunday, 1 = Monday, ... 6 = Saturday

  let daysBack = 1;
  if (dayOfWeek === 1) daysBack = 3; // Monday -> back to Friday
  else if (dayOfWeek === 0) daysBack = 2; // Sunday (if the trigger ever runs on one) -> back to Friday

  d.setDate(d.getDate() - daysBack);
  return d;
}

/**
 * Parses a "MM/DD/YYYY" string into a Date, using the numbers exactly
 * as written (no 0-indexed month adjustment needed by the caller).
 * If a Date object is passed in instead, it's returned as-is.
 */
function parseSimpleDate(input) {
  if (input instanceof Date) return input;

  const parts = input.split('/');
  if (parts.length !== 3) {
    throw new Error('Expected a date like "07/20/2026", got: ' + input);
  }
  const month = parseInt(parts[0], 10);
  const day = parseInt(parts[1], 10);
  const year = parseInt(parts[2], 10);
  return new Date(year, month - 1, day);
}

/**
 * Locates the daily report file by walking:
 * ROOT / <year> / <month number>.<Month name> / QC Report MM/DD/YY
 * e.g. Chat Quantity Metrics / 2026 / 7.July / QC Report 07/22/26
 */
function findReportFile(date) {
  const tz = Session.getScriptTimeZone();
  const rootFolder = DriveApp.getFolderById(CONFIG.DAILY_REPORTS_ROOT_FOLDER_ID);

  const yearName = Utilities.formatDate(date, tz, 'yyyy');
  const yearFolder = findFolderByName(rootFolder, yearName);
  if (!yearFolder) {
    notice('Year folder not found: "' + yearName + '" inside the daily reports root folder.');
    return null;
  }

  const monthFolderName = (date.getMonth() + 1) + '.' + Utilities.formatDate(date, tz, 'MMMM');
  const monthFolder = findFolderByName(yearFolder, monthFolderName);
  if (!monthFolder) {
    notice('Month folder not found: "' + monthFolderName + '" (inside ' + yearName + ').');
    return null;
  }

  const reportName = 'QC Report ' + Utilities.formatDate(date, tz, 'MM/dd/yy');
  const files = monthFolder.getFilesByName(reportName);
  return files.hasNext() ? files.next() : null;
}

function findFolderByName(parentFolder, name) {
  const exact = parentFolder.getFoldersByName(name);
  if (exact.hasNext()) return exact.next();

  // Fall back to a normalized match in case of stray spaces/casing.
  const target = normalizeName(name);
  const all = parentFolder.getFolders();
  while (all.hasNext()) {
    const f = all.next();
    if (normalizeName(f.getName()) === target) return f;
  }
  return null;
}

/**
 * Like findFolderByName, but creates the folder if it doesn't exist.
 * Only used for folders the script itself owns and writes into
 * (Team's numbers, PT, ES) — never for the daily reports folders,
 * since those come from a tool we don't control.
 */
function getOrCreateFolder(parentFolder, name) {
  const existing = findFolderByName(parentFolder, name);
  if (existing) return existing;

  notice('Created folder "' + name + '" inside "' + parentFolder.getName() + '" — it didn\'t exist yet.');
  return parentFolder.createFolder(name);
}

/**
 * Runs the full import for a single, specific date. Accepts either a
 * Date object or a "MM/DD/YYYY" string.
 *
 * Example:
 *   importForDate("07/20/2026");
 */
function importForDate(dateInput) {
  RUN_NOTICES = []; // fresh notice list for this specific date's run

  const date = parseSimpleDate(dateInput);
  const tz = Session.getScriptTimeZone();
  const reportName = 'QC Report ' + Utilities.formatDate(date, tz, 'MM/dd/yy');

  const reportFile = findReportFile(date);
  if (!reportFile) {
    notice('No report found for ' + reportName + '.');
    sendRunNoticesEmailIfAny(reportName);
    return;
  }

  const reportSS = SpreadsheetApp.openById(reportFile.getId());
  const data = reportSS.getSheets()[0].getDataRange().getValues();
  const teams = parseReport(data);

  const teamRootFolder = DriveApp.getFolderById(CONFIG.EMPLOYEE_TEAM_ROOT_FOLDER_ID);
  const numbersFolderName = "Team's numbers (" + Utilities.formatDate(date, tz, 'yyyy') + ')';
  const numbersFolder = getOrCreateFolder(teamRootFolder, numbersFolderName);

  teams.forEach((team, teamIndex) => {
    const subfolderName = TEAM_SUBFOLDERS[teamIndex];
    if (!subfolderName) {
      notice('No subfolder mapping for table #' + (teamIndex + 1) + ' — skipped ' + team.length + ' employee(s). Update TEAM_SUBFOLDERS if a new table was added.');
      return;
    }

    const teamFolder = getOrCreateFolder(numbersFolder, subfolderName);

    const dailyAverages = [];
    const rowRefs = [];

    team.forEach((emp) => {
      const empSS = getOrCreateEmployeeSpreadsheet(emp.name, teamFolder);
      const sheet = getOrCreateMonthTab(empSS, date);
      removeDefaultSheetIfPresent(empSS);
      const row = findRowByDate(sheet, date);
      if (!row) {
        notice('Date row not found for "' + emp.name + '" on ' + reportName + '.');
        return;
      }

      sheet.getRange(row, 2, 1, 6).setValues([[
        emp.linkEntity,
        emp.takeInWork,
        emp.talkClosed,
        emp.transferAccounting,
        emp.transferFirst,
        emp.transferPartners,
      ]]);

      // Average (col J) = mean of B:G, live formula
      sheet.getRange(row, 10).setFormula('=IFERROR(AVERAGE(B' + row + ':G' + row + '),"")');
      SpreadsheetApp.flush();


      const avgValue = sheet.getRange(row, 10).getValue();
      dailyAverages.push(avgValue);
      rowRefs.push({ sheet: sheet, row: row });
    });

    if (dailyAverages.length > 0) {
      const teamAvg = dailyAverages.reduce((a, b) => a + b, 0) / dailyAverages.length;
      rowRefs.forEach((ref) => {
        ref.sheet.getRange(ref.row, 9).setValue(teamAvg); // Team_Average, col I
      });

      applyDailyColoring(rowRefs, dailyAverages);
      applyTotalRowColoring(rowRefs, date);
    }
  });

  Logger.log('Finished import for ' + reportName);
  sendRunNoticesEmailIfAny(reportName);
}

/**
 * Colors each employee's Average (J) cell for today, relative to the
 * rest of the team's Average values for that same day — this is a
 * daily productivity comparison, recomputed fresh every run.
 */
function applyDailyColoring(rowRefs, dailyAverages) {
  rowRefs.forEach((ref, idx) => {
    const color = colorForRelativeValue(dailyAverages[idx], dailyAverages);
    ref.sheet.getRange(ref.row, 10).setBackground(color); // Average, col J
  });
}

/**
 * Colors the month's Total row Average (J) relative to the rest of the
 * team's Total-row values — a month-wide comparison, recomputed on
 * every run so it stays current as the month fills in. Team_Average
 * isn't colored here since it's a single team-wide figure, not
 * something that varies meaningfully per person.
 */
function applyTotalRowColoring(rowRefs, date) {
  const daysInMonth = new Date(date.getFullYear(), date.getMonth() + 1, 0).getDate();
  const totalRow = daysInMonth + 4; // matches buildMonthTemplate's layout: 2 header rows + daysInMonth + 1 blank row + 1

  SpreadsheetApp.flush(); // make sure each sheet's Total formulas are current before reading them

  const totalAverages = rowRefs.map((ref) => ref.sheet.getRange(totalRow, 10).getValue());

  rowRefs.forEach((ref, idx) => {
    ref.sheet.getRange(totalRow, 10).setBackground(colorForRelativeValue(totalAverages[idx], totalAverages));
  });
}

/** Maps one value's position within a set of values (min..max) to a red-yellow-green color. */
function colorForRelativeValue(value, allValues) {
  const min = Math.min.apply(null, allValues);
  const max = Math.max.apply(null, allValues);
  if (min === max) return '#FCE8B2'; // everyone tied — neutral yellow, not misleadingly red or green

  const ratio = (value - min) / (max - min); // 0 = lowest in the group, 1 = highest
  return interpolateRedYellowGreen(ratio);
}

/** Interpolates between red (#F4C7C3), yellow (#FCE8B2), and green (#B7D7A8) for a 0..1 ratio. */
function interpolateRedYellowGreen(ratio) {
  const red = { r: 0xF4, g: 0xC7, b: 0xC3 };
  const yellow = { r: 0xFC, g: 0xE8, b: 0xB2 };
  const green = { r: 0xB7, g: 0xD7, b: 0xA8 };

  const from = ratio <= 0.5 ? red : yellow;
  const to = ratio <= 0.5 ? yellow : green;
  const t = ratio <= 0.5 ? ratio / 0.5 : (ratio - 0.5) / 0.5;

  const r = Math.round(from.r + (to.r - from.r) * t);
  const g = Math.round(from.g + (to.g - from.g) * t);
  const b = Math.round(from.b + (to.b - from.b) * t);

  return rgbToHex(r, g, b);
}

function rgbToHex(r, g, b) {
  return '#' + [r, g, b].map((x) => {
    const h = x.toString(16);
    return h.length === 1 ? '0' + h : h;
  }).join('');
}

/**
 * Backfills a range of dates (inclusive on both ends), running the
 * same import logic as runDailyImport for each day in between.
 * Accepts either Date objects or "MM/DD/YYYY" strings.
 *
 * Example:
 *   importDateRange("07/18/2026", "07/21/2026");
 * imports July 18 through July 21, 2026.
 */
function importDateRange(startInput, endInput) {
  const start = parseSimpleDate(startInput);
  const end = parseSimpleDate(endInput);
  const current = new Date(start.getFullYear(), start.getMonth(), start.getDate());
  const last = new Date(end.getFullYear(), end.getMonth(), end.getDate());

  while (current <= last) {
    importForDate(new Date(current));
    current.setDate(current.getDate() + 1);
  }

  Logger.log('Finished backfill from ' + start.toDateString() + ' to ' + end.toDateString());
}

/**
 * Scans the report's raw values for one or more tables, each starting
 * with a "manager_name" header row, and returns an array of teams,
 * each an array of employee data objects.
 */
// Rows whose name matches one of these (case/accent-insensitive) are
// summary/total rows, not real employees, and are skipped entirely —
// not written anywhere, and not counted in any team average.
const NON_EMPLOYEE_NAMES = ['grand total', 'suma total'];

function isNonEmployeeRow(name) {
  const normalized = normalizeName(name);
  return NON_EMPLOYEE_NAMES.indexOf(normalized) !== -1;
}

function parseReport(data) {
  const teams = [];
  let i = 0;

  while (i < data.length) {
    const row = data[i];
    const firstCell = row[0] ? row[0].toString().trim().toLowerCase() : '';

    if (firstCell === 'manager_name') {
      const colMap = mapColumns(row);
      i++;
      const employees = [];

      while (i < data.length && data[i][0] && data[i][0].toString().trim() !== '') {
        const r = data[i];
        const name = r[0].toString().trim();

        if (isNonEmployeeRow(name)) {
          notice('Skipped non-employee row "' + name + '" in the daily report — not written anywhere, not counted in any average.');
          i++;
          continue;
        }

        employees.push({
          name: name,
          linkEntity: toNum(r[colMap.link_entity]),
          takeInWork: toNum(r[colMap.take_in_work]),
          talkClosed: toNum(r[colMap.talk_closed]),
          transferAccounting: toNum(r[colMap.transfer_to_accounting]),
          transferFirst: toNum(r[colMap.transfer_to_first]),
          transferPartners: toNum(r[colMap.transfer_to_partners]),
        });
        i++;
      }
      teams.push(employees);
    } else {
      i++;
    }
  }

  return teams;
}

/** Maps header text to column indices. Send_Answer_Code is intentionally skipped. */
function mapColumns(headerRow) {
  const map = {};
  headerRow.forEach((h, idx) => {
    if (!h) return;
    const key = h.toString().trim().toLowerCase();
    if (key.startsWith('link_entity')) map.link_entity = idx;
    else if (key.startsWith('take_in_work')) map.take_in_work = idx;
    else if (key.startsWith('talk_closed')) map.talk_closed = idx;
    else if (key.startsWith('transfer_to_a')) map.transfer_to_accounting = idx;
    else if (key.startsWith('transfer_to_f')) map.transfer_to_first = idx;
    else if (key.startsWith('transfer_to_p')) map.transfer_to_partners = idx;
  });
  return map;
}

function toNum(v) {
  return typeof v === 'number' ? v : (parseFloat(v) || 0);
}

/**
 * Finds an employee's spreadsheet by name inside the given team folder
 * (PT or ES). If none exists yet, creates a new one there (named
 * exactly as the report has it) and returns that instead.
 */
function getOrCreateEmployeeSpreadsheet(name, teamFolder) {
  const file = findFileByName(teamFolder, name);
  if (file) return SpreadsheetApp.openById(file.getId());

  notice('Created a new spreadsheet for "' + name + '" in "' + teamFolder.getName() + '" — no existing file matched that name. If this isn\'t a real new employee, it may be a typo in the report.');

  const ss = SpreadsheetApp.create(name);
  const newFile = DriveApp.getFileById(ss.getId());

  teamFolder.addFile(newFile);
  DriveApp.getRootFolder().removeFile(newFile); // created files default into root, so remove it from there

  return ss;
}

/** Removes the default blank "Sheet1" tab once a spreadsheet has at least one real tab. */
function removeDefaultSheetIfPresent(ss) {
  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }
}

/** Finds a file by name inside a given Folder object (not an ID). */
function findFileByName(folder, name) {
  // Try an exact match first (fast path).
  const exact = folder.getFilesByName(name);
  if (exact.hasNext()) return exact.next();

  // Fall back to a normalized match: trim, lowercase, strip accents.
  const target = normalizeName(name);
  const all = folder.getFiles();
  const matches = [];
  while (all.hasNext()) {
    const f = all.next();
    if (normalizeName(f.getName()) === target) matches.push(f);
  }

  if (matches.length === 1) return matches[0];
  if (matches.length > 1) {
    notice('Multiple files matched "' + name + '": ' + matches.map(function (f) { return f.getName(); }).join(', ') + '. Used none of them — worth renaming so only one matches.');
  }
  return null;
}

function normalizeName(str) {
  return str
    .toString()
    .trim()
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, ''); // strip accents
}

function getOrCreateMonthTab(ss, date) {
  const tz = Session.getScriptTimeZone();
  const tabName = Utilities.formatDate(date, tz, 'MMMM/yy'); // e.g. "July/26"
  let sheet = ss.getSheetByName(tabName);
  if (!sheet) {
    sheet = ss.insertSheet(tabName);
    buildMonthTemplate(sheet, date);
  }
  return sheet;
}

/** Builds a full month tab: headers, one row per day, weekend shading, Total row. */
function buildMonthTemplate(sheet, date) {
  const tz = Session.getScriptTimeZone();
  const year = date.getFullYear();
  const month = date.getMonth(); // 0-indexed
  const daysInMonth = new Date(year, month + 1, 0).getDate();
  const monthName = Utilities.formatDate(date, tz, 'MMMM');

  sheet.getRange(1, 1).setValue(monthName);

  const headers = ['', 'Link_Entity', 'Take_In_Work', 'Talk_Closed',
    'Transfer_To_Accounting', 'Transfer_To_First', 'Transfer_To_Partners',
    '', 'Team_Average', 'Average'];
  sheet.getRange(2, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(2, 1, 1, headers.length).setFontWeight('bold');

  let row = 3;
  for (let d = 1; d <= daysInMonth; d++) {
    const dayDate = new Date(year, month, d);
    sheet.getRange(row, 1).setValue(dayDate);
    sheet.getRange(row, 1).setNumberFormat('d-mmm');

    const dow = dayDate.getDay(); // 0 = Sunday, 6 = Saturday
    if (dow === 0 || dow === 6) {
      sheet.getRange(row, 1, 1, headers.length).setBackground('#d9d9d9');
    }
    row++;
  }

  const lastDataRow = row - 1;
  const totalRow = row + 1; // one blank row gap, matching your layout

  sheet.getRange(totalRow, 1).setValue('Total - ' + Utilities.formatDate(date, tz, 'MMM'));
  sheet.getRange(totalRow, 1).setFontWeight('bold');

  for (let col = 2; col <= 7; col++) { // B through G
    const letter = columnToLetter(col);
    sheet.getRange(totalRow, col).setFormula('=SUM(' + letter + '3:' + letter + lastDataRow + ')');
  }
  sheet.getRange(totalRow, 9).setFormula('=IFERROR(AVERAGE(I3:I' + lastDataRow + '),"")'); // Team_Average
  sheet.getRange(totalRow, 10).setFormula('=IFERROR(AVERAGE(J3:J' + lastDataRow + '),"")'); // Average

  // Team_Average (I) and Average (J): always 2 decimal places. Coloring
  // for these columns is applied separately at import time (see
  // applyDailyColoring / applyTotalRowColoring), since it compares
  // values across different employees' files, which a per-sheet
  // conditional format rule can't do.
  sheet.getRange(3, 9, lastDataRow - 2, 1).setNumberFormat('0.00');
  sheet.getRange(3, 10, lastDataRow - 2, 1).setNumberFormat('0.00');
  sheet.getRange(totalRow, 9, 1, 2).setNumberFormat('0.00');
}

function columnToLetter(col) {
  return String.fromCharCode(64 + col); // 2 -> 'B', 7 -> 'G'
}

function findRowByDate(sheet, date) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return null;

  const targetY = date.getFullYear();
  const targetM = date.getMonth();
  const targetD = date.getDate();

  const values = sheet.getRange(3, 1, lastRow - 2, 1).getValues();
  const foundDates = [];

  for (let idx = 0; idx < values.length; idx++) {
    const cell = values[idx][0];
    if (cell instanceof Date) {
      foundDates.push(cell);
      if (cell.getFullYear() === targetY && cell.getMonth() === targetM && cell.getDate() === targetD) {
        return idx + 3;
      }
    }
  }

  // No match: log what was actually in column A to help diagnose mismatches.
  Logger.log('No date match in "' + sheet.getName() + '". Looking for ' +
    targetY + '-' + (targetM + 1) + '-' + targetD +
    '. First few dates found: ' + foundDates.slice(0, 5).map(function (d) {
      return d.toISOString();
    }).join(', '));

  return null;
}

/**
 * Example manual backfill helpers — edit the dates and run whichever
 * one you need from the function dropdown (never run importForDate or
 * importDateRange directly from the dropdown, since they need dates
 * passed in as arguments).
 */
function fillSeveralDays() {
  importDateRange("01/01/2026", "01/03/2026");
}

function fillOneDay() {
  importForDate("01/01/2026");
}
