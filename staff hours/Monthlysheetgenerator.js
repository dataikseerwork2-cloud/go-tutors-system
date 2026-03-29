// ============================================================
//  MONTHLY STAFF HOURS SHEET GENERATOR — Uxbridge
//  Google Apps Script
//
//  HOW TO DEPLOY:
//  1. Open Staff Hours spreadsheet → Extensions → Apps Script
//  2. Paste this entire file (replace any existing code)
//  3. Save the script
//  4. Create a hidden template sheet named "TEMPLATE" that
//     mirrors the structure of FEB 2026 / MAR 2026
//  5. Reopen the spreadsheet — "Staff Hours" menu appears
//  6. Click Staff Hours → Create New Month
// ============================================================


// ─── CONFIG ──────────────────────────────────────────────────────────────────

const TEMPLATE_SHEET_NAME = "TEMPLATE";  // Exact name of hidden template

// Anchor date cell — the first day of the month goes here.
// All other date cells in the row auto-populate from this via formulas.
// ⚠️  Your existing FEB 2026 / MAR 2026 sheets use F4.
//     If you build a new TEMPLATE that starts at E4, change this to "E4".
const DATE_ANCHOR_CELL = "F4";

// Sheets to always skip when scanning for the latest month date
// Lesson plan weekly sheets match dd/MM - dd/MM and are excluded automatically.
// Add any other sheet names here that should never be treated as monthly sheets.
const SH_SKIP_SHEETS = new Set([
  "TEMPLATE", "DATA", "DATABASE"
]);

// Pattern that identifies a valid monthly sheet name: "FEB 2026", "MAR 2026"
// Used to filter out lesson plan sheets, DATA, TEMPLATE, etc.
const MONTHLY_SHEET_REGEX = /^[A-Za-z]{3}\s+\d{4}$/;





// ─── MASTER FUNCTION ─────────────────────────────────────────────────────────

function generateMonthSheet() {
  validateSpreadsheet();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();

  // ── Step 1: Find the latest valid month date from existing sheets ──────────
  const lastDate = getLatestMonthDate(ss);
  Logger.log("Latest month date found: " + (lastDate ? lastDate.toDateString() : "none"));

  // ── Step 2: Calculate suggested next month start ───────────────────────────
  const suggestedDate = lastDate
    ? getFirstOfNextMonth(lastDate)
    : getFirstOfNextMonth(new Date());
  Logger.log("Suggested next month start: " + suggestedDate.toDateString());

  // ── Step 3 & 4: Prompt user and validate ──────────────────────────────────
  let inputDate = promptForMonthDate(ui, suggestedDate, lastDate);
  // If the user cancels or provides no input, default to the suggested next month date
  if (!inputDate) {
    inputDate = suggestedDate;
    Logger.log('No valid input provided; defaulting to suggested date: ' + formatDisplayDate(suggestedDate));
  }
  if (!inputDate) return;   // User cancelled or gave up

  // ── Step 5: Check for skipped months ──────────────────────────────────────
  if (lastDate) {
    const monthsDiff = getMonthsDiff(lastDate, inputDate);
    if (monthsDiff > 1) {
      const skipped = monthsDiff - 1;
      const confirm = ui.alert(
        "Skipped Month Warning",
        `You are skipping ${skipped} month${skipped > 1 ? "s" : ""}.\n\n` +
        `Last sheet:   ${formatMonthLabel(lastDate)}\n` +
        `New sheet:    ${formatMonthLabel(inputDate)}\n\n` +
        "Do you want to continue?",
        ui.ButtonSet.YES_NO
      );
      if (confirm !== ui.Button.YES) {
        ui.alert("Cancelled", "Sheet creation was cancelled.", ui.ButtonSet.OK);
        return;
      }
    }
  }

  // ── Step 6: Find and validate TEMPLATE sheet ──────────────────────────────
  const template = ss.getSheetByName(TEMPLATE_SHEET_NAME);
  if (!template) {
    ui.alert(
      "Template Missing",
      `Could not find a sheet named "${TEMPLATE_SHEET_NAME}".\n\n` +
      "To fix this:\n" +
      "1. Create a copy of an existing monthly sheet (e.g. FEB 2026)\n" +
      "2. Clear all entered hours data from it\n" +
      "3. Rename it to TEMPLATE\n" +
      "4. Right-click the tab → Hide sheet",
      ui.ButtonSet.OK
    );
    return;
  }

  // ── Step 7: Build sheet name and check for duplicates ─────────────────────
  const tz = ss.getSpreadsheetTimeZone();
  const newSheetName = buildMonthSheetName(inputDate, tz);

  if (ss.getSheetByName(newSheetName)) {
    ui.alert(
      "Duplicate Sheet",
      `A sheet named "${newSheetName}" already exists.\n\n` +
      "Please choose a different month or delete the existing sheet.",
      ui.ButtonSet.OK
    );
    return;
  }

  // ── Step 6 (execute): Copy the template ───────────────────────────────────
  let newSheet;
  try {
    newSheet = template.copyTo(ss);
  } catch (err) {
    ui.alert("Error", "Failed to copy template sheet:\n" + err.message, ui.ButtonSet.OK);
    return;
  }

  // ── Step 7 (execute): Rename and move to end ──────────────────────────────
  newSheet.setName(newSheetName);
  ss.moveActiveSheet(ss.getNumSheets());
  newSheet.showSheet();   // Unhide (it inherits hidden state from TEMPLATE)

  // ── Step 8: Write anchor date into DATE_ANCHOR_CELL ───────────────────────
  //    Setting this single cell causes all G4:AJ4 date formulas to cascade.
  //    We write the date as a proper Date object (not a string) so the
  //    spreadsheet recognises it and dependent formulas recalculate correctly.
  const anchorCell = newSheet.getRange(DATE_ANCHOR_CELL);
  anchorCell.setValue(inputDate);
  anchorCell.setNumberFormat("d-mmm");  // Matches existing format in FEB/MAR sheets

  // ── Step 9: Nothing to clear — template is already clean ──────────────────
  //    Unlike the lesson plan generator, the staff hours template contains
  //    no student/teacher data. All entered hours are blank in the template.

  // ── Step 10: Activate the new sheet and notify ────────────────────────────
  ss.setActiveSheet(newSheet);

  Logger.log(`Monthly sheet "${newSheetName}" created successfully.`);
  ui.alert(
    "Success",
    `Monthly sheet created:\n\n"${newSheetName}"\n\n` +
    `Anchor date set: ${formatDisplayDate(inputDate)}\n` +
    `All date columns will auto-populate from formulas.`,
    ui.ButtonSet.OK
  );
}


// ─── STEP 1 — GET LATEST MONTH DATE ──────────────────────────────────────────
//
//  Scans all sheets, reads DATE_ANCHOR_CELL from each monthly sheet,
//  and returns the most recent valid Date. Returns null if none found.
//
//  Monthly sheets are identified by the pattern: "MMM YYYY" (e.g. "FEB 2026").
//  Lesson plan sheets (dd/MM - dd/MM), DATA, TEMPLATE and others are skipped.

function getLatestMonthDate(ss) {
  let latest = null;
  // const tz = ss.getSpreadsheetTimeZone(); // Not needed for this logic
  for (const sheet of ss.getSheets()) {
    const name = sheet.getName().trim();
    // Skip hidden sheets
    if (sheet.isSheetHidden()) continue;
    // Skip explicitly excluded sheets (case-insensitive)
    if (SH_SKIP_SHEETS.has(name.toUpperCase())) continue;
    // Process only sheets matching the monthly name pattern
    if (!MONTHLY_SHEET_REGEX.test(name)) continue;
    // Parse month and year from sheet name
    const parts = name.toUpperCase().split(/\s+/);
    const monthStr = parts[0];
    const year = parseInt(parts[1], 10);
    const month = MONTH_MAP[monthStr];
    if (!month || isNaN(year)) continue;
    const sheetDate = new Date(year, month - 1, 1); // first day of month
    if (!latest || sheetDate > latest) latest = sheetDate;
  }
  return latest;
}


// ─── STEP 3 & 4 — PROMPT AND VALIDATE ───────────────────────────────────────
//
//  Prompts the user with the suggested first-of-month date pre-filled.
//  Validates that the entered date is:
//    1. A valid calendar date
//    2. The 1st day of a month
//  Loops up to 5 times before giving up.
//  Returns a Date object or null if cancelled/exhausted.

function promptForMonthDate(ui, suggestedDate, lastDate) {
  const suggested = formatInputDate(suggestedDate);

  const hint = lastDate
    ? `Last sheet: ${formatMonthLabel(lastDate)}\nSuggested next: ${suggested}`
    : `No previous monthly sheets found.\nSuggested: ${suggested}`;

  let attempts = 0;
  const MAX_ATTEMPTS = 5;

  while (attempts < MAX_ATTEMPTS) {
    const response = ui.prompt(
      "Enter Month Start Date",
      `${hint}\n\nEnter the 1st day of the month as DD/MM/YYYY:`,
      ui.ButtonSet.OK_CANCEL
    );

    if (response.getSelectedButton() === ui.Button.CANCEL) {
      Logger.log("User cancelled month date input.");
      return null;
    }

    const rawInput = response.getResponseText().trim();

    if (!rawInput) {
      ui.alert("Input Required", "Please enter a date or click Cancel to abort.", ui.ButtonSet.OK);
      attempts++;
      continue;
    }

    const parsed = parseInputDate(rawInput);
    if (!parsed) {
      ui.alert(
        "Invalid Date",
        `"${rawInput}" is not a recognised date.\n\n` +
        `Please use DD/MM/YYYY format.\nExample: ${suggested}`,
        ui.ButtonSet.OK
      );
      attempts++;
      continue;
    }

    // Must be the 1st day of the month
    if (parsed.getDate() !== 1) {
      ui.alert(
        "Not the 1st of Month",
        `${formatDisplayDate(parsed)} is day ${parsed.getDate()} of the month.\n\n` +
        "Monthly sheets must start on the 1st.\n" +
        `The 1st of that month would be: ${formatInputDate(new Date(parsed.getFullYear(), parsed.getMonth(), 1))}`,
        ui.ButtonSet.OK
      );
      attempts++;
      continue;
    }

    return parsed;
  }

  ui.alert("Too Many Attempts", "Date entry failed after 5 attempts. Please try again.", ui.ButtonSet.OK);
  return null;
}


// ─── UTILITIES ───────────────────────────────────────────────────────────────

/**
 * Given any date, return the first day of the following month.
 * e.g. any date in March 2026 → 2026-04-01
 */
function getFirstOfNextMonth(date) {
  const d = new Date(date);
  return new Date(d.getFullYear(), d.getMonth() + 1, 1);
}

/**
 * Calculate the number of whole months between two dates.
 * e.g. FEB 2026 → APR 2026 = 2 months
 */
function getMonthsDiff(from, to) {
  return (to.getFullYear() - from.getFullYear()) * 12 +
    (to.getMonth() - from.getMonth());
}

/**
 * Build the sheet name for a monthly sheet.
 * Uses local Date fields to avoid timezone shift edge cases.
 * e.g. 2026-04-01 → "APR 2026"
 */
function buildMonthSheetName(date, tz) {
  const MONTHS = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"];
  return MONTHS[date.getMonth()] + " " + date.getFullYear();
}

/**
 * Format a date as "MMM YYYY" for display in alerts.
 * e.g. 2026-04-01 → "APR 2026"
 */
function formatMonthLabel(date) {
  const MONTHS = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN",
    "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"];
  return MONTHS[date.getMonth()] + " " + date.getFullYear();
}

/**
 * Format a date as "DD/MM/YYYY" for display in prompts and alerts.
 */
function formatDisplayDate(date) {
  const d = String(date.getDate()).padStart(2, "0");
  const m = String(date.getMonth() + 1).padStart(2, "0");
  return `${d}/${m}/${date.getFullYear()}`;
}

/**
 * Format a date as "DD/MM/YYYY" for pre-filling the input prompt.
 */
function formatInputDate(date) {
  return formatDisplayDate(date);
}

/**
 * Parse a user-entered date string into a Date at midnight local time.
 * Accepts: DD/MM/YYYY  DD-MM-YYYY  DD.MM.YYYY  YYYY-MM-DD
 * Returns null on any parse failure or impossible date (e.g. 31 Feb).
 */
function parseInputDate(str) {
  if (!str) return null;
  str = str.trim();

  let d, m, y;
  let matched = false;

  // DD/MM/YYYY or DD-MM-YYYY or DD.MM.YYYY
  let match = str.match(/^(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{4})$/);
  if (match) {
    d = parseInt(match[1], 10);
    m = parseInt(match[2], 10) - 1;  // 0-based
    y = parseInt(match[3], 10);
    matched = true;
  }

  // YYYY-MM-DD (ISO format)
  if (!matched) {
    match = str.match(/^(\d{4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,2})$/);
    if (match) {
      y = parseInt(match[1], 10);
      m = parseInt(match[2], 10) - 1;
      d = parseInt(match[3], 10);
      matched = true;
    }
  }

  if (!matched) return null;

  const date = new Date(y, m, d);

  // Guard against impossible dates: 31 Feb, 30 Feb, etc.
  if (date.getFullYear() !== y || date.getMonth() !== m || date.getDate() !== d) {
    return null;
  }

  return date;
}
