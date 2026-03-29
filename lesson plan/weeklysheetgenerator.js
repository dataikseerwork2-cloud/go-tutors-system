// ============================================================
//  WEEKLY LESSON PLAN SHEET GENERATOR — Uxbridge
//  Google Apps Script
//
//  HOW TO DEPLOY:
//  1. Open Lesson Plan spreadsheet → Extensions → Apps Script
//  2. Paste this entire file
//  3. Save and close the editor
//  4. Reopen the spreadsheet — "Create Week" menu appears
//  5. Click Create Week → Generate New Week Sheet
// ============================================================


// ─── CONFIG ──────────────────────────────────────────────────────────────────

const TEMPLATE_NAME   = "TEMPLATE";    // Exact name of the hidden template sheet
const WEEK_START_CELL = "B2";          // Cell containing week start date in each sheet

// Sheets to always skip when scanning for the latest week date
const SKIP_SHEETS = new Set([
  "TEMPLATE", "HOME", "Helper", "Data", "Feedback Meetings",
  "Register Summary ", "STUDENTS", "Student Summary", "Year & Exam"
]);

// Columns to clear in data rows (cols B–Z = 2–26, covers all visible slot areas)
const CLEAR_START_COL = 2;   // col B
const CLEAR_END_COL   = 26;  // col Z

// Data rows start here and run to the last used row
const DATA_START_ROW  = 12;

// Row 10 contains time slot headers — clear these too (cols B–Z only)
const TIME_ROW        = 10;




// ─── MASTER FUNCTION ─────────────────────────────────────────────────────────

function generateWeekSheet() {
  // Validate authorization before proceeding (ensures active SS is in registry)
  gs_RobustValidateSpreadsheet();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();

  // ── Step 1: Find the latest valid week start date ─────────────────────────
  const lastDate = getLatestWeekDate(ss);
  Logger.log("Latest week date found: " + (lastDate ? lastDate.toDateString() : "none"));

  // ── Step 2: Calculate suggested next Monday ───────────────────────────────
  const suggestedDate = lastDate ? getNextMonday(lastDate) : getThisOrNextMonday(new Date());
  Logger.log("Suggested next Monday: " + suggestedDate.toDateString());

  // ── Step 3 & 4: Prompt user and validate date ─────────────────────────────
  const inputDate = promptForDate(ui, suggestedDate, lastDate);
  if (!inputDate) return;   // User cancelled or gave up

  // ── Step 5: Check for skipped weeks ──────────────────────────────────────
  if (lastDate) {
    const diffWeeks = Math.round((inputDate - lastDate) / (7 * 24 * 60 * 60 * 1000));
    if (diffWeeks > 1) {
      const skipped = diffWeeks - 1;
      const confirm = ui.alert(
        "Skipped Week Warning",
        `You are skipping ${skipped} week${skipped > 1 ? "s" : ""}.\n\n` +
        `Last sheet: ${formatSheetDate(lastDate)}\n` +
        `New sheet:  ${formatSheetDate(inputDate)}\n\n` +
        "Do you want to continue?",
        ui.ButtonSet.YES_NO
      );
      if (confirm !== ui.Button.YES) {
        ui.alert("Cancelled", "Sheet creation was cancelled.", ui.ButtonSet.OK);
        return;
      }
    }
  }

  // ── Step 6: Find and validate the TEMPLATE sheet ─────────────────────────
  const template = ss.getSheetByName(TEMPLATE_NAME);
  if (!template) {
    ui.alert(
      "Template Missing",
      `Could not find a sheet named "${TEMPLATE_NAME}".\n` +
      "Please create a hidden template sheet and try again.",
      ui.ButtonSet.OK
    );
    return;
  }

  // ── Step 7: Check for duplicate sheet name ────────────────────────────────
  const newSheetName = buildSheetName(inputDate);
  if (ss.getSheetByName(newSheetName)) {
    ui.alert(
      "Duplicate Sheet",
      `A sheet named "${newSheetName}" already exists.\n` +
      "Please choose a different week or delete the existing sheet.",
      ui.ButtonSet.OK
    );
    return;
  }

  // ── Step 6 (execute): Copy template ──────────────────────────────────────
  let newSheet;
  try {
    newSheet = template.copyTo(ss);
  } catch (err) {
    ui.alert("Error", "Failed to copy template: " + err.message, ui.ButtonSet.OK);
    return;
  }

  // ── Step 7 (execute): Rename new sheet ───────────────────────────────────
  newSheet.setName(newSheetName);

  // Move to end (after all existing sheets)
  ss.moveActiveSheet(ss.getNumSheets());
  // Ensure it's visible
  newSheet.showSheet();

  // ── Step 8: Write week start date into B2 ────────────────────────────────
  //    B2:C2 is a merged cell — write to the top-left cell of the merge (B2)
  //    We use setValue on B2 directly and format it as a date.
  const b2 = newSheet.getRange(WEEK_START_CELL);
  b2.setValue(inputDate);
  b2.setNumberFormat("dd/mm/yyyy");

  // ── Step 9: Clear only input data — preserve formulas and formatting ──────
  clearInputData(newSheet);

  // ── Step 10: Activate new sheet ──────────────────────────────────────────
  ss.setActiveSheet(newSheet);

  Logger.log(`Sheet "${newSheetName}" created successfully.`);
  ui.alert(
    "Success",
    `Week sheet created:\n\n"${newSheetName}"\n\nWeek starts: ${formatDisplayDate(inputDate)}`,
    ui.ButtonSet.OK
  );
}


// ─── STEP 1 — GET LATEST WEEK DATE ───────────────────────────────────────────
//
//  Iterates all sheets, reads B2, returns the most recent valid Date.
//  Returns null if no valid date is found.

function getLatestWeekDate(ss) {
  let latest = null;

  for (const sheet of ss.getSheets()) {
    const name = sheet.getName().trim();
    if (SKIP_SHEETS.has(name)) continue;

    try {
      const val = sheet.getRange(WEEK_START_CELL).getValue();
      if (!(val instanceof Date) || isNaN(val.getTime())) continue;
      if (!latest || val > latest) latest = val;
    } catch (e) {
      // Sheet may be protected or inaccessible — skip silently
      Logger.log(`Could not read ${WEEK_START_CELL} from "${name}": ${e.message}`);
    }
  }

  return latest;
}


// ─── STEP 3 & 4 — PROMPT AND VALIDATE ───────────────────────────────────────
//
//  Shows the user a prompt with the suggested Monday pre-filled.
//  Loops until a valid Monday date is entered or the user cancels.
//  Returns a Date object or null if cancelled.

function promptForDate(ui, suggestedDate, lastDate) {
  const suggested = formatInputDate(suggestedDate);

  // Build hint text showing the last known sheet
  const hint = lastDate
    ? `Last sheet starts: ${formatDisplayDate(lastDate)}\nSuggested next Monday: ${suggested}`
    : `No previous sheets found.\nSuggested: ${suggested}`;

  let attempts = 0;
  const MAX_ATTEMPTS = 5;

  while (attempts < MAX_ATTEMPTS) {
    const response = ui.prompt(
      "Enter Week Start Date",
      `${hint}\n\nEnter date as DD/MM/YYYY (must be a Monday):`,
      ui.ButtonSet.OK_CANCEL
    );

    // User clicked Cancel
    if (response.getSelectedButton() === ui.Button.CANCEL) {
      Logger.log("User cancelled date input.");
      return null;
    }

    const rawInput = response.getResponseText().trim();

    // Empty input — re-prompt
    if (!rawInput) {
      ui.alert("Input Required", "Please enter a date or click Cancel to abort.", ui.ButtonSet.OK);
      attempts++;
      continue;
    }

    // Parse the date
    const parsed = parseInputDate(rawInput);
    if (!parsed) {
      ui.alert(
        "Invalid Date",
        `"${rawInput}" is not a recognised date.\n\nPlease use DD/MM/YYYY format.\nExample: ${suggested}`,
        ui.ButtonSet.OK
      );
      attempts++;
      continue;
    }

    // Must be a Monday (getDay() === 1)
    if (parsed.getDay() !== 1) {
      const dayName = ["Sunday","Monday","Tuesday","Wednesday","Thursday","Friday","Saturday"][parsed.getDay()];
      ui.alert(
        "Not a Monday",
        `${formatDisplayDate(parsed)} is a ${dayName}.\n\nWeek sheets must start on a Monday.\nPlease enter a Monday date.`,
        ui.ButtonSet.OK
      );
      attempts++;
      continue;
    }

    return parsed;
  }

  // Exhausted attempts
  ui.alert("Too Many Attempts", "Date entry failed after 5 attempts. Please try again.", ui.ButtonSet.OK);
  return null;
}


// ─── STEP 9 — CLEAR INPUT DATA ───────────────────────────────────────────────
//
//  Clears ONLY the content of teacher name cells and student data cells.
//  Preserves: formulas, formatting, data validation, conditional formatting.
//
//  What gets cleared:
//    - Row 10 cols B–Z (time slot values)
//    - Rows 12+ cols B–Z (teacher + student data blocks)
//
//  What is NEVER cleared:
//    - Rows 1–9  (structure, headers, day labels)
//    - Row 11    (sub-header row: Teacher, Student Name, Subject, etc.)
//    - Formulas  (.clearContent() only removes values, not formulas?
//                 No — clearContent() DOES clear formulas too.
//                 We must use a cell-by-cell check to preserve formulas.)

function clearInputData(sheet) {
  const lastRow = sheet.getLastRow();
  const numCols = CLEAR_END_COL - CLEAR_START_COL + 1;

  // ── Build list of ranges to clear ────────────────────────────────────────
  // We read all values and formulas first, then only clear non-formula cells.
  // This preserves auto-calculated cells (COUNTA, IF formulas etc.)

  // Clear row 10 (time slots) — but only non-formula cells
  clearNonFormulaCells(sheet, TIME_ROW, CLEAR_START_COL, 1, numCols);

  // Clear data rows from row 12 onwards
  if (lastRow >= DATA_START_ROW) {
    const dataRows = lastRow - DATA_START_ROW + 1;
    clearNonFormulaCells(sheet, DATA_START_ROW, CLEAR_START_COL, dataRows, numCols);
  }

  Logger.log(`Cleared input data on "${sheet.getName()}" — rows ${TIME_ROW} and ${DATA_START_ROW}–${lastRow}`);
}


// ─── HELPER — CLEAR NON-FORMULA CELLS ────────────────────────────────────────
//
//  Reads formulas in the given range and sets only non-formula cells to "".
//  This is the correct way to "clear content but keep formulas" in Apps Script.

function clearNonFormulaCells(sheet, startRow, startCol, numRows, numCols) {
  const range    = sheet.getRange(startRow, startCol, numRows, numCols);
  const formulas = range.getFormulas();   // 2D array — "" if plain value
  const values   = range.getValues();     // 2D array of current values

  // Build a replacement 2D array: blank out non-formula cells, keep formula cells as-is
  const newValues = [];
  for (let r = 0; r < numRows; r++) {
    const row = [];
    for (let c = 0; c < numCols; c++) {
      // If there's a formula in this cell, leave it unchanged (don't touch it)
      // If it's a plain value, blank it out
      row.push(formulas[r][c] ? values[r][c] : "");
    }
    newValues.push(row);
  }

  // Only write cells that need to be blanked — build non-formula cell list
  // For performance, batch-set the entire range then restore formulas
  range.setValues(newValues);

  // Re-apply formulas that were overwritten (setValues wipes formula strings)
  for (let r = 0; r < numRows; r++) {
    for (let c = 0; c < numCols; c++) {
      if (formulas[r][c]) {
        sheet.getRange(startRow + r, startCol + c).setFormula(formulas[r][c]);
      }
    }
  }
}


// ─── UTILITIES ───────────────────────────────────────────────────────────────

/**
 * Given a Monday, builds the sheet name: "DD/MM - DD/MM"
 * e.g. 2026-03-02 → "02/03 - 08/03"
 */
function buildSheetName(monday) {
  const endDate = new Date(monday);
  endDate.setDate(monday.getDate() + 6);
  return formatSheetDate(monday) + " - " + formatSheetDate(endDate);
}

/**
 * Format a date as "DD/MM" for sheet names.
 */
function formatSheetDate(date) {
  const d = String(date.getDate()).padStart(2, "0");
  const m = String(date.getMonth() + 1).padStart(2, "0");
  return `${d}/${m}`;
}

/**
 * Format a date as "DD/MM/YYYY" for display in prompts and alerts.
 */
function formatDisplayDate(date) {
  const d = String(date.getDate()).padStart(2, "0");
  const m = String(date.getMonth() + 1).padStart(2, "0");
  const y = date.getFullYear();
  return `${d}/${m}/${y}`;
}

/**
 * Format a date as "DD/MM/YYYY" for pre-filling the input prompt.
 */
function formatInputDate(date) {
  return formatDisplayDate(date);
}

/**
 * Parse a user-entered date string.
 * Accepts: DD/MM/YYYY  DD-MM-YYYY  DD.MM.YYYY  YYYY-MM-DD
 * Returns a Date at midnight local time, or null on failure.
 */
function parseInputDate(str) {
  if (!str) return null;
  str = str.trim();

  let d, m, y;

  // DD/MM/YYYY or DD-MM-YYYY or DD.MM.YYYY
  let match = str.match(/^(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{4})$/);
  if (match) {
    d = parseInt(match[1], 10);
    m = parseInt(match[2], 10) - 1;   // 0-based month
    y = parseInt(match[3], 10);
  }

  // YYYY-MM-DD (ISO)
  if (!match) {
    match = str.match(/^(\d{4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,2})$/);
    if (match) {
      y = parseInt(match[1], 10);
      m = parseInt(match[2], 10) - 1;
      d = parseInt(match[3], 10);
    }
  }

  if (!match) return null;

  const date = new Date(y, m, d);
  // Validate: constructed date must match inputs (rejects e.g. 31/02)
  if (date.getFullYear() !== y || date.getMonth() !== m || date.getDate() !== d) {
    return null;
  }

  return date;
}

/**
 * Given any date, return the following Monday.
 * If the date IS a Monday, return the Monday 7 days later.
 */
function getNextMonday(date) {
  const d = new Date(date);
  const day = d.getDay();   // 0=Sun, 1=Mon, ..., 6=Sat
  const daysUntilNextMonday = day === 1 ? 7 : (8 - day) % 7;
  d.setDate(d.getDate() + daysUntilNextMonday);
  d.setHours(0, 0, 0, 0);
  return d;
}

/**
 * Given today's date, return today if it's Monday, otherwise the next Monday.
 * Used as fallback when there are no existing sheets.
 */
function getThisOrNextMonday(date) {
  const d = new Date(date);
  d.setHours(0, 0, 0, 0);
  const day = d.getDay();
  if (day === 1) return d;
  const daysUntil = day === 0 ? 1 : (8 - day) % 7;
  d.setDate(d.getDate() + daysUntil);
  return d;
}