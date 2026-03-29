/**
 * Validates that the script is running on an authorized spreadsheet.
 * Throws an error if the Spreadsheet ID does not match the allowed list.
 */
function validateSpreadsheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const allowedIds = ["1b4lysM80J2m72uiBlawFSU1K0a0Uoim2ZeWKNDmnj_w"];
  const allowedNames = ["Uxbridge Staff Hours"]; // Name as per context
  
  const currentId = ss.getId();
  if (allowedIds.indexOf(currentId) === -1) {
    throw new Error("Unauthorized Spreadsheet: This script is not authorized to run on this spreadsheet (ID: " + currentId + ").");
  }
}


// ============================================================
//  HOURS HIGHLIGHTER — Uxbridge Staff Hours Sheet
//  Google Apps Script
//
//  HOW TO DEPLOY:
//  1. Open Staff Hours spreadsheet → Extensions → Apps Script
//  2. Paste this entire file (replace any existing code)
//  3. Save the script
//  4. Insert a drawing/button on your sheet and assign
//     the function:  startAudit
//  5. Click the button whenever you want to run the audit
// ============================================================


// ─── CONFIG ─────────────────────────────────────────────────

const LP_IMPORT_SHEET  = "DataBase";  // Tab where IMPORTRANGE pulls LessonPlan_Calculated

const LP_COL_NAME      = 2;   // DataBase col B = Official Name
const LP_COL_DATE      = 3;   // DataBase col C = Date (YYYY-MM-DD)
const LP_COL_HOURS     = 4;   // DataBase col D = Hours

const SH_DATE_ROW      = 4;   // Row 4 = date headers in monthly sheets
const SH_HEADER_ROW    = 5;   // Row 5 = "FIRST NAME" header
const SH_DATA_START    = 6;   // Row 6 = first teacher row
const SH_NAME_COL      = 1;   // Col A = teacher full name
const SH_HOURS_START   = 6;   // Col F (index 6, 1-based) = first day column

const COLOR_OVER       = "#FFCDD2";   // Red — hours entered > lesson plan
const COLOR_NONE       = "#FFFFFF";   // White — no class scheduled or cell empty

// Month name to number
const MONTH_MAP = {
  JAN:1, FEB:2, MAR:3, APR:4, MAY:5,  JUN:6,
  JUL:7, AUG:8, SEP:9, OCT:10,NOV:11, DEC:12
};




// ─── SUMMARY GLOBALS — reset before each audit run ──────────────
// MONTH_TOTALS     : all scheduled-cell totals for teachers in the target month
// EXCEEDED_TEACHERS: set of teachers who have at least one exceeded cell
let MONTH_TOTALS      = {};
let EXCEEDED_TEACHERS = new Set();

// ─── BUTTON FUNCTION ─────────────────────────────────────────
// Assign this function to your "START AUDIT" button.

function startAudit() {
  validateSpreadsheet();
  const ss         = SpreadsheetApp.getActiveSpreadsheet();
  const allSheets  = ss.getSheets().filter(s => isMonthlySheet(s.getName()));

  if (allSheets.length === 0) {
    SpreadsheetApp.getUi().alert("No monthly sheets found.\nSheets must be named like: FEB 2026, MAR 2026");
    return;
  }

  // ── Detect target month sheet — always the previous completed month ─────────
  // e.g. today = Mar 18 2026 → target = FEB 2026
  const today    = new Date();
  const curYear  = today.getFullYear();
  const curMonth = today.getMonth() + 1;   // 1-based

  const MONTH_NAMES = ["JAN","FEB","MAR","APR","MAY","JUN",
                        "JUL","AUG","SEP","OCT","NOV","DEC"];

  // Always use the previous month (handles January → December of previous year)
  const prevMonth     = curMonth === 1 ? 12 : curMonth - 1;
  const prevYear      = curMonth === 1 ? curYear - 1 : curYear;
  const prevSheetName = MONTH_NAMES[prevMonth - 1] + " " + prevYear;

  // Find the target sheet — previous month only
  const allNames   = allSheets.map(s => s.getName().trim());
  const targetName = allNames.includes(prevSheetName) ? prevSheetName : null;

  if (!targetName) {
    SpreadsheetApp.getUi().alert(
      "Could not find sheet for " + curSheetName + " or " + prevSheetName + ".\n" +
      "Available sheets: " + allNames.join(", ")
    );
    return;
  }

  const targetSheet = ss.getSheetByName(targetName);
  Logger.log("Target sheet: " + targetName);

  // ── Reset globals and run highlight on ALL sheets (highlighting still covers all) ──
  MONTH_TOTALS      = {};
  EXCEEDED_TEACHERS = new Set();

  // Highlight every monthly sheet as before, but only populate
  // summary globals for the target month sheet
  allSheets.forEach(s => highlightSheet(s, s.getName().trim() === targetName));

  // ── Build summary message ─────────────────────────────────────────────────
  let message = "Audit Complete!\n\nExceeded Hours Summary of " + targetName + ":\n\n";

  if (EXCEEDED_TEACHERS.size === 0) {
    message += "No exceeded hours found.";
  } else {
    message += [...EXCEEDED_TEACHERS].map(name => {
      const t     = MONTH_TOTALS[name] || { expected: 0, entered: 0 };
      const extra = t.entered - t.expected;
      return (
        name + "\n" +
        "Expected: " + t.expected + "h | " +
        "Entered: "  + t.entered  + "h | " +
        "Extra: "    + extra      + "h"
      );
    }).join("\n\n");
  }

  SpreadsheetApp.getUi().alert(message);
}


// ─── CORE HIGHLIGHT FUNCTION ─────────────────────────────────

function highlightSheet(sheet, buildSummary) {
  const sheetName   = sheet.getName().trim();
  const trackSummary = buildSummary === true;   // only true for the target month sheet

  const lookup = buildLookup();
  if (!lookup) {
    Logger.log("Could not build lookup — DataBase sheet missing or empty.");
    return;
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < SH_DATA_START || lastCol < SH_HOURS_START) return;

  const dateRowVals = sheet
    .getRange(SH_DATE_ROW, SH_HOURS_START, 1, lastCol - SH_HOURS_START + 1)
    .getValues()[0];

  const colToDate = buildColToDate(dateRowVals, sheetName);
  if (Object.keys(colToDate).length === 0) {
    Logger.log(`No valid dates found for sheet "${sheetName}"`);
    return;
  }

  const numDataRows = lastRow - SH_DATA_START + 1;
  const numCols     = lastCol - SH_HOURS_START + 1;

  const nameVals  = sheet
    .getRange(SH_DATA_START, SH_NAME_COL, numDataRows, 1)
    .getValues();

  const hoursVals = sheet
    .getRange(SH_DATA_START, SH_HOURS_START, numDataRows, numCols)
    .getValues();

  // ── Build colour AND notes grids in the same loop ─────────────────────────
  const colours = [];
  const notes   = [];   // same dimensions as colours — "" clears existing notes

  for (let r = 0; r < numDataRows; r++) {
    const rowColours  = [];
    const rowNotes    = [];
    const teacherName = (nameVals[r][0] || "").toString().trim();

    for (let c = 0; c < numCols; c++) {
      const dateStr = colToDate[c];
      const entered = hoursVals[r][c];

      // No date mapped to this column — clear and move on
      if (!dateStr) {
        rowColours.push(COLOR_NONE);
        rowNotes.push("");
        continue;
      }

      const key      = teacherName + "_" + dateStr;
      const expected = lookup[key];

      // No class scheduled — clear and move on
      if (expected === undefined || expected === 0) {
        rowColours.push(COLOR_NONE);
        rowNotes.push("");
        continue;
      }

      const enteredNum = parseFloat(entered);

      if (!entered || isNaN(enteredNum) || enteredNum <= expected) {
        // Correct, empty, or under — no highlight, clear any old note
        rowColours.push(COLOR_NONE);
        rowNotes.push("");

        // Still accumulate totals for the target month (all scheduled cells count)
        if (trackSummary && teacherName && !isNaN(enteredNum)) {
          if (!MONTH_TOTALS[teacherName]) MONTH_TOTALS[teacherName] = { expected: 0, entered: 0 };
          MONTH_TOTALS[teacherName].expected += expected;
          MONTH_TOTALS[teacherName].entered  += enteredNum;
        }
      } else {
        // Over-reported — red + descriptive note
        const diff = enteredNum - expected;
        rowColours.push(COLOR_OVER);
        rowNotes.push(diff === 1 ? "1 hour extra" : `${diff} hours extra`);

        // Accumulate totals AND flag this teacher as exceeded
        if (trackSummary && teacherName) {
          if (!MONTH_TOTALS[teacherName]) MONTH_TOTALS[teacherName] = { expected: 0, entered: 0 };
          MONTH_TOTALS[teacherName].expected += expected;
          MONTH_TOTALS[teacherName].entered  += enteredNum;
          EXCEEDED_TEACHERS.add(teacherName);
        }
      }
    }

    colours.push(rowColours);
    notes.push(rowNotes);
  }

  // ── Write colours and notes in two batch calls ────────────────────────────
  const range = sheet.getRange(SH_DATA_START, SH_HOURS_START, numDataRows, numCols);
  range.setBackgrounds(colours);
  range.setNotes(notes);

  Logger.log(`Highlighted "${sheetName}" — ${numDataRows} teachers × ${numCols} days`);
}
// ─── BUILD LOOKUP TABLE ───────────────────────────────────────

function buildLookup() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(LP_IMPORT_SHEET);

  if (!sheet) {
    Logger.log("ERROR: DataBase sheet not found.");
    return null;
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};

  const data   = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  const lookup = {};

  for (const row of data) {
    const officialName = (row[LP_COL_NAME - 1] || "").toString().trim();
    const rawDate      =  row[LP_COL_DATE - 1];
    const hours        = parseFloat(row[LP_COL_HOURS - 1]);

    if (!officialName || !rawDate || isNaN(hours)) continue;

    let dateStr;
    if (rawDate instanceof Date) {
      dateStr = formatDate(rawDate);
    } else {
      dateStr = rawDate.toString().trim();
    }

    if (!dateStr) continue;

    const key   = officialName + "_" + dateStr;
    lookup[key] = (lookup[key] || 0) + hours;
  }

  Logger.log("Lookup built: " + Object.keys(lookup).length + " teacher-date entries");
  return lookup;
}


// ─── BUILD COL-OFFSET TO DATE MAPPING ────────────────────────

function buildColToDate(dateRowVals, sheetName) {
  const map = {};

  for (let i = 0; i < dateRowVals.length; i++) {
    const v = dateRowVals[i];
    if (v instanceof Date && !isNaN(v)) {
      map[i] = formatDate(v);
    }
  }

  const { year, month } = parseSheetMonth(sheetName);
  if (year && month) {
    const sampleDates = Object.values(map);
    const wrongMonth  = sampleDates.some(d => {
      const parts = d.split("-");
      return parseInt(parts[1]) !== month || parseInt(parts[0]) !== year;
    });

    if (wrongMonth || sampleDates.length === 0) {
      Logger.log("Row 4 stale in " + sheetName + " — inferring from sheet name");
      return inferDatesFromMonth(year, month, dateRowVals.length);
    }
  }

  return map;
}


// ─── INFER DATES FROM SHEET NAME ─────────────────────────────

function inferDatesFromMonth(year, month, maxCols) {
  const map         = {};
  const daysInMonth = new Date(year, month, 0).getDate();
  const count       = Math.min(daysInMonth, maxCols);

  for (let d = 1; d <= count; d++) {
    map[d - 1] = year + "-" + String(month).padStart(2,"0") + "-" + String(d).padStart(2,"0");
  }

  return map;
}


// ─── DIAGNOSTIC ───────────────────────────────────────────────

function diagnose() {
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const sheet  = ss.getSheetByName("MAR 2026");
  const lookup = buildLookup();

  if (!lookup) { Logger.log("Lookup is NULL — DataBase sheet not found"); return; }

  Logger.log("=== SAMPLE LOOKUP KEYS (first 5) ===");
  Object.keys(lookup).slice(0, 5).forEach(k => Logger.log("  LOOKUP: " + k + " = " + lookup[k]));

  const lastRow   = sheet.getLastRow();
  const lastCol   = sheet.getLastColumn();
  const dateVals  = sheet.getRange(SH_DATE_ROW, SH_HOURS_START, 1, lastCol - SH_HOURS_START + 1).getValues()[0];
  const colToDate = buildColToDate(dateVals, "MAR 2026");

  Logger.log("=== FIRST 3 DATES FROM ROW 4 ===");
  [0,1,2].forEach(i => Logger.log("  col offset " + i + " -> " + colToDate[i]));

  const nameVals  = sheet.getRange(SH_DATA_START, SH_NAME_COL, 10, 1).getValues();
  const hoursVals = sheet.getRange(SH_DATA_START, SH_HOURS_START, 10, lastCol - SH_HOURS_START + 1).getValues();

  Logger.log("=== FIRST 5 TEACHER KEYS ===");
  for (let r = 0; r < 5; r++) {
    const name = (nameVals[r][0] || "").toString().trim();
    if (!name) continue;
    for (let c = 0; c < hoursVals[r].length; c++) {
      const hrs = parseFloat(hoursVals[r][c]);
      if (!isNaN(hrs) && hrs > 0) {
        const key      = name + "_" + colToDate[c];
        const expected = lookup[key];
        Logger.log("  STAFF KEY: [" + key + "] -> entered=" + hrs + " | lookup=" + (expected !== undefined ? expected : "NOT FOUND"));
        break;
      }
    }
  }
}


// ─── UTILITIES ───────────────────────────────────────────────

function isMonthlySheet(name) {
  return /^[A-Za-z]{3}\s+\d{4}$/.test(name.trim());
}

function parseSheetMonth(sheetName) {
  const parts = sheetName.trim().toUpperCase().split(/\s+/);
  if (parts.length < 2) return {};
  const month = MONTH_MAP[parts[0].substring(0, 3)];
  const year  = parseInt(parts[1]);
  return (month && !isNaN(year)) ? { year, month } : {};
}

function formatDate(date) {
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, "0");
  const d = String(date.getDate()).padStart(2, "0");
  return y + "-" + m + "-" + d;
}