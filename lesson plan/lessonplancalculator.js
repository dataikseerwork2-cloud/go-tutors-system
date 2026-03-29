
// ============================================================
//  LESSON PLAN HOURS CALCULATOR — Uxbridge
//  Google Apps Script  |  Lesson Plan processing only
//
//  HOW TO DEPLOY:
//  1. Open the Lesson Plan spreadsheet
//  2. Extensions → Apps Script → paste this file
//  3. Fill in the two IDs in CONFIG below
//  4. Run validateLessonPlan() once to grant permissions
//  5. A "Calculate Hours" menu appears in the menu bar
// ============================================================


// ─── CONFIG  ────────────────────────────────────────────────────────────────

const CONFIG = {
  // IDs are now resolved dynamically at runtime via Validation.js branch mapping.
  // There is no need to manually enter IDs here.
  LESSON_PLAN_ID    : null, 
  STAFF_HOURS_ID    : null, 

  OUTPUT_SHEET      : "LessonPlan_Calculated",

  DAY_ROW           : 7,
  TIME_ROW          : 10,
  SUBHEADER_ROW     : 11,   // Row 11 = sub-header row (Teacher, Add No., Exceptional Slot, ...)
  DATA_START_ROW    : 12,
  BLOCK_SIZE        : 10,
  SCHEDULE_LAST_COL : 91,

  SKIP_SHEETS : new Set([
    "HOME", "Helper", "Data", "Feedback Meetings",
    "Register Summary ", "STUDENTS", "Student Summary", "Year & Exam"
  ]),
};


// ─── MENU ───────────────────────────────────────────────────────────────────
//
//  Creates "Calculate Hours" in the spreadsheet menu bar automatically
//  every time the file is opened.

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Calculate Hours")
    .addItem("Run Calculation", "validateLessonPlan")
    .addToUi();
}


function validateLessonPlan() {
  // ── DYNAMIC ID RESOLUTION ──
  // 1. Identify active Lesson Plan
  CONFIG.LESSON_PLAN_ID = SpreadsheetApp.getActiveSpreadsheet().getId();
  
  // 2. Fetch the primary authorized Staff Hours ID from the list
  CONFIG.STAFF_HOURS_ID = gs_GetAuthorizedStaffHoursId();

  // 3. Validate authorization
  gs_RobustValidateSpreadsheet(); 
  gs_RobustValidateId(CONFIG.STAFF_HOURS_ID, "STAFF_HOURS");

  try {
    Logger.log("========================================");
    Logger.log(" Lesson Plan Calculation — START");
    Logger.log("========================================");

    const t0 = Date.now();

    const directory = loadTeacherDirectory();
    const records   = parseLessonPlan(directory);
    const table     = buildAggregatedTable(records);
    writeOutputSheet(table);

    const elapsed = ((Date.now() - t0) / 1000).toFixed(1);
    Logger.log(`Done in ${elapsed}s — ${table.size} unique teacher-date entries written.`);

  } catch (err) {
    Logger.log("FATAL ERROR: " + err.message + "\n" + err.stack);
    throw err;
  }
}


// ─── STEP 1 — LOAD TEACHER DIRECTORY ────────────────────────────────────────
//
//  Reads the DATA sheet from the Staff Hours spreadsheet.
//
//  AUTOMATION CONTROL FILTER:
//  The DATA sheet has a header row containing "Tutor's Name" and
//  "Automation Control" columns. The script scans ALL rows to find
//  whichever row contains those headers (row 1 may be blank — this is
//  handled automatically). Only teachers with "YES" in the Automation
//  Control column are added to the directory. All others are excluded.
//
//  If the "Automation Control" column cannot be found at all, the script
//  falls back to including all teachers (safe backwards-compatible default).
//
//  Returns: { normalizedKey → "Official Full Name", ... }
//  Every individual word is also indexed as a shorthand key so that
//  "Armani" in the lesson plan resolves to "Armani Oomerjee".

function loadTeacherDirectory() {

  const ss    = gs_OpenAuthorizedSpreadsheet(CONFIG.STAFF_HOURS_ID, "STAFF_HOURS");
  const sheet = ss.getSheetByName("DATA");

  if (!sheet) {
    Logger.log("WARNING: DATA sheet not found. Continuing without name validation.");
    return {};
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return {};

  // ── Read entire sheet in one batch ───────────────────────────────────────
  const allRows = sheet.getRange(1, 1, lastRow, lastCol).getValues();

  // ── Scan every row to find the header row ────────────────────────────────
  //
  //  The DATA sheet header may not be in row 1 (row 1 is sometimes blank).
  //  We scan each row looking for a cell that contains "Automation Control".
  //  The first row where we find it becomes the header row.
  //  Data rows are everything below it.

  let headerRowIndex = -1;   // 0-based index into allRows
  let autoCtrlCol    = -1;   // 0-based column index of "Automation Control"
  let nameCol        = -1;   // 0-based column index of teacher name column

  for (let r = 0; r < allRows.length; r++) {
    const row = allRows[r];
    for (let c = 0; c < row.length; c++) {
      const cellVal = (row[c] || "").toString().trim().toLowerCase();
      if (cellVal === "automation control") {
        headerRowIndex = r;
        autoCtrlCol    = c;
        break;
      }
    }
    if (headerRowIndex !== -1) break;
  }

  if (autoCtrlCol === -1) {
    // Header not found — fall back to including all teachers
    Logger.log("INFO: 'Automation Control' header not found — including all teachers.");
  } else {
    Logger.log(`INFO: Header found at row ${headerRowIndex + 1}, 'Automation Control' at col ${autoCtrlCol + 1}.`);

    // Find the teacher name column in the same header row
    // (look for a cell containing "name" to be flexible)
    const headerRow = allRows[headerRowIndex];
    for (let c = 0; c < headerRow.length; c++) {
      const cellVal = (headerRow[c] || "").toString().trim().toLowerCase();
      if (cellVal.includes("name")) {
        nameCol = c;
        break;
      }
    }
    Logger.log(`INFO: Teacher name column at col ${nameCol + 1}.`);
  }

  // ── Process data rows (everything after the header row) ──────────────────
  const dataStartIndex = headerRowIndex === -1 ? 0 : headerRowIndex + 1;
  const directory      = {};
  let   includedCount  = 0;
  let   skippedCount   = 0;

  for (let r = dataStartIndex; r < allRows.length; r++) {
    const row = allRows[r];

    // Read teacher name — use detected nameCol, fall back to col B (index 1)
    const colToRead = nameCol !== -1 ? nameCol : 1;
    const rawName   = row[colToRead];
    if (!rawName || typeof rawName !== "string") continue;

    const official = rawName.trim().replace(/\s{2,}/g, " ");

    // Skip blank cells and the header placeholder text
    if (!official) continue;
    const officialLower = official.toLowerCase();
    if (
      officialLower.includes("tutor") ||
      officialLower.includes("name") ||
      officialLower === "automation control"
    ) continue;

    // ── Apply Automation Control filter ──────────────────────────────────
    if (autoCtrlCol !== -1) {
      const controlValue = (row[autoCtrlCol] || "").toString().trim().toUpperCase();
      if (controlValue !== "YES") {
        skippedCount++;
        Logger.log(`Excluded (Automation Control = "${controlValue}"): "${official}"`);
        continue;
      }
    }

    // ── Index this teacher in the directory ──────────────────────────────
    const normFull = normalise(official);
    directory[normFull] = official;

    for (const word of normFull.split(" ")) {
      if (word.length > 1 && !(word in directory)) {
        directory[word] = official;
      }
    }

    includedCount++;
  }

  Logger.log(
    `Teacher directory: ${includedCount} included, ${skippedCount} excluded. ` +
    `${Object.keys(directory).length} lookup keys total.`
  );

  return directory;
}


// ─── STEP 2 — PARSE LESSON PLAN ─────────────────────────────────────────────
//
//  Loops through all weekly schedule sheets and collects teacher-slot records.
//  Teachers that could NOT be resolved against the directory (i.e. they are
//  not in the DATA sheet or have Automation Control ≠ Yes) are SKIPPED
//  entirely — they produce no records and appear nowhere in the output.

function parseLessonPlan(directory) {

  const lpSS    = gs_OpenAuthorizedSpreadsheet(CONFIG.LESSON_PLAN_ID, "LESSON_PLAN");
  const sheets  = lpSS.getSheets();
  const records = [];

  for (const sheet of sheets) {
    const sheetName = sheet.getName().trim();

    if (CONFIG.SKIP_SHEETS.has(sheetName)) continue;
    if (!/\d/.test(sheetName)) continue;

    const weekStart = sheet.getRange(2, 2).getValue();
    if (!(weekStart instanceof Date) || isNaN(weekStart.getTime())) {
      Logger.log(`Skipping "${sheetName}" — B2 is not a valid date.`);
      continue;
    }
    const monday = stripTime(weekStart);

    const lastCol = Math.min(sheet.getLastColumn(), CONFIG.SCHEDULE_LAST_COL);
    const lastRow = sheet.getLastRow();
    if (lastCol < 2 || lastRow < CONFIG.DATA_START_ROW) continue;

    // Read up to SUBHEADER_ROW so we get day names (row 7),
    // time ranges (row 10) AND sub-headers (row 11) in one batch call.
    const headerBatch = sheet
      .getRange(1, 1, CONFIG.SUBHEADER_ROW, lastCol)
      .getValues();

    const dayRow       = headerBatch[CONFIG.DAY_ROW       - 1];
    const timeRow      = headerBatch[CONFIG.TIME_ROW      - 1];
    const subheaderRow = headerBatch[CONFIG.SUBHEADER_ROW - 1];   // row 11

    const slots = detectSlots(dayRow, timeRow, subheaderRow, monday);
    if (slots.length === 0) continue;

    const dataRowCount = lastRow - CONFIG.DATA_START_ROW + 1;
    const data = sheet
      .getRange(CONFIG.DATA_START_ROW, 1, dataRowCount, lastCol)
      .getValues();

    for (const slot of slots) {
      const colIdx = slot.colIndex;

      for (
        let blockStart = 0;
        blockStart < data.length;
        blockStart += CONFIG.BLOCK_SIZE
      ) {
        // ── STEP 1 — Aggregate full block text ──────────────────────────────
        //    Combines all cells in this teacher's block (BLOCK_SIZE rows) into
        //    one string. This handles:
        //      • Single-line:  "Armani (5:30 pm - 7:00 pm)"
        //      • Multi-line cell (Alt+Enter): "Armani\n(5:30 pm - 7:00 pm)"
        //      • Time in next row: row0="Armani", row1="(5:30 pm - 7:00 pm)"
        let combinedText = "";
        for (let r = blockStart; r < blockStart + CONFIG.BLOCK_SIZE && r < data.length; r++) {
          const cell = data[r][colIdx];
          if (cell && typeof cell === "string") {
            combinedText += " " + cell;
          }
        }

        const trimmed = combinedText
          .replace(/[\n\r]+/g, " ")
          .replace(/\s{2,}/g, " ")
          .trim();

        if (!trimmed || trimmed.toLowerCase() === "teacher") continue;

        // ── STEP 2 — Resolve custom time: two sources, one priority order ─────
        //
        //    Priority 1 — "Exceptional Slot" column (new sheets):
        //      The sub-header row of each slot section may contain a column
        //      labelled "Exceptional Slot". If that cell has a value for this
        //      teacher block, it is used as the custom time range.
        //
        //    Priority 2 — Parentheses in teacher name (legacy sheets):
        //      Older sheets encode the override as "Armani (5:30 pm - 7:00 pm)".
        //      This path is unchanged and still works for all existing sheets.
        //
        //    If neither source provides a value, slot.hours is used unchanged.
        let cleanName     = trimmed;
        let customTimeStr = null;

        // Priority 1: Exceptional Slot column
        if (slot.exColIdx !== null) {
          const exCell = data[blockStart][slot.exColIdx];
          if (exCell && typeof exCell === "string" && exCell.trim()) {
            customTimeStr = exCell.trim();
            // cleanName stays as trimmed — no parens to strip from teacher name
          }
        }

        // Priority 2: parentheses in teacher name (legacy — only if column not used)
        if (!customTimeStr) {
          const parenMatch = trimmed.match(/\(\s*([\d:.\sapmAPM\-\u2013]+)\s*\)/);
          if (parenMatch) {
            customTimeStr = parenMatch[1].trim();
            cleanName     = trimmed.replace(parenMatch[0], "").trim();
          }
        }

        const teacherNorm = normalise(cleanName);
        const official    = resolveTeacher(teacherNorm, directory);

        // ── Skip teachers not in directory (excluded or unknown) ──────────
        if (!official) continue;

        // ── STEP 3 — Apply custom hours override safely ───────────────────
        //    Only overrides when custom time parses successfully AND differs
        //    from the slot hours (avoids no-op overrides being logged).
        let hours = slot.hours;
        if (customTimeStr) {
          const customHours = parseCustomHours(customTimeStr);
          if (customHours > 0 && Math.abs(customHours - slot.hours) > 0.01) {
            hours = customHours;
            Logger.log(
              `Override applied → ${official} | ${formatDate(slot.date)} | ` +
              `Slot: ${slot.hours}h → Custom: ${customHours}h`
            );
          }
        }

        records.push({
          teacherRaw  : trimmed,
          teacherNorm : teacherNorm,
          official    : official,
          date        : slot.date,
          hours       : hours,
          slotLabel   : slot.label,
          sheetName   : sheetName,
        });
      }
    }

    Logger.log(`Parsed "${sheetName}" → ${slots.length} slots, ${records.length} total records so far.`);
  }

  return records;
}


// ─── HELPER — DETECT SLOT DEFINITIONS ───────────────────────────────────────

function detectSlots(dayRow, timeRow, subheaderRow, monday) {
  const DAY_OFFSETS = {
    MONDAY: 0, TUESDAY: 1, WEDNESDAY: 2, THURSDAY: 3,
    FRIDAY: 4, SATURDAY: 5, SUNDAY: 6,
  };

  const slots = [];
  let currentDayOffset = null;
  let currentDayName   = "";

  for (let c = 0; c < dayRow.length; c++) {

    const dayCell = dayRow[c];
    if (dayCell && typeof dayCell === "string") {
      const upper = dayCell.trim().toUpperCase();
      for (const [day, offset] of Object.entries(DAY_OFFSETS)) {
        if (upper.includes(day)) {
          currentDayName   = day;
          currentDayOffset = offset;
          break;
        }
      }
    }

    const timeCell = timeRow[c];
    if (!timeCell || typeof timeCell !== "string") continue;
    if (currentDayOffset === null) continue;

    const hours = parseSlotHours(timeCell);
    if (hours <= 0) continue;

    const slotDate = new Date(monday);
    slotDate.setDate(monday.getDate() + currentDayOffset);

    // ── Find "Exceptional Slot" column within this slot's sub-header row ──
    //    Scan up to 15 columns to the right of the Teacher column (col c).
    //    This stays within the slot's own section and never bleeds into
    //    the next slot's headers. Returns null if the column doesn't exist
    //    (old sheets) — the parentheses fallback will handle those.
    let exColIdx = null;
    if (subheaderRow) {
      const scanLimit = Math.min(c + 15, subheaderRow.length);
      for (let sc = c; sc < scanLimit; sc++) {
        const hdr = (subheaderRow[sc] || "").toString().trim().toLowerCase();
        if (hdr === "exceptional slot") {
          exColIdx = sc;
          break;
        }
      }
    }

    slots.push({
      colIndex : c,
      exColIdx : exColIdx,   // null = not present → use parentheses fallback
      date     : stripTime(slotDate),
      hours    : hours,
      label    : `${currentDayName} — ${timeCell.trim()}`,
    });
  }

  return slots;
}


// ─── STEP 3 — BUILD AGGREGATED TABLE ────────────────────────────────────────
//
//  Sums hours per (teacher + date) pair.
//  Returns a Map: "teacherNorm__YYYY-MM-DD" → { teacherNorm, official, date, hours }

function buildAggregatedTable(records) {

  const table = new Map();

  for (const rec of records) {
    const key = `${rec.teacherNorm}__${formatDate(rec.date)}`;

    if (table.has(key)) {
      table.get(key).hours += rec.hours;
    } else {
      table.set(key, {
        teacherNorm : rec.teacherNorm,
        official    : rec.official,
        date        : rec.date,
        hours       : rec.hours,
      });
    }
  }

  Logger.log(`Aggregated table: ${table.size} unique teacher-date pairs.`);
  return table;
}


// ─── STEP 4 — WRITE OUTPUT SHEET ────────────────────────────────────────────
//
//  Creates (or replaces) LessonPlan_Calculated in the Lesson Plan spreadsheet.
//
//  Columns:
//    A  Teacher (Normalized)
//    B  Official Name
//    C  Date  (YYYY-MM-DD)
//    D  Hours (from Lesson Plan)
//
//  All rows use uniform styling — no special colouring for any teacher.
//  The output only contains teachers with Automation Control = Yes, so
//  there is no need to flag or style "unknown" entries.

function writeOutputSheet(table) {

  const ss    = gs_OpenAuthorizedSpreadsheet(CONFIG.LESSON_PLAN_ID, "LESSON_PLAN");
  let   sheet = ss.getSheetByName(CONFIG.OUTPUT_SHEET);

  if (sheet) {
    sheet.clearContents();
    sheet.clearFormats();
  } else {
    sheet = ss.insertSheet(CONFIG.OUTPUT_SHEET);
    ss.setActiveSheet(sheet);
    ss.moveActiveSheet(ss.getNumSheets());
  }

  // ── Sort by official name → date ─────────────────────────────────────────
  const entries = [...table.values()].sort((a, b) => {
    const nameCmp = a.official.localeCompare(b.official, undefined, { sensitivity: "base" });
    return nameCmp !== 0 ? nameCmp : a.date - b.date;
  });

  // ── Build data rows ───────────────────────────────────────────────────────
  const HEADER = [
    ["Teacher (Normalized)", "Official Name", "Date", "Hours (from Lesson Plan)"]
  ];

  // Clean output — no ⚠️ prefix, no conditional styling, just the data
  const rows = entries.map(e => [
    e.teacherNorm,
    e.official,
    formatDate(e.date),
    e.hours,
  ]);

  // ── Write everything in one batch API call ────────────────────────────────
  const allData = HEADER.concat(rows);
  sheet.getRange(1, 1, allData.length, 4).setValues(allData);

  // ── Formatting ────────────────────────────────────────────────────────────

  // Header row
  sheet.getRange(1, 1, 1, 4)
    .setBackground("#1565C0")
    .setFontColor("#FFFFFF")
    .setFontWeight("bold")
    .setHorizontalAlignment("center");

  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(2);

  // Column widths
  sheet.setColumnWidth(1, 180);
  sheet.setColumnWidth(2, 220);
  sheet.setColumnWidth(3, 110);
  sheet.setColumnWidth(4, 160);

  // Centre-align Date and Hours columns
  if (rows.length > 0) {
    sheet.getRange(2, 3, rows.length, 2).setHorizontalAlignment("center");

    // Uniform row banding — same style for every row, no exceptions
    sheet.getRange(2, 1, rows.length, 4)
      .applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, false, false);
  }

  Logger.log(`Output sheet "${CONFIG.OUTPUT_SHEET}" written: ${rows.length} rows.`);
}


// ─── UTILITY FUNCTIONS ───────────────────────────────────────────────────────

/**
 * parseCustomHours(timeStr)
 *
 * Parses a time range extracted from inside parentheses in a teacher cell.
 * Handles flexible formats:
 *   "5:30 pm - 7:00 pm"     → 1.5
 *   "5:30-7:00 PM"          → 1.5
 *   "5:30 – 7:00 pm"        → 1.5  (en-dash)
 *   "6:00 pm - 7:00 pm"     → 1.0
 *
 * Key difference from parseSlotHours:
 *   Both times are typically in the same AM/PM period, so if PM is detected
 *   anywhere in the string, both start and end are treated as PM.
 *   Falls back gracefully — returns 0 on any parse failure.
 */
function parseCustomHours(timeStr) {
  if (!timeStr || typeof timeStr !== "string") return 0;

  const clean = timeStr.trim().toUpperCase();

  // Detect AM/PM anywhere in the string
  const isPM = clean.includes("P.M") || clean.includes("PM");
  const isAM = clean.includes("A.M") || clean.includes("AM");

  // Match HH:MM [optional AM/PM] - HH:MM
  // The optional (?:[AP]\.?M\.?)? allows "5:30 PM- 7:00 PM" where AM/PM
  // appears BETWEEN the two times (before the dash), not just at the end.
  const match = clean.match(/(\d{1,2}):(\d{2})\s*(?:[AP]\.?M\.?)?\s*[-–]\s*(\d{1,2}):(\d{2})/);
  if (!match) return 0;

  let startH   = parseInt(match[1], 10);
  const startM = parseInt(match[2], 10);
  let endH     = parseInt(match[3], 10);
  const endM   = parseInt(match[4], 10);

  // Both times are in the same period — apply PM to both if detected
  if (isPM) {
    if (endH   < 12) endH   += 12;
    if (startH < 12 && (startH + 12) <= endH) startH += 12;
  }

  // Safety: end must be after start
  if (endH <= startH) endH += 12;

  // Same start and end → invalid, return 0
  const totalMins = (endH * 60 + endM) - (startH * 60 + startM);
  if (totalMins <= 0) return 0;

  return Math.round((totalMins / 60) * 10) / 10;
}


function parseSlotHours(timeStr) {
  if (!timeStr || typeof timeStr !== "string") return 0;

  const clean = timeStr.trim().toUpperCase();
  const isPM  = clean.includes("P.M") || clean.includes(" PM");

  const match = clean.match(/(\d{1,2}):(\d{2})\s*[-–]\s*(\d{1,2}):(\d{2})/);
  if (!match) return 0;

  let startH   = parseInt(match[1], 10);
  const startM = parseInt(match[2], 10);
  let endH     = parseInt(match[3], 10);
  const endM   = parseInt(match[4], 10);

  if (isPM) {
    if (endH < 12) endH += 12;
    if (startH < 12 && (startH + 12) < endH) startH += 12;
  }

  if (endH <= startH) endH += 12;

  const totalMins = (endH * 60 + endM) - (startH * 60 + startM);
  return totalMins > 0 ? Math.round((totalMins / 60) * 10) / 10 : 0;
}

function normalise(str) {
  if (!str) return "";
  return str.trim().replace(/\s{2,}/g, " ").toLowerCase();
}

function resolveTeacher(normName, directory) {
  if (!normName || !directory || typeof directory !== "object") return null;
  if (Object.keys(directory).length === 0) return null;

  if (directory[normName]) return directory[normName];

  for (const word of normName.split(" ")) {
    if (word.length > 1 && directory[word]) return directory[word];
  }

  for (const [key, val] of Object.entries(directory)) {
    if (key.startsWith(normName) || normName.startsWith(key)) return val;
  }

  return null;
}

function formatDate(date) {
  if (!(date instanceof Date) || isNaN(date.getTime())) return "INVALID";
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, "0");
  const d = String(date.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}

function stripTime(date) {
  return new Date(date.getFullYear(), date.getMonth(), date.getDate());
}