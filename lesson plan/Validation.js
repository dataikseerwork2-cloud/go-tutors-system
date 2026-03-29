/**
 * [v2.0.0] Robust Validation & Registry
 * These functions use unique names to bypass any cached or duplicate code.
 */

const AUTHORIZED_LESSON_PLAN_IDS = [
  "1tFX5O9ZpmJzuwetMbn5PLNtQ6kr4F_CiksmwgNsJX8w",
  "1Yh2xO1V3PiK7wdetzUSS3WJnoay-5ZTSCv3NrKtRQrc", 
  // Add more Lesson Plan IDs here...
];

const AUTHORIZED_STAFF_HOURS_IDS = [
  "1b4lysM80J2m72uiBlawFSU1K0a0Uoim2ZeWKNDmnj_w",
  "1H4V2D_XWOtqmY4zAkgQn-1YM8Pz0XjF0D4oVXbOeN8Y",
  // Add more Staff Hours IDs here...
];

/**
 * Unique Function Name to bypass zombie code.
 * Fetches the primary authorized Staff Hours ID.
 */
function gs_GetAuthorizedStaffHoursId() {
  if (AUTHORIZED_STAFF_HOURS_IDS.length === 0) {
    throw new Error("[v2.0.0] Registry Error: No authorized Staff Hours IDs found in Validation.js.");
  }
  return AUTHORIZED_STAFF_HOURS_IDS[0];
}

/**
 * Unique Function Name to bypass zombie code.
 * Validates any ID against the Registry.
 */
function gs_RobustValidateId(id, type) {
  const allowedList = (type === "LESSON_PLAN") ? AUTHORIZED_LESSON_PLAN_IDS : AUTHORIZED_STAFF_HOURS_IDS;
  
  const cleanId = (id || "").toString().trim();

  if (!allowedList.includes(cleanId)) {
    throw new Error(`[v2.0.0] Unauthorized ${type}: This script is not authorised to run on this spreadsheet (ID: ${cleanId}). Please verify the ID in Validation.js.`);
  }
  
  Logger.log(`[v2.0.0] ID Authorized: ${cleanId} (${type})`);
}

/**
 * Unique Function Name to bypass zombie code.
 * Validates the currently active spreadsheet.
 */
function gs_RobustValidateSpreadsheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  gs_RobustValidateId(ss.getId(), "LESSON_PLAN");
}

/**
 * Unique Function Name to bypass zombie code.
 * Opens and validates a spreadsheet.
 */
function gs_OpenAuthorizedSpreadsheet(id, type) {
  gs_RobustValidateId(id, type);
  return SpreadsheetApp.openById(id);
}

/**
 * Helper to retrieve a sheet by its unique ID.
 */
function getSheetById(ss, sheetId) {
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    if (sheets[i].getSheetId() === sheetId) {
      return sheets[i];
    }
  }
  return null;
}

