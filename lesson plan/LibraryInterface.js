/**
 * Client-side interface for the Lesson Plan Library.
 * This file acts as the primary bridge between the spreadsheet and the script logic.
 */

/**
 * Standard onOpen trigger to create the custom menu.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Menu")
    .addItem("Run Calculation", "gs_ValidateLessonPlanEntry")
    .addItem("Generate New Week Sheet", "gs_GenerateWeekSheetEntry")
    .addToUi();
}

/**
 * Entry point for the Lesson Plan Calculation.
 */
function gs_ValidateLessonPlanEntry() {
  // If running via Library, use the library's function
  if (typeof LessonPlanLib !== 'undefined') {
    LessonPlanLib.validateLessonPlan();
  } else {
    // Local execution fallback
    validateLessonPlan();
  }
}

/**
 * Entry point for the Weekly Sheet Generation.
 */
function gs_GenerateWeekSheetEntry() {
  if (typeof LessonPlanLib !== 'undefined') {
    LessonPlanLib.generateWeekSheet();
  } else {
    // Local execution fallback
    generateWeekSheet();
  }
}

