# Go Tutors System

A JavaScript-based tutoring management system built for Google Sheets/Apps Script. Handles lesson plan generation and staff hour tracking.

## Modules

### Lesson Plan (`lesson plan/`)
- `lessonplancalculator.js` — Core lesson scheduling logic
- `weeklysheetgenerator.js` — Generates weekly planning sheets
- `LibraryInterface.js` — Shared library interface
- `Validation.js` — Input validation utilities
- `report.js` — Reporting functions

### Staff Hours (`staff hours/`)
- `Monthlysheetgenerator.js` — Monthly staff hour sheets
- `Hourshighlighter.js` — Highlights overtime / threshold breaches
- `ClientInterface.js` — Client-facing hour summary interface
- `Onopen.js` — Sheet initialization on open

## Usage

Designed to run as Google Apps Script bound to a Google Sheets workbook.

---

*Developed by Ikseer Developers*
