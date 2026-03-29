// ─── MENU ────────────────────────────────────────────────────────────────────

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Menu")
    .addItem("Start Audit", "startAudit")
    .addItem("Create New Month", "generateMonthSheet")
    .addToUi();
}


