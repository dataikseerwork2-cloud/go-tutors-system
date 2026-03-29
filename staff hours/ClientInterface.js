/**
 * BRIDGE SCRIPT (Place this in the Client Apps Script project)
 * Ensure you have added the 'Staff Hours' library and set its identifier to 'StaffHours'.
 */

function onOpen(e) {
  StaffHours.onOpen(e);
}

function startAudit() {
  StaffHours.startAudit();
}

function generateMonthSheet() {
  StaffHours.generateMonthSheet();
}
