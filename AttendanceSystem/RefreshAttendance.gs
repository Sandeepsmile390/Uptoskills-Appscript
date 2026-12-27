/**
 * Attendance Recalculation Trigger
 * Forces formulas to refresh by updating a dummy cell (A1) on the Attendance sheet grid.
 */

function refreshAttendance() {
  try {
    var sheet = getAttendanceGridSheet(); // Retrieve the dynamically matched sheet tab
    if (!sheet) {
      Logger.log("Error: Attendance sheet tab not found for recalculation.");
      return;
    }

    var cell = sheet.getRange("A1");
    var current = cell.getValue();
    cell.setValue(current); // Re-write the same value to trigger Google Sheets recalculation
    Logger.log("Recalculation triggered successfully on sheet tab: " + sheet.getName());
  } catch (err) {
    Logger.log("Failed to refresh attendance formulas: " + err.toString());
  }
}

/**
 * Programmatically creates a 15-minute time-based trigger for refreshAttendance
 */
function createRecalculationTrigger() {
  // Clear any existing triggers first to avoid duplicates
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "refreshAttendance") {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }

  // Create new time-driven trigger
  ScriptApp.newTrigger("refreshAttendance")
    .timeBased()
    .everyMinutes(15)
    .create();
  
  Logger.log("Time-based 15-minute recalculation trigger created successfully.");
}
