/**
 * Task Tracker Portal - Backend
 * Serves the web app UI, reads the active roster, and organizes daily task logs.
 */

// Master Attendance Sheet ID containing the active roster
var ATTENDANCE_SPREADSHEET_ID = '1hDFLorlFxMUlKhvimVO4aVgYRKJ7r-raC9ZNr7uo7Jc';

/**
 * doGet serves the Web App index page
 */
function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Intern Task Tracker Dashboard')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Fetches the active roster of interns from the master attendance spreadsheet
 */
function getActiveInterns() {
  try {
    var cache = CacheService.getScriptCache();
    var cached = cache.get("task_tracker_active_roster");
    if (cached) {
      return { success: true, data: JSON.parse(cached), cached: true };
    }

    var ss = SpreadsheetApp.openById(ATTENDANCE_SPREADSHEET_ID);
    var sheet = getSheetByName(ss, '5 Attendance')
             || getSheetByName(ss, 'Attendance')
             || getSheetByName(ss, 'Attendence')
             || ss.getSheets()[0];
             
    if (!sheet) {
      return { success: false, message: "Master Attendance tab not found." };
    }
    
    var lastRow = sheet.getLastRow();
    if (lastRow < 6) {
      return { success: true, data: [] };
    }
    
    // Fetch Name (Column A) and Team (Column C)
    var values = sheet.getRange(6, 1, lastRow - 5, 3).getValues();
    var list = [];
    var seen = {};
    
    for (var i = 0; i < values.length; i++) {
      var name = values[i][0] ? values[i][0].toString().trim() : '';
      var team = values[i][2] ? values[i][2].toString().trim() : 'N.A.';
      if (name && name !== '' && !seen[name.toLowerCase()]) {
        seen[name.toLowerCase()] = true;
        list.push({
          name: name,
          team: team
        });
      }
    }
    
    // Alphabetical Sort
    list.sort(function(a, b) {
      return a.name.localeCompare(b.name);
    });
    
    cache.put("task_tracker_active_roster", JSON.stringify(list), 3600); // Cache for 1 hour
    return { success: true, data: list, cached: false };
  } catch (err) {
    return { success: false, message: "Roster load error: " + err.toString() };
  }
}

/**
 * Fetches all daily task responses for a specific intern name
 */
function getInternTasks(internName) {
  try {
    var sanitizedName = (internName || '').toString().trim().toLowerCase();
    var cacheKey = "tasks_" + sanitizedName.replace(/[^a-z0-9]/g, "_");
    
    var cache = CacheService.getScriptCache();
    var cached = cache.get(cacheKey);
    if (cached) {
      var cachedObj = JSON.parse(cached);
      return { success: true, data: cachedObj.data, lastRow: cachedObj.lastRow, cached: true };
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Form responses 1')
             || ss.getSheets()[0];
             
    if (!sheet) {
      return { success: false, message: "Form responses tab not found." };
    }
    
    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();
    if (lastRow < 2) {
      return { success: true, data: [], lastRow: lastRow, cached: false };
    }
    
    // Fetch all responses (Columns A to I limit scan)
    var fetchColLimit = Math.min(10, lastCol);
    var values = sheet.getRange(2, 1, lastRow - 1, fetchColLimit).getValues();
    var list = [];
    
    for (var i = 0; i < values.length; i++) {
      var row = values[i];
      var name = row[3] ? row[3].toString().trim().toLowerCase() : '';
      if (name === sanitizedName && sanitizedName !== '') {
        list.push({
          timestamp:       row[0] ? formatDateDMY(row[0]) : '',
          date:            row[1] ? formatDateDMY(row[1]) : '',
          internCode:      row[2] ? row[2].toString().trim() : 'N/A',
          taskStatus:      row[4] ? row[4].toString().trim() : 'In Progress',
          taskDescription: row[5] ? row[5].toString().trim() : '(No Description)',
          assignedDate:    row[6] ? formatDateDMY(row[6]) : '',
          deadline:        row[7] ? formatDateDMY(row[7]) : '',
          teamName:        row[8] ? row[8].toString().trim() : 'N/A'
        });
      }
    }
    
    // Sort chronologically (newest submissions first)
    list.reverse();
    
    var payload = {
      data: list,
      lastRow: lastRow
    };
    try {
      cache.put(cacheKey, JSON.stringify(payload), 120); // Cache for 2 minutes
    } catch (e) {
      Logger.log("Failed to cache tasks for " + internName + ": " + e.toString());
    }
    
    return { success: true, data: list, lastRow: lastRow, cached: false };
  } catch (err) {
    return { success: false, message: "Tasks load error: " + err.toString() };
  }
}

/**
 * Helper to get a sheet tab by name (case-insensitive)
 */
function getSheetByName(ss, sheetName) {
  var sheets = ss.getSheets();
  var search = sheetName.toLowerCase();
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().toLowerCase() === search) {
      return sheets[i];
    }
  }
  return null;
}

/**
 * Standardize date values to "dd/MM/yyyy"
 */
function formatDateDMY(dateVal) {
  if (!dateVal) return '';
  if (dateVal instanceof Date) {
    var day = ('0' + dateVal.getDate()).slice(-2);
    var month = ('0' + (dateVal.getMonth() + 1)).slice(-2);
    var year = dateVal.getFullYear();
    return day + '/' + month + '/' + year;
  }
  return dateVal.toString().trim();
}

/**
 * TEST FUNCTION: Runs verification of roster fetch and task matching
 */
function testTaskTrackerFetch() {
  Logger.log("=== STARTING TASK TRACKER FETCH TEST ===");
  var rosterRes = getActiveInterns();
  Logger.log("Roster Fetch Success: " + rosterRes.success);
  if (rosterRes.success && rosterRes.data && rosterRes.data.length > 0) {
    Logger.log("Roster Count: " + rosterRes.data.length);
    var testName = rosterRes.data[0].name;
    Logger.log("Running task fetch for sample: " + testName);
    var taskRes = getInternTasks(testName);
    Logger.log("Task Fetch Success: " + taskRes.success);
    if (taskRes.success && taskRes.data) {
      Logger.log("Task Record Count: " + taskRes.data.length);
      if (taskRes.data.length > 0) {
        Logger.log("Sample Record: " + JSON.stringify(taskRes.data[0]));
      }
    }
  } else {
    Logger.log("Roster empty or fetch failed: " + (rosterRes.message || 'No message'));
  }
  Logger.log("=== FETCH TEST FINISHED ===");
}

/**
 * Bypasses cache and refreshes active intern roster
 */
function refreshActiveInterns() {
  try {
    var cache = CacheService.getScriptCache();
    cache.remove("task_tracker_active_roster");
    return getActiveInterns();
  } catch (e) {
    return { success: false, message: "Sync error: " + e.toString() };
  }
}

/**
 * Bypasses cache and refreshes tasks for a specific intern
 */
function refreshInternTasks(internName) {
  try {
    var sanitizedName = (internName || '').toString().trim().toLowerCase();
    var cacheKey = "tasks_" + sanitizedName.replace(/[^a-z0-9]/g, "_");
    var cache = CacheService.getScriptCache();
    cache.remove(cacheKey);
    return getInternTasks(internName);
  } catch (e) {
    return { success: false, message: "Sync error: " + e.toString() };
  }
}
