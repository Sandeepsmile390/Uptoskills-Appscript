/**
 * Attendance System - Secure Backend
 * Handles student check-in portal operations, session states, and spreadsheet logging.
 */

// ==========================================
// CONFIGURATION & GLOBAL CONSTANTS
// ==========================================
// The Log Spreadsheet stores raw task check-in histories
var LOG_SPREADSHEET_ID = '1A5VPA6-9ZU1rKWX9tEEp4m8v4K5OAoHUuEWF0fu3qiw';

// GIDs for sheet tabs within master and log spreadsheets
var MASTER_GRID_TAB_GID = '1414913815'; // GID for "Attendance" sheet grid
var LOG_RESPONSE_TAB_GID = '1100345615'; // GID for responses log ("Form responses 1")

/**
 * onOpen trigger creates custom menus in Google Sheets
 */
function onOpen() {
  try {
    var ui = SpreadsheetApp.getUi();
    ui.createMenu('Attendance System')
      .addItem('Attendance Control Panel', 'showAttendanceSidebar')
      .addItem('Google Forms Sync', 'showFormSyncSidebar')
      .addToUi();
  } catch (e) {
    Logger.log("Menu creation skipped (standalone or non-UI context): " + e.toString());
  }
}

/**
 * doGet handles HTTP requests and serves the student portal UI
 */
function doGet(e) {
  var props = PropertiesService.getScriptProperties();
  var isOpen = props.getProperty('isOpen') === 'true';
  var expiry = parseInt(props.getProperty('expiryTime') || '0', 10);
  var currentTime = new Date().getTime();

  // Automatically close session if the timer has expired
  if (isOpen && currentTime > expiry) {
    props.setProperty('isOpen', 'false');
    isOpen = false;
  }

  var template = HtmlService.createTemplateFromFile('Index');
  template.isOpen = isOpen;
  
  return template.evaluate()
    .setTitle('Intern Task & Attendance Submission')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ==========================================
// SPREADSHEET GETTERS (PORTABLE & EFFICIENT)
// ==========================================

/**
 * Returns the spreadsheet containing the attendance name grid (active bound spreadsheet)
 */
function getMasterSpreadsheet() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

/**
 * Returns the spreadsheet containing the raw task response log
 */
function getLogSpreadsheet() {
  return SpreadsheetApp.openById(LOG_SPREADSHEET_ID);
}

/**
 * Detects and returns the sheet tab containing the student name grid
 */
function getAttendanceGridSheet() {
  var ss = getMasterSpreadsheet();
  var sheets = ss.getSheets();
  
  // 1. Match by tab name containing "attendance" (case-insensitive)
  for (var i = 0; i < sheets.length; i++) {
    var name = sheets[i].getName().toLowerCase();
    if (name.indexOf('attendance') !== -1) {
      return sheets[i];
    }
  }
  
  // 2. Fallback to matching by GID
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getSheetId().toString() === MASTER_GRID_TAB_GID) {
      return sheets[i];
    }
  }
  
  // 3. Fallback to hardcoded names or default first tab
  var fallback = ss.getSheetByName('Attendance') || ss.getSheetByName('12 Attendance') || ss.getSheetByName('23 Attendance');
  return fallback || ss.getSheets()[0];
}

/**
 * Detects and returns the log sheet tab where check-ins are saved
 */
function getTargetLogSheet() {
  var ss = getLogSpreadsheet();
  var sheets = ss.getSheets();
  
  // 1. Search for tab containing "response" or "log"
  for (var i = 0; i < sheets.length; i++) {
    var name = sheets[i].getName().toLowerCase();
    if (name.indexOf('response') !== -1 || name.indexOf('log') !== -1) {
      return sheets[i];
    }
  }
  
  // 2. Match by GID
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getSheetId().toString() === LOG_RESPONSE_TAB_GID) {
      return sheets[i];
    }
  }
  
  return ss.getSheets()[0];
}

// ==========================================
// CORE BUSINESS LOGIC
// ==========================================

/**
 * Automatically scans spreadsheet to extract current interns (uses Cache for speed)
 */
function getInternList() {
  try {
    // A. Check chunked CacheManager
    var cached = CacheManager.getLarge('intern_list');
    if (cached) {
      return { success: true, data: cached, cached: true };
    }

    var ss = getMasterSpreadsheet();
    if (!ss) {
      throw new Error("Master spreadsheet is null. Ensure the script is bound to a container.");
    }
    var sheet = getAttendanceGridSheet();
    if (!sheet) {
      throw new Error("Attendance sheet tab not found.");
    }
    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();
    
    if (lastRow < 6) {
      return { success: true, data: [] }; // No interns added yet
    }
    
    // Find "Intern Code" column index from header row (row 5) - limit scan to first 15 columns for speed
    var mainCodeColIndex = -1;
    if (lastCol >= 1) {
      var headerColLimit = Math.min(15, lastCol);
      var headers = sheet.getRange(5, 1, 1, headerColLimit).getValues()[0];
      for (var c = 0; c < headers.length; c++) {
        var val = (headers[c] || '').toString().toLowerCase().trim();
        if (val === 'intern code' || val.indexOf('code') !== -1 || val === 'id' || val.indexOf('intern id') !== -1 || val.indexOf('roll') !== -1) {
          mainCodeColIndex = c + 1;
          break;
        }
      }
    }
    
    var numRows = lastRow - 5;
    var nameValues = sheet.getRange(6, 1, numRows, 1).getValues();
    var codeValues = null;
    if (mainCodeColIndex !== -1 && mainCodeColIndex !== 1) {
      codeValues = sheet.getRange(6, mainCodeColIndex, numRows, 1).getValues();
    }
    
    // Scan other sheet tabs in the spreadsheet to find any code/name mapping (using cached code map helper)
    var codeMap = getCodeMap(ss);
    
    // Merge names and codes
    var list = [];
    for (var idx = 0; idx < nameValues.length; idx++) {
      var name = (nameValues[idx][0] || '').toString().trim();
      if (!name || name === 'Name') continue;
      
      var lowerName = name.toLowerCase();
      // Filter out stats and header rows
      if (lowerName === 'total present' || 
          lowerName === 'total absent' || 
          lowerName === 'total leave' || 
          lowerName === 'total' || 
          lowerName.indexOf('total ') === 0 || 
          lowerName.indexOf('present') !== -1 ||
          lowerName.indexOf('absent') !== -1 ||
          lowerName.indexOf('leave') !== -1) {
        continue;
      }
      
      var code = 'N/A';
      if (codeValues && codeValues[idx] && codeValues[idx][0]) {
        code = codeValues[idx][0].toString().trim();
      }
      
      if (!code || code === 'N/A' || code === '') {
        code = codeMap[lowerName] || 'N/A';
      }
      
      list.push({ name: name, code: code });
    }
    
    // Sort names alphabetically
    list.sort(function(a, b) {
      return a.name.localeCompare(b.name);
    });
    
    // B. Save to CacheManager for 6 hours
    CacheManager.putLarge('intern_list', list, 21600);
    
    return { success: true, data: list };
  } catch (err) {
    Logger.log("Error scanning spreadsheet: " + err.toString());
    // Return a fallback mock list so the web app works immediately for testing
    var fallbackList = [
      { name: "Aarav Sharma (Demo)", code: "INT-2026-001" },
      { name: "Isha Patel (Demo)", code: "INT-2026-002" },
      { name: "Rohan Verma (Demo)", code: "INT-2026-003" }
    ];
    return { 
      success: true, 
      data: fallbackList, 
      message: "Loaded demo interns due to sheet error: " + err.toString(),
      isDemo: true
    };
  }
}

/**
 * Builds name to code mapping from other spreadsheet tabs (cached for 6 hours)
 */
function getCodeMap(ss) {
  var cache = CacheService.getScriptCache();
  var cached = cache.get('intern_code_map');
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (e) {
      Logger.log("Failed to parse cached intern_code_map: " + e.toString());
    }
  }
  
  var codeMap = {};
  try {
    var sheets = ss.getSheets();
    for (var i = 0; i < sheets.length; i++) {
      var otherSheet = sheets[i];
      // Skip the attendance sheet
      if (otherSheet.getName().toLowerCase().indexOf('attendance') !== -1) continue;
      
      var otherLastRow = otherSheet.getLastRow();
      var otherLastCol = otherSheet.getLastColumn();
      if (otherLastRow < 2 || otherLastCol < 2) continue;
      
      // Limit to scanning the first 10 columns and 15 rows for speed
      var searchColLimit = Math.min(10, otherLastCol);
      var searchRowLimit = Math.min(15, otherLastRow);
      var otherHeaders = otherSheet.getRange(1, 1, searchRowLimit, searchColLimit).getValues();
      
      var nameCol = -1;
      var codeCol = -1;
      var hRow = -1;
      
      for (var r = 0; r < searchRowLimit; r++) {
        for (var c = 0; c < searchColLimit; c++) {
          var val = (otherHeaders[r][c] || '').toString().toLowerCase().trim();
          if (val === 'name' || val === 'intern name') {
            nameCol = c;
            hRow = r;
          }
          if (val === 'intern code' || val === 'code' || val === 'id' || val === 'intern id') {
            codeCol = c;
          }
        }
        if (nameCol !== -1 && codeCol !== -1) break;
      }
      
      if (nameCol !== -1 && codeCol !== -1) {
        var dataRowsCount = otherLastRow - hRow - 1;
        if (dataRowsCount > 0) {
          var maxColIndex = Math.max(nameCol, codeCol) + 1;
          var data = otherSheet.getRange(hRow + 2, 1, dataRowsCount, maxColIndex).getValues();
          for (var k = 0; k < data.length; k++) {
            var n = (data[k][nameCol] || '').toString().trim().toLowerCase();
            var c = (data[k][codeCol] || '').toString().trim();
            if (n && c) {
              codeMap[n] = c;
            }
          }
        }
      }
    }
    // Cache map for 6 hours
    cache.put('intern_code_map', JSON.stringify(codeMap), 21600);
  } catch (err) {
    Logger.log("Error building fallback code map: " + err.toString());
  }
  return codeMap;
}

/**
 * Processes task submission, verifies passcode, marks attendance grid, and appends to log.
 */
function submitAttendance(studentData) {
  var props = PropertiesService.getScriptProperties();
  var isOpen = props.getProperty('isOpen') === 'true';
  var expiry = parseInt(props.getProperty('expiryTime') || '0', 10);
  var currentTime = new Date().getTime();
  var savedPasscode = props.getProperty('passcode');

  // Verify that the attendance submission window is open
  if (!isOpen || currentTime > expiry) {
    props.setProperty('isOpen', 'false');
    return { success: false, message: 'Attendance window is closed! Please contact your supervisor.' };
  }

  // Validate passcode
  if (!studentData.passcode || studentData.passcode.trim().toUpperCase() !== savedPasscode.toUpperCase()) {
    return { success: false, message: 'Invalid passcode! Please double check and try again.' };
  }

  try {
    var mainSheet = getAttendanceGridSheet();
    var logSheet = getTargetLogSheet();
    var tz = 'GMT+05:30'; // Align strictly with IST (+05:30) to resolve timezone lock bugs for Indian interns
    
    var name = studentData.name.trim();
    var internCode = studentData.internCode.trim();
    var teamName = studentData.teamName.trim();
    var taskStatus = studentData.taskStatus;
    var taskDescription = studentData.taskDescription.trim();
    var assignedDate = formatDateFromInput(studentData.assignedDate);
    var deadline = formatDateFromInput(studentData.deadline);
    
    var today = new Date();
    var todayStr = Utilities.formatDate(today, tz, "dd/MM/yyyy");
    
    // 1. Prevent duplicate submissions for today's date in log sheet
    var logData = logSheet.getDataRange().getValues();
    for (var i = 1; i < logData.length; i++) {
      var rowDate = logData[i][1];
      var rowDateStr = '';
      if (rowDate instanceof Date) {
        rowDateStr = Utilities.formatDate(rowDate, tz, "dd/MM/yyyy");
      } else {
        rowDateStr = rowDate.toString().trim();
      }
      var rowName = logData[i][3].toString().trim();
      
      if (rowDateStr === todayStr && rowName.toLowerCase() === name.toLowerCase()) {
        return { success: false, message: 'You have already checked in and updated your tasks for today!' };
      }
    }

    var markedInGrid = false;

    // 2. Automatically mark "P" in the attendance grid sheet
    if (mainSheet) {
      var lastCol = mainSheet.getLastColumn();
      var lastRow = mainSheet.getLastRow();
      
      var dateColIndex = -1;
      var studentRowIndex = -1;

      // Find Column for today's date in row 5
      if (lastCol >= 2) {
        var row5Values = mainSheet.getRange(5, 1, 1, lastCol).getValues()[0];
        for (var col = 1; col < row5Values.length; col++) {
          var cellVal = row5Values[col];
          if (!cellVal) continue;
          
          var cellDateStr = '';
          if (cellVal instanceof Date) {
            cellDateStr = Utilities.formatDate(cellVal, tz, "dd/MM/yyyy");
          } else {
            cellDateStr = cellVal.toString().trim();
          }
          
          if (cellDateStr === todayStr || cellDateStr.indexOf(todayStr) !== -1) {
            dateColIndex = col + 1;
            break;
          }
        }
      }

      // Find Student Row in Column A
      if (lastRow >= 6) {
        var names = mainSheet.getRange(6, 1, lastRow - 5, 1).getValues();
        var searchName = name.toLowerCase();
        for (var r = 0; r < names.length; r++) {
          var sheetName = names[r][0].toString().trim().toLowerCase();
          if (sheetName === searchName) {
            studentRowIndex = r + 6;
            break;
          }
        }
      }

      // Mark "P" in matching grid cell
      if (studentRowIndex !== -1 && dateColIndex !== -1) {
        mainSheet.getRange(studentRowIndex, dateColIndex).setValue('P');
        markedInGrid = true;
      }
    }

    // 3. Append detailed record to Response Log Sheet
    logSheet.appendRow([
      today,                // Column A: Timestamp
      todayStr,             // Column B: Date
      internCode,           // Column C: Intern Code
      name,                 // Column D: Name
      taskStatus,           // Column E: Task Status
      taskDescription,      // Column F: Task Description
      assignedDate,         // Column G: Assigned Date
      deadline,             // Column H: Deadline
      teamName              // Column I: Team Name
    ]);
    
    if (markedInGrid) {
      return { success: true, message: 'Check-in completed successfully! Present status ("P") marked on the sheet grid.' };
    } else {
      return { 
        success: true, 
        message: 'Task update recorded. Note: Name could not be matched automatically in the active attendance grid. Supervisor will check manually.' 
      };
    }
    
  } catch (err) {
    return { success: false, message: 'Failed to record check-in: ' + err.toString() };
  }
}

// ==========================================
// SESSION MANAGEMENT PANEL HELPERS
// ==========================================

/**
 * Opens a new attendance session with a passcode and duration
 */
function startSession(durationMinutes, passcode) {
  try {
    CacheManager.removeLarge('intern_list');
    CacheService.getScriptCache().remove('intern_code_map'); // Flush code map too
  } catch (err) {
    Logger.log("Failed to clear cache: " + err.toString());
  }

  var props = PropertiesService.getScriptProperties();
  var currentTime = new Date().getTime();
  var durationMs = parseInt(durationMinutes, 10) * 60 * 1000;
  var expiryTime = currentTime + durationMs;
  var cleanedPasscode = passcode.trim().toUpperCase();
  
  props.setProperties({
    'isOpen': 'true',
    'passcode': cleanedPasscode,
    'expiryTime': expiryTime.toString()
  });
  
  return { 
    success: true, 
    passcode: cleanedPasscode, 
    expiry: new Date(expiryTime).toLocaleTimeString() 
  };
}

/**
 * Stops the active session
 */
function stopSession() {
  try {
    CacheManager.removeLarge('intern_list');
    CacheService.getScriptCache().remove('intern_code_map');
  } catch (err) {
    Logger.log("Failed to clear cache: " + err.toString());
  }

  var props = PropertiesService.getScriptProperties();
  props.setProperties({
    'isOpen': 'false',
    'passcode': '',
    'expiryTime': '0'
  });
  return { success: true };
}

/**
 * Flushes intern list cache and fetches details freshly
 */
function refreshInternListCache() {
  try {
    CacheManager.removeLarge('intern_list');
    CacheService.getScriptCache().remove('intern_code_map');
  } catch (err) {
    Logger.log("Failed to clear cache: " + err.toString());
  }
  return getInternList();
}

/**
 * Returns active session metadata
 */
function getSessionStatus() {
  var props = PropertiesService.getScriptProperties();
  var isOpen = props.getProperty('isOpen') === 'true';
  var expiry = parseInt(props.getProperty('expiryTime') || '0', 10);
  var currentTime = new Date().getTime();
  
  if (isOpen && currentTime > expiry) {
    props.setProperty('isOpen', 'false');
    isOpen = false;
  }
  
  var timeLeft = isOpen ? Math.max(0, Math.round((expiry - currentTime) / 1000)) : 0;
  
  return {
    isOpen: isOpen,
    passcode: props.getProperty('passcode') || 'None',
    timeLeft: timeLeft
  };
}

/**
 * Renders the Admin Sidebar to control sessions
 */
function showAttendanceSidebar() {
  try {
    var html = HtmlService.createTemplateFromFile('Sidebar')
      .evaluate()
      .setTitle('Attendance Control Panel');
    SpreadsheetApp.getUi().showSidebar(html);
  } catch (e) {
    Logger.log("Failed to render control sidebar: " + e.toString());
  }
}

// ==========================================
// UTILITY DATE HELPERS
// ==========================================

function formatDateFromInput(dateStr) {
  if (!dateStr) return '';
  var parts = dateStr.split('-');
  if (parts.length === 3) {
    return parts[2] + '/' + parts[1] + '/' + parts[0];
  }
  return dateStr;
}

/**
 * TEST FUNCTION: Run this in Apps Script Editor to debug attendance fetching issues.
 * It will log details about whether sheets can be opened and read.
 */
function testAttendanceFetch() {
  Logger.log("=== STARTING ATTENDANCE FETCH TEST ===");
  
  // Test Master Spreadsheet (Active container-bound spreadsheet)
  Logger.log("1. Testing Active Spreadsheet (Master Sheet):");
  try {
    var ss = getMasterSpreadsheet();
    if (!ss) {
      Logger.log("   - ERROR: Active Spreadsheet is null! Make sure you are running from a container-bound script (opened via Extensions > Apps Script in Sheets) or replace it with openById.");
    } else {
      Logger.log("   - Success: Opened Active Spreadsheet successfully. URL: " + ss.getUrl());
      var sheets = ss.getSheets();
      Logger.log("   - Sheet tabs available in this spreadsheet:");
      for (var i = 0; i < sheets.length; i++) {
        Logger.log("     * Tab index " + i + ": name = '" + sheets[i].getName() + "' (ID: " + sheets[i].getSheetId() + ")");
      }
      
      var gridSheet = getAttendanceGridSheet();
      Logger.log("   - Matched Attendance Grid tab: name = '" + gridSheet.getName() + "'");
      var lastRow = gridSheet.getLastRow();
      var lastCol = gridSheet.getLastColumn();
      Logger.log("   - Grid tab has " + lastRow + " rows and " + lastCol + " columns.");
      if (lastRow >= 5) {
        var headerRow = gridSheet.getRange(5, 1, 1, Math.min(10, lastCol)).getValues()[0];
        Logger.log("     * Row 5 (Headers) sample: " + JSON.stringify(headerRow));
      }
    }
  } catch (e) {
    Logger.log("   - ERROR: Failed to read Active Spreadsheet: " + e.toString());
  }

  // Test Log Spreadsheet
  Logger.log("\n2. Testing Log Spreadsheet (openById): ID = " + LOG_SPREADSHEET_ID);
  try {
    var ss = getLogSpreadsheet();
    Logger.log("   - Success: Opened Log Spreadsheet successfully.");
    var sheets = ss.getSheets();
    Logger.log("   - Sheet tabs available in log spreadsheet:");
    for (var i = 0; i < sheets.length; i++) {
      Logger.log("     * Tab index " + i + ": name = '" + sheets[i].getName() + "' (ID: " + sheets[i].getSheetId() + ")");
    }
    
    var logSheet = getTargetLogSheet();
    Logger.log("   - Matched Log tab: name = '" + logSheet.getName() + "'");
    Logger.log("   - Log tab has " + logSheet.getLastRow() + " rows of data.");
  } catch (e) {
    Logger.log("   - ERROR: Failed to open/read Log Spreadsheet: " + e.toString());
  }
  
  // Test getInternList() function
  Logger.log("\n3. Testing getInternList() execution:");
  try {
    // Clear cache
    refreshInternListCache();
    var result = getInternList();
    Logger.log("   - getInternList() success = " + result.success);
    if (result.success) {
      Logger.log("   - Total interns fetched: " + (result.data ? result.data.length : 0));
      if (result.data && result.data.length > 0) {
        Logger.log("   - First intern: " + JSON.stringify(result.data[0]));
      }
      if (result.isDemo) {
        Logger.log("   - WARNING: Data is returned as DEMO mock data (spreadsheet read failed). Message: " + result.message);
      }
    } else {
      Logger.log("   - ERROR in getInternList(): " + result.message);
    }
  } catch (e) {
    Logger.log("   - CRITICAL ERROR running getInternList(): " + e.toString());
  }
  
  Logger.log("=== ATTENDANCE FETCH TEST FINISHED ===");
}

// ==========================================
// CACHE MANAGER (CHUNKED & PARALLEL LOGIC)
// ==========================================
var CacheManager = {
  /**
   * Saves large datasets to CacheService by chunking them to fit under the 100KB limit.
   */
  putLarge: function(key, data, durationSeconds) {
    try {
      var cache = CacheService.getScriptCache();
      var jsonStr = JSON.stringify(data);
      var sizeLimit = 90000; // 90KB safe limit (Apps Script limit is 100KB)
      
      if (jsonStr.length <= sizeLimit) {
        cache.put(key, jsonStr, durationSeconds);
        cache.put(key + "_chunks", "1", durationSeconds);
        return;
      }
      
      var chunks = [];
      for (var i = 0; i < jsonStr.length; i += sizeLimit) {
        chunks.push(jsonStr.substring(i, i + sizeLimit));
      }
      
      for (var i = 0; i < chunks.length; i++) {
        cache.put(key + "_" + i, chunks[i], durationSeconds);
      }
      cache.put(key + "_chunks", chunks.length.toString(), durationSeconds);
    } catch (err) {
      Logger.log("CacheManager.putLarge Error: " + err.toString());
    }
  },
  
  /**
   * Retrieves chunked datasets from CacheService and reconstructs the full JSON.
   */
  getLarge: function(key) {
    try {
      var cache = CacheService.getScriptCache();
      var numChunksStr = cache.get(key + "_chunks");
      if (!numChunksStr) {
        // Fallback to legacy single key read
        var legacy = cache.get(key);
        return legacy ? JSON.parse(legacy) : null;
      }
      
      var numChunks = parseInt(numChunksStr, 10);
      if (numChunks === 1) {
        var val = cache.get(key);
        return val ? JSON.parse(val) : null;
      }
      
      var keys = [];
      for (var i = 0; i < numChunks; i++) {
        keys.push(key + "_" + i);
      }
      
      // Parallel batch retrieve from cache
      var chunkMap = cache.getAll(keys);
      var jsonStr = "";
      for (var i = 0; i < numChunks; i++) {
        var chunk = chunkMap[key + "_" + i];
        if (!chunk) return null; // If any chunk is missing, cache is invalid
        jsonStr += chunk;
      }
      
      return JSON.parse(jsonStr);
    } catch (err) {
      Logger.log("CacheManager.getLarge Error: " + err.toString());
      return null;
    }
  },
  
  /**
   * Deletes all cached chunks for a given key.
   */
  removeLarge: function(key) {
    try {
      var cache = CacheService.getScriptCache();
      var numChunksStr = cache.get(key + "_chunks");
      if (numChunksStr) {
        var numChunks = parseInt(numChunksStr, 10);
        var keys = [key, key + "_chunks"];
        for (var i = 0; i < numChunks; i++) {
          keys.push(key + "_" + i);
        }
        cache.removeAll(keys);
      } else {
        cache.remove(key);
      }
    } catch (err) {
      Logger.log("CacheManager.removeLarge Error: " + err.toString());
    }
  }
};


