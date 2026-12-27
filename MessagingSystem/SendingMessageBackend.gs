/**
 * Messaging System - Secure Backend
 * Manages intern data lookup, custom message templates, and logging sent warnings.
 */

// ==========================================
// CONFIGURATION: SPREADSHEET IDs
// ==========================================
// Spreadsheet 1: Interns Data & Status Sheet (Details tab)
var FETCH_SPREADSHEET_ID = '1V_trDtIPTmjohCAZvo7osDSRKFT2K8DKmvPGBDKybhY';

// Spreadsheet 2: Attendance and Rating Sheet (Overview tab warning logs)
var TRIGGER_SPREADSHEET_ID = '1hDFLorlFxMUlKhvimVO4aVgYRKJ7r-raC9ZNr7uo7Jc';

/**
 * onOpen trigger creates message dispatch control panel menu
 */
function onOpen() {
  try {
    var ui = SpreadsheetApp.getUi();
    ui.createMenu('Message Sender')
      .addItem('Open Dispatch Panel', 'showMessageSenderSidebar')
      .addToUi();
  } catch (e) {
    Logger.log("Menu creation skipped (standalone or non-UI context): " + e.toString());
  }
}

/**
 * Renders the Message Sender sidebar UI panel
 */
function showMessageSenderSidebar() {
  try {
    var html = HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Message Sender');
    SpreadsheetApp.getUi().showSidebar(html);
  } catch (e) {
    Logger.log("Failed to render Message Sender sidebar: " + e.toString());
  }
}

/**
 * doGet handles Web App routing to serve the Message Dispatcher dashboard directly
 */
function doGet(e) {
  try {
    // Note: Index.html uses JS template literals (backticks). We MUST use
    // createHtmlOutputFromFile instead of createTemplateFromFile to avoid syntax errors on backticks.
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Uptoskills Intern Message Dispatcher')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    Logger.log("doGet error: " + err.toString());
    return HtmlService.createHtmlOutput().append("<h3>Error loading Web App: " + err.toString() + "</h3>");
  }
}

// ==========================================
// SPREADSHEET UTILITIES & HELPERS
// ==========================================

function getSheetByName(spreadsheet, name) {
  var sheets = spreadsheet.getSheets();
  var lname = name.toLowerCase().trim();
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().toLowerCase().trim() === lname) {
      return sheets[i];
    }
  }
  return null;
}

function getSheetByGid(spreadsheet, gid, fallbackNameKeyword) {
  var sheets = spreadsheet.getSheets();
  if (gid !== undefined && gid !== null) {
    for (var i = 0; i < sheets.length; i++) {
      if (sheets[i].getSheetId().toString() === gid.toString()) {
        return sheets[i];
      }
    }
  }
  if (fallbackNameKeyword) {
    var kw = fallbackNameKeyword.toLowerCase();
    for (var i = 0; i < sheets.length; i++) {
      if (sheets[i].getName().toLowerCase().indexOf(kw) !== -1) {
        return sheets[i];
      }
    }
  }
  return null;
}

function formatDateDMY(dateVal) {
  if (!dateVal) return '';
  if (dateVal instanceof Date) {
    var day   = ('0' + dateVal.getDate()).slice(-2);
    var month = ('0' + (dateVal.getMonth() + 1)).slice(-2);
    var year  = dateVal.getFullYear();
    return day + '/' + month + '/' + year;
  }
  return dateVal.toString().trim();
}

// ==========================================
// TEAM LEADER CONTROLS
// ==========================================

function getLeaderName() {
  try {
    var name = PropertiesService.getScriptProperties().getProperty('leaderName') || 'Sandeep Kumar';
    return { success: true, name: name };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function updateLeaderName(name) {
  try {
    if (!name || name.trim() === '') return { success: false, message: 'Name cannot be empty.' };
    PropertiesService.getScriptProperties().setProperty('leaderName', name.trim());
    return { success: true, name: name.trim() };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// ==========================================
// INTERN DETAILS MERGING & CACHING
// ==========================================

/**
 * Merges general intern data with attendance logs & warning log details
 */
function getInterns() {
  try {
    // A. Attempt to retrieve from chunked CacheManager
    var cached = CacheManager.getLarge('dispatcher_intern_list');
    if (cached) {
      return { success: true, data: cached, cached: true };
    }

    // B. Read general details from Fetch Spreadsheet (limit columns to A-F for speed)
    var fetchSs = SpreadsheetApp.openById(FETCH_SPREADSHEET_ID);
    var fetchSheet = fetchSs.getSheets()[0]; // Details is the first tab
    var fetchLastRow = fetchSheet.getLastRow();
    
    if (fetchLastRow < 2) {
      return { success: false, message: 'No intern data found in details sheet.' };
    }
    
    // Fetch only the first 6 columns (A-F) instead of the entire sheet range
    var fetchValues = fetchSheet.getRange(1, 1, fetchLastRow, 6).getValues();

    var detailsMap = {};
    for (var r = 1; r < fetchValues.length; r++) {
      var row = fetchValues[r];
      var name = row[2] ? row[2].toString().trim() : '';
      if (!name) continue;
      detailsMap[name.toLowerCase()] = {
        name:       name,
        internCode: row[1] ? row[1].toString().trim() : 'N.A.',
        email:      row[3] ? row[3].toString().trim() : '',
        mobile:     row[4] ? row[4].toString().trim() : '',
        domain:     row[5] ? row[5].toString().trim() : ''
      };
    }

    // C. Read warning logs & end dates from Overview tab (limit columns to A-F for speed)
    var triggerSs = SpreadsheetApp.openById(TRIGGER_SPREADSHEET_ID);
    var overviewSheet = getSheetByName(triggerSs, 'Overview')
                     || getSheetByGid(triggerSs, null, 'overview')
                     || triggerSs.getSheets()[0];

    var overviewLastRow = overviewSheet.getLastRow();
    // Fetch only the first 6 columns (A-F)
    var overviewValues = overviewSheet.getRange(1, 1, overviewLastRow, 6).getValues();

    var overviewMap = {};
    for (var r = 5; r < overviewValues.length; r++) {
      var row = overviewValues[r];
      var name = row[0] ? row[0].toString().trim() : '';
      if (!name) continue;
      overviewMap[name.toLowerCase()] = {
        warningLog:         row[1] ? row[1].toString().trim() : '',
        startDate:          row[2] ? formatDateDMY(row[2]) : '',
        endDate:            row[3] ? formatDateDMY(row[3]) : '',
        extensionDays:      row[4] ? row[4].toString().trim() : '',
        endDateIfExtension: row[5] ? formatDateDMY(row[5]) : ''
      };
    }

    // D. Read ratings from Ratings tab (limit columns to A-B)
    var ratingsMap = {};
    var foundSheetName = "None";
    try {
      var ratingsSheet = getSheetByName(triggerSs, '1 \uD83D\uDD12 Ratings')
                      || getSheetByName(triggerSs, 'Ratings')
                      || getSheetByGid(triggerSs, 1101940198, 'ratings')
                      || (triggerSs.getSheets().length > 1 ? triggerSs.getSheets()[1] : null);
      if (ratingsSheet) {
        foundSheetName = ratingsSheet.getName();
        var ratingsLastRow = ratingsSheet.getLastRow();
        if (ratingsLastRow >= 6) {
          var ratingsValues = ratingsSheet.getRange(6, 1, ratingsLastRow - 5, 2).getValues();
          for (var r = 0; r < ratingsValues.length; r++) {
            var rName = ratingsValues[r][0] ? ratingsValues[r][0].toString().trim().toLowerCase() : '';
            var val = ratingsValues[r][1];
            var rating = null;
            if (val !== '' && val !== null && val !== undefined) {
              rating = parseFloat(val);
            }
            if (rName) {
              ratingsMap[rName] = (rating !== null && !isNaN(rating)) ? rating : null;
            }
          }
        }
      }
      Logger.log("Ratings tab loaded: '" + foundSheetName + "' | Records parsed: " + Object.keys(ratingsMap).length);
    } catch (e) {
      Logger.log("Failed to load Ratings tab: " + e.toString());
    }

    // D2. Read assigned teams from Attendance tab (limit columns to A-C)
    var teamMap = {};
    var foundAttendanceSheetName = "None";
    try {
      var attendanceSheet = getSheetByName(triggerSs, '5 Attendance')
                         || getSheetByName(triggerSs, 'Attendance')
                         || getSheetByName(triggerSs, 'Attendence')
                         || getSheetByGid(triggerSs, 1414913815, 'attendance')
                         || triggerSs.getSheets()[0];
      if (attendanceSheet) {
        foundAttendanceSheetName = attendanceSheet.getName();
        var attLastRow = attendanceSheet.getLastRow();
        if (attLastRow >= 6) {
          var attValues = attendanceSheet.getRange(6, 1, attLastRow - 5, 3).getValues();
          for (var r = 0; r < attValues.length; r++) {
            var aName = attValues[r][0] ? attValues[r][0].toString().trim() : '';
            var team = attValues[r][2] ? attValues[r][2].toString().trim() : '';
            if (aName) {
              teamMap[aName.toLowerCase()] = {
                originalName: aName,
                team: team || 'N.A.'
              };
            }
          }
        }
      }
      Logger.log("Attendance tab loaded: '" + foundAttendanceSheetName + "' | Records parsed: " + Object.keys(teamMap).length);
    } catch (e) {
      Logger.log("Failed to load Attendance team: " + e.toString());
    }

    // E. Merge records (Strictly matches active roster in Attendance AND Details sheet)
    var interns = [];
    var attendanceKeys = Object.keys(teamMap);
    var matchCount = 0;
    for (var i = 0; i < attendanceKeys.length; i++) {
      var key = attendanceKeys[i];
      var tRow = teamMap[key];
      var dRow = detailsMap[key];
      
      // Skip if the intern is not registered in the Details (interns and data) sheet
      if (!dRow) {
        continue;
      }

      var oRow = overviewMap[key] || {};
      var ratingVal = ratingsMap[key] !== undefined ? ratingsMap[key] : null;

      if (ratingVal !== null) {
        matchCount++;
      }

      interns.push({
        name:          dRow.name,
        internCode:    dRow.internCode,
        email:         dRow.email,
        mobile:        dRow.mobile,
        domain:        dRow.domain,
        startDate:     oRow.startDate          || '',
        endDate:       oRow.endDate            || '',
        extensionDate: oRow.endDateIfExtension || 'N.A.',
        sentMessages:  oRow.warningLog         || '',
        rating:        ratingVal !== null ? ratingVal : 'N.A.',
        team:          tRow.team
      });
    }
    Logger.log("Merge Complete | Active in both sheets: " + interns.length + " | Matched Ratings: " + matchCount);

    // Sort alphabetically
    interns.sort(function(a, b) { return a.name.localeCompare(b.name); });

    // F. Save to CacheManager for 2 hours
    CacheManager.putLarge('dispatcher_intern_list', interns, 7200);

    return { success: true, data: interns };
  } catch (err) {
    Logger.log("Failed to fetch interns: " + err.toString());
    // Return a fallback mock list so the web app works immediately for testing
    var fallbackList = [
      {
        name: "Aarav Sharma (Demo)",
        internCode: "INT-2026-001",
        email: "aarav@example.com",
        mobile: "919876543210",
        domain: "Web Development",
        startDate: "01/08/2026",
        endDate: "31/08/2026",
        extensionDate: "N.A.",
        sentMessages: "05/08/2026 : Warning\n10/08/2026 : Warning",
        rating: 7.95
      },
      {
        name: "Isha Patel (Demo)",
        internCode: "INT-2026-002",
        email: "isha@example.com",
        mobile: "918765432109",
        domain: "Digital Marketing",
        startDate: "15/07/2026",
        endDate: "20/08/2026",
        extensionDate: "25/08/2026",
        sentMessages: "",
        rating: 5.50
      },
      {
        name: "Rohan Verma (Demo)",
        internCode: "INT-2026-003",
        email: "rohan@example.com",
        mobile: "917654321098",
        domain: "Data Science",
        startDate: "01/08/2026",
        endDate: "31/08/2026",
        extensionDate: "N.A.",
        sentMessages: "12/08/2026 : Completion",
        rating: 8.75
      }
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
 * Flushes the dispatcher cache
 */
function clearInternsCache() {
  try {
    CacheManager.removeLarge('dispatcher_intern_list');
    return { success: true };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

/**
 * Force clear cache and load fresh intern data
 */
function refreshDispatcherCache() {
  clearInternsCache();
  return getInterns();
}

// ==========================================
// SPREADSHEET LOGGING
// ==========================================

/**
 * Logs a message event directly to Column B (Warning Message) on the Overview sheet tab
 */
function logMessageSent(internCode, name, messageType, additionalData) {
  additionalData = additionalData || {};
  try {
    var triggerSs = SpreadsheetApp.openById(TRIGGER_SPREADSHEET_ID);
    var sheet = getSheetByName(triggerSs, 'Overview')
             || getSheetByGid(triggerSs, null, 'overview')
             || triggerSs.getSheets()[0];

    if (!sheet) {
      return { success: false, message: 'Overview sheet tab not found.' };
    }

    var lastRow = sheet.getLastRow();
    if (lastRow < 6) {
      return { success: false, message: 'Overview sheet tab has no data rows.' };
    }

    var nameRange = sheet.getRange(6, 1, lastRow - 5, 1).getValues();
    var searchName = (name || '').toString().trim().toLowerCase();

    var matchedRow = -1;
    for (var i = 0; i < nameRange.length; i++) {
      var sheetName = nameRange[i][0] ? nameRange[i][0].toString().trim().toLowerCase() : '';
      if (sheetName === searchName && searchName !== '') {
        matchedRow = i + 6;
        break;
      }
    }

    if (matchedRow === -1) {
      return { success: false, message: 'Intern "' + name + '" not found in Overview sheet tab.' };
    }

    // Write to Column B (Column 2) - Warning Message
    var cell = sheet.getRange(matchedRow, 2);
    var currentVal = cell.getValue().toString().trim();
    var todayStr = formatDateDMY(new Date());
    var newLog = todayStr + ' : ' + messageType;
    var updatedVal = currentVal ? currentVal + '\n' + newLog : newLog;
    
    cell.setValue(updatedVal);
    
    var archiveStatus = null;
    if (messageType === 'Completion') {
      var archRes = archiveCompletedIntern(internCode, name);
      archiveStatus = archRes.success ? 'Success' : 'Failed: ' + archRes.message;
    } else if (messageType === 'Terminate') {
      var archRes = archiveTerminatedIntern(internCode, name, additionalData.terminationReason);
      archiveStatus = archRes.success ? 'Success' : 'Failed: ' + archRes.message;
    }
    
    // Invalidate cache to force reload next time
    clearInternsCache();

    return { success: true, row: matchedRow, loggedValue: newLog, archiveStatus: archiveStatus };
  } catch (err) {
    return { success: false, message: 'Failed to write logs: ' + err.toString() };
  }
}

/**
 * TEST FUNCTION: Run this in Apps Script Editor to debug fetching issues.
 * It will log details about whether sheets can be opened and read.
 */
function testFetchConnection() {
  Logger.log("=== STARTING FETCH TEST ===");
  
  // Test FETCH_SPREADSHEET_ID
  Logger.log("1. Testing FETCH_SPREADSHEET_ID: " + FETCH_SPREADSHEET_ID);
  try {
    var ss = SpreadsheetApp.openById(FETCH_SPREADSHEET_ID);
    Logger.log("   - Success: Opened Spreadsheet successfully.");
    var firstSheet = ss.getSheets()[0];
    var lastRow = firstSheet.getLastRow();
    Logger.log("   - Details tab name: '" + firstSheet.getName() + "' | Row count: " + lastRow);
    var detailsNames = firstSheet.getRange(2, 3, Math.min(10, lastRow - 1), 1).getValues();
    Logger.log("   - Sample Names in Details tab: " + JSON.stringify(detailsNames.map(function(r) { return r[0]; })));
  } catch (e) {
    Logger.log("   - Details error: " + e.toString());
  }

  // Test TRIGGER_SPREADSHEET_ID Ratings tab
  Logger.log("\n2. Testing TRIGGER_SPREADSHEET_ID Ratings tab: " + TRIGGER_SPREADSHEET_ID);
  try {
    var ss = SpreadsheetApp.openById(TRIGGER_SPREADSHEET_ID);
    var sheets = ss.getSheets();
    Logger.log("   - Success: Opened Trigger Spreadsheet. Available tabs:");
    for (var i = 0; i < sheets.length; i++) {
      Logger.log("     * Tab index " + i + ": name = '" + sheets[i].getName() + "' (ID: " + sheets[i].getSheetId() + ")");
    }
    var ratingsSheet = getSheetByName(ss, '1 \uD83D\uDD12 Ratings')
                    || getSheetByName(ss, 'Ratings')
                    || getSheetByGid(ss, 1101940198, 'ratings')
                    || (sheets.length > 1 ? sheets[1] : null);
    if (ratingsSheet) {
      Logger.log("   - Selected Ratings sheet: '" + ratingsSheet.getName() + "' (ID: " + ratingsSheet.getSheetId() + ")");
      var ratingsLastRow = ratingsSheet.getLastRow();
      Logger.log("   - Ratings tab row count: " + ratingsLastRow);
      if (ratingsLastRow >= 6) {
        var ratingsNames = ratingsSheet.getRange(6, 1, Math.min(10, ratingsLastRow - 5), 2).getValues();
        Logger.log("   - Sample Names & Ratings from Ratings tab: " + JSON.stringify(ratingsNames));
      } else {
        Logger.log("   - WARNING: Ratings tab row count is less than 6.");
      }
    } else {
      Logger.log("   - ERROR: Ratings sheet tab could not be found.");
    }
  } catch (e) {
    Logger.log("   - Ratings error: " + e.toString());
  }
  
  // Run getInterns and check if ratings are matched
  Logger.log("\n3. Testing getInterns() execution:");
  try {
    clearInternsCache(); // clear cache to test fresh sheets read
    var res = getInterns();
    Logger.log("   - getInterns() result success = " + res.success);
    if (res.success && res.data) {
      var matchedCount = res.data.filter(function(it) { return it.rating !== 'N.A.'; }).length;
      Logger.log("   - Total interns: " + res.data.length);
      Logger.log("   - Interns with matched Ratings: " + matchedCount);
      if (res.data.length > 0) {
        Logger.log("   - Sample matched interns (first 3): " + JSON.stringify(res.data.slice(0, 3)));
      }
    } else {
      Logger.log("   - getInterns() failed: " + res.message);
    }
  } catch (e) {
    Logger.log("   - CRITICAL ERROR running getInterns(): " + e.toString());
  }
  Logger.log("=== FETCH TEST FINISHED ===");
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

/**
 * Automatically archives a completed intern's details and daily attendance history.
 */
function archiveCompletedIntern(internCode, name) {
  try {
    var triggerSs = SpreadsheetApp.openById(TRIGGER_SPREADSHEET_ID);
    var attSheet = getSheetByName(triggerSs, '5 Attendance')
                || getSheetByName(triggerSs, 'Attendance')
                || getSheetByName(triggerSs, 'Attendence')
                || getSheetByGid(triggerSs, 1414913815, 'attendance')
                || triggerSs.getSheets()[0];
    
    if (!attSheet) {
      return { success: false, message: "Attendance sheet tab not found." };
    }
    
    var attLastRow = attSheet.getLastRow();
    var attLastCol = attSheet.getLastColumn();
    if (attLastRow < 6) {
      return { success: false, message: "Attendance sheet has no data rows." };
    }
    
    var attNamesAndCodes = attSheet.getRange(6, 1, attLastRow - 5, 2).getValues();
    var internRowIndex = -1;
    var searchCode = (internCode || '').toString().trim().toLowerCase();
    var searchName = (name || '').toString().trim().toLowerCase();
    
    for (var r = 0; r < attNamesAndCodes.length; r++) {
      var rowName = attNamesAndCodes[r][0] ? attNamesAndCodes[r][0].toString().trim().toLowerCase() : '';
      var rowCode = attNamesAndCodes[r][1] ? attNamesAndCodes[r][1].toString().trim().toLowerCase() : '';
      if ((searchCode !== '' && searchCode === rowCode) || (searchName !== '' && searchName === rowName)) {
        internRowIndex = r + 6;
        break;
      }
    }
    
    if (internRowIndex === -1) {
      return { success: false, message: "Intern not found in Attendance sheet." };
    }
    
    var exactName = attSheet.getRange(internRowIndex, 1).getValue() || name;
    var pCount = attSheet.getRange(internRowIndex, 4).getValue();
    var elCount = attSheet.getRange(internRowIndex, 5).getValue();
    var aCount = attSheet.getRange(internRowIndex, 6).getValue();
    var lateDays = attSheet.getRange(internRowIndex, 7).getValue();
    
    // Get Rating
    var ratingsSheet = getSheetByName(triggerSs, '1 \uD83D\uDD12 Ratings')
                    || getSheetByName(triggerSs, 'Ratings')
                    || getSheetByGid(triggerSs, 1101940198, 'ratings')
                    || (triggerSs.getSheets().length > 1 ? triggerSs.getSheets()[1] : null);
    var ratingVal = 'N.A.';
    if (ratingsSheet) {
      var ratLastRow = ratingsSheet.getLastRow();
      if (ratLastRow >= 6) {
        var ratValues = ratingsSheet.getRange(6, 1, ratLastRow - 5, 2).getValues();
        for (var i = 0; i < ratValues.length; i++) {
          var ratName = ratValues[i][0] ? ratValues[i][0].toString().trim().toLowerCase() : '';
          if (ratName === searchName && searchName !== '') {
            var rVal = parseFloat(ratValues[i][1]);
            if (!isNaN(rVal)) {
              ratingVal = rVal;
            }
            break;
          }
        }
      }
    }
    
    // Open Archive Spreadsheet
    var ARCHIVE_SPREADSHEET_ID = '16nKZbFc_8bKr0NJhnhwQ9Tlu11mYfgIGk0Fx0II4cDs';
    var archiveSs = SpreadsheetApp.openById(ARCHIVE_SPREADSHEET_ID);
    var archiveSheet = getSheetByName(archiveSs, 'Completed Interns')
                    || getSheetByName(archiveSs, 'Completed')
                    || archiveSs.getSheets()[0];
    
    if (!archiveSheet) {
      return { success: false, message: "Archive sheet tab not found." };
    }
    
    var archLastCol = archiveSheet.getLastColumn();
    var archHeaders = [];
    if (archLastCol >= 9) {
      archHeaders = archiveSheet.getRange(2, 9, 1, archLastCol - 8).getValues()[0];
    }
    
    var attDateMap = {};
    var attInternValues = [];
    if (attLastCol >= 9) {
      var attHeaders = attSheet.getRange(5, 9, 1, attLastCol - 8).getValues()[0];
      for (var c = 0; c < attHeaders.length; c++) {
        var dateKey = parseDateToKey(attHeaders[c]);
        if (dateKey) {
          attDateMap[dateKey] = c + 9;
        }
      }
      attInternValues = attSheet.getRange(internRowIndex, 9, 1, attLastCol - 8).getValues()[0];
    }
    
    var todayStr = Utilities.formatDate(new Date(), 'GMT+05:30', 'dd/MM/yyyy');
    var newRow = [
      todayStr,
      exactName,
      ratingVal,
      pCount,
      elCount,
      aCount,
      lateDays,
      "" // Leave Reason column blank
    ];
    
    for (var c = 0; c < archHeaders.length; c++) {
      var dateKey = parseDateToKey(archHeaders[c]);
      var val = "";
      if (dateKey && attDateMap[dateKey]) {
        var attIndex = attDateMap[dateKey] - 9;
        val = attInternValues[attIndex];
      }
      newRow.push(val);
    }
    
    archiveSheet.appendRow(newRow);
    Logger.log("Archived completed intern: " + exactName);
    return { success: true, message: "Intern successfully archived to Completed Interns sheet." };
    
  } catch (e) {
    Logger.log("Failed to archive intern: " + e.toString());
    return { success: false, message: "Archival error: " + e.toString() };
  }
}

/**
 * Automatically archives a terminated intern's details, reason, and daily attendance history.
 */
function archiveTerminatedIntern(internCode, name, reason) {
  try {
    var triggerSs = SpreadsheetApp.openById(TRIGGER_SPREADSHEET_ID);
    var attSheet = getSheetByName(triggerSs, '5 Attendance')
                || getSheetByName(triggerSs, 'Attendance')
                || getSheetByName(triggerSs, 'Attendence')
                || getSheetByGid(triggerSs, 1414913815, 'attendance')
                || triggerSs.getSheets()[0];
    
    if (!attSheet) {
      return { success: false, message: "Attendance sheet tab not found." };
    }
    
    var attLastRow = attSheet.getLastRow();
    var attLastCol = attSheet.getLastColumn();
    if (attLastRow < 6) {
      return { success: false, message: "Attendance sheet has no data rows." };
    }
    
    var attNamesAndCodes = attSheet.getRange(6, 1, attLastRow - 5, 2).getValues();
    var internRowIndex = -1;
    var searchCode = (internCode || '').toString().trim().toLowerCase();
    var searchName = (name || '').toString().trim().toLowerCase();
    
    for (var r = 0; r < attNamesAndCodes.length; r++) {
      var rowName = attNamesAndCodes[r][0] ? attNamesAndCodes[r][0].toString().trim().toLowerCase() : '';
      var rowCode = attNamesAndCodes[r][1] ? attNamesAndCodes[r][1].toString().trim().toLowerCase() : '';
      if ((searchCode !== '' && searchCode === rowCode) || (searchName !== '' && searchName === rowName)) {
        internRowIndex = r + 6;
        break;
      }
    }
    
    if (internRowIndex === -1) {
      return { success: false, message: "Intern not found in Attendance sheet." };
    }
    
    var exactName = attSheet.getRange(internRowIndex, 1).getValue() || name;
    
    // Get Rating
    var ratingsSheet = getSheetByName(triggerSs, '1 \uD83D\uDD12 Ratings')
                    || getSheetByName(triggerSs, 'Ratings')
                    || getSheetByGid(triggerSs, 1101940198, 'ratings')
                    || (triggerSs.getSheets().length > 1 ? triggerSs.getSheets()[1] : null);
    var ratingVal = 'N.A.';
    if (ratingsSheet) {
      var ratLastRow = ratingsSheet.getLastRow();
      if (ratLastRow >= 6) {
        var ratValues = ratingsSheet.getRange(6, 1, ratLastRow - 5, 2).getValues();
        for (var i = 0; i < ratValues.length; i++) {
          var ratName = ratValues[i][0] ? ratValues[i][0].toString().trim().toLowerCase() : '';
          if (ratName === searchName && searchName !== '') {
            var rVal = parseFloat(ratValues[i][1]);
            if (!isNaN(rVal)) {
              ratingVal = rVal;
            }
            break;
          }
        }
      }
    }
    
    // Open Archive Spreadsheet
    var ARCHIVE_SPREADSHEET_ID = '16nKZbFc_8bKr0NJhnhwQ9Tlu11mYfgIGk0Fx0II4cDs';
    var archiveSs = SpreadsheetApp.openById(ARCHIVE_SPREADSHEET_ID);
    var archiveSheet = getSheetByName(archiveSs, 'Terminated Interns')
                    || getSheetByName(archiveSs, 'Terminated')
                    || (archiveSs.getSheets().length > 1 ? archiveSs.getSheets()[1] : archiveSs.getSheets()[0]);
    
    if (!archiveSheet) {
      return { success: false, message: "Archive sheet tab (Terminated Interns) not found." };
    }
    
    var archLastCol = archiveSheet.getLastColumn();
    var archHeaders = [];
    if (archLastCol >= 5) {
      // Row 1 contains date headers for Terminated Interns
      archHeaders = archiveSheet.getRange(1, 5, 1, archLastCol - 4).getValues()[0];
    }
    
    var attDateMap = {};
    var attInternValues = [];
    if (attLastCol >= 9) {
      var attHeaders = attSheet.getRange(5, 9, 1, attLastCol - 8).getValues()[0];
      for (var c = 0; c < attHeaders.length; c++) {
        var dateKey = parseDateToKey(attHeaders[c]);
        if (dateKey) {
          attDateMap[dateKey] = c + 9;
        }
      }
      attInternValues = attSheet.getRange(internRowIndex, 9, 1, attLastCol - 8).getValues()[0];
    }
    
    var todayStr = Utilities.formatDate(new Date(), 'GMT+05:30', 'dd/MM/yyyy');
    var newRow = [
      todayStr,
      exactName,
      ratingVal,
      reason || ""
    ];
    
    for (var c = 0; c < archHeaders.length; c++) {
      var dateKey = parseDateToKey(archHeaders[c]);
      var val = "";
      if (dateKey && attDateMap[dateKey]) {
        var attIndex = attDateMap[dateKey] - 9;
        val = attInternValues[attIndex];
      }
      newRow.push(val);
    }
    
    archiveSheet.appendRow(newRow);
    Logger.log("Archived terminated intern: " + exactName);
    return { success: true, message: "Intern successfully archived to Terminated Interns sheet." };
    
  } catch (e) {
    Logger.log("Failed to archive terminated intern: " + e.toString());
    return { success: false, message: "Archival error: " + e.toString() };
  }
}

/**
 * Standardizes a sheet date value to "dd/MM/yyyy" string key.
 */
function parseDateToKey(dateVal) {
  if (!dateVal) return '';
  if (dateVal instanceof Date) {
    var day = ('0' + dateVal.getDate()).slice(-2);
    var month = ('0' + (dateVal.getMonth() + 1)).slice(-2);
    var year = dateVal.getFullYear();
    return day + '/' + month + '/' + year;
  }
  var str = dateVal.toString().trim();
  var parts = str.split('/');
  if (parts.length === 3) {
    var d = parseInt(parts[0], 10);
    var m = parseInt(parts[1], 10);
    var y = parseInt(parts[2], 10);
    if (!isNaN(d) && !isNaN(m) && !isNaN(y)) {
      return ('0' + d).slice(-2) + '/' + ('0' + m).slice(-2) + '/' + y;
    }
  }
  try {
    var parsedDate = new Date(str);
    if (!isNaN(parsedDate.getTime())) {
      var day = ('0' + parsedDate.getDate()).slice(-2);
      var month = ('0' + (parsedDate.getMonth() + 1)).slice(-2);
      var year = parsedDate.getFullYear();
      return day + '/' + month + '/' + year;
    }
  } catch (e) {}
  return str;
}

/**
 * Test function to verify completed intern auto-archiving.
 */
function testArchivalProcess() {
  Logger.log("=== STARTING ARCHIVAL PROCESS TEST ===");
  try {
    // Let's find an intern in the attendance list to simulate completing
    var result = getInterns();
    if (!result.success || !result.data || result.data.length === 0) {
      Logger.log("No interns loaded, cannot run test.");
      return;
    }
    
    // Pick the first intern or a specific one for testing
    var testIntern = result.data[0];
    Logger.log("Testing Completed Intern auto-archiving for: " + testIntern.name + " (" + testIntern.internCode + ")");
    var archCompRes = archiveCompletedIntern(testIntern.internCode, testIntern.name);
    Logger.log("archiveCompletedIntern result: " + JSON.stringify(archCompRes));
    
    Logger.log("Testing Terminated Intern auto-archiving for: " + testIntern.name + " (" + testIntern.internCode + ")");
    var archTermRes = archiveTerminatedIntern(testIntern.internCode, testIntern.name, "Test reason: Exceeded warnings & unresponsiveness");
    Logger.log("archiveTerminatedIntern result: " + JSON.stringify(archTermRes));
    
  } catch (e) {
    Logger.log("CRITICAL ERROR during archival test: " + e.toString());
  }
  Logger.log("=== ARCHIVAL PROCESS TEST FINISHED ===");
}


