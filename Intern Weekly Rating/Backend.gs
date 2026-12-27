/**
 * Ratings System - Backend GS
 * Handles calculation of weekly intern ratings and writes final scores.
 */

// ==========================================
// CONFIGURATION & GLOBAL CONSTANTS
// ==========================================
var MASTER_SPREADSHEET_ID = '1hDFLorlFxMUlKhvimVO4aVgYRKJ7r-raC9ZNr7uo7Jc';
var AI_ASSESSMENT_SPREADSHEET_ID = '1T-wX93Ec3GnD_n5uPSUz9x6ltCuHO_B_viDItuGeNJY';
var LEAGUES_SPREADSHEET_ID = '183_92E47k4DytqGQGiNYRlqhmvm6HNEwaP7NLJmuaks';

// Timezone configuration (IST)
var TIMEZONE = 'GMT+05:30';

/**
 * doGet serves the Web Portal UI
 */
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Intern Ratings Portal')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Get spreadsheets helpers
 */
function getMasterSpreadsheet() {
  return SpreadsheetApp.openById(MASTER_SPREADSHEET_ID);
}

function getRatingsSheet() {
  var ss = getMasterSpreadsheet();
  var sheet = ss.getSheetByName('Ratings');
  if (!sheet) {
    // Fallback to finding tab with name containing 'rating'
    var sheets = ss.getSheets();
    for (var i = 0; i < sheets.length; i++) {
      if (sheets[i].getName().toLowerCase().indexOf('rating') !== -1) {
        return sheets[i];
      }
    }
  }
  return sheet || ss.getSheets()[1]; // Fallback to index 1
}

function getAttendanceSheet() {
  var ss = getMasterSpreadsheet();
  var sheet = ss.getSheetByName('Attendance');
  if (!sheet) {
    var sheets = ss.getSheets();
    for (var i = 0; i < sheets.length; i++) {
      if (sheets[i].getName().toLowerCase().indexOf('attendance') !== -1) {
        return sheets[i];
      }
    }
  }
  return sheet || ss.getSheets()[0]; // Fallback to index 0
}

/**
 * Parses variable cell date value into Date object
 */
function parseDate(val) {
  if (val instanceof Date) return val;
  if (!val) return null;
  var str = val.toString().trim();
  if (!str) return null;
  
  // Try dd/MM/yyyy
  var parts = str.split('/');
  if (parts.length === 3) {
    var day = parseInt(parts[0], 10);
    var month = parseInt(parts[1], 10) - 1;
    var year = parseInt(parts[2], 10);
    return new Date(year, month, day);
  }
  
  // Try yyyy-MM-dd
  parts = str.split('-');
  if (parts.length === 3) {
    if (parts[0].length === 4) {
      var year = parseInt(parts[0], 10);
      var month = parseInt(parts[1], 10) - 1;
      var day = parseInt(parts[2], 10);
      return new Date(year, month, day);
    } else if (parts[2].length === 4) {
      var day = parseInt(parts[0], 10);
      var month = parseInt(parts[1], 10) - 1;
      var year = parseInt(parts[2], 10);
      return new Date(year, month, day);
    }
  }
  
  var d = new Date(str);
  if (!isNaN(d.getTime())) return d;
  return null;
}

function getMidnightDate(d) {
  var nd = new Date(d);
  nd.setHours(0, 0, 0, 0);
  return nd;
}

function cleanName(name) {
  if (!name) return '';
  return name.toString().toLowerCase().trim().replace(/\s+/g, ' ');
}

/**
 * Fetches available Sunday dates from Row 4 of Ratings sheet
 */
function getWeeksList() {
  try {
    var sheet = getRatingsSheet();
    var lastCol = sheet.getLastColumn();
    if (lastCol < 3) return [];
    
    var row4Values = sheet.getRange(4, 3, 1, lastCol - 2).getValues()[0];
    var row5Values = sheet.getRange(5, 3, 1, lastCol - 2).getValues()[0];
    var weeks = [];
    
    for (var i = 0; i < row4Values.length; i++) {
      var cellVal4 = row4Values[i];
      var cellVal5 = row5Values[i];
      
      var dateObj = parseDate(cellVal5) || parseDate(cellVal4);
      if (dateObj) {
        var formatted = Utilities.formatDate(dateObj, TIMEZONE, "dd/MM/yyyy");
        weeks.push({
          dateStr: formatted,
          colIndex: 3 + i
        });
      }
    }
    
    return weeks;
  } catch (err) {
    Logger.log("Error in getWeeksList: " + err.toString());
    return [];
  }
}

/**
 * Fetches threaded comments for a specific sheet and returns them mapped by "col_row"
 */
function getCellCommentsMap(spreadsheetId, sheetId) {
  var commentsMap = {};
  var error = "";
  try {
    var url = "https://sheets.googleapis.com/v4/spreadsheets/" + spreadsheetId + 
              "?commentsViewMode=COMMENTS_VIEW_MODE_INCLUDED" + 
              "&fields=sheets(properties(sheetId),commentAnchors),comments";
    
    var response = UrlFetchApp.fetch(url, {
      headers: {
        "Authorization": "Bearer " + ScriptApp.getOAuthToken()
      },
      muteHttpExceptions: true
    });
    
    var respCode = response.getResponseCode();
    if (respCode !== 200) {
      var errText = response.getContentText();
      Logger.log("Sheets API comments error: " + errText);
      if (errText.indexOf("API_KEY_ANDROID_APPLICATION_BLOCKED") !== -1 || 
          errText.indexOf("disabled") !== -1 || 
          errText.indexOf("not enabled") !== -1 ||
          respCode === 403) {
        error = "Google Sheets API is not enabled in this Apps Script project. To fix this and display cell comments, please click '+' next to 'Services' on the left sidebar of the Apps Script editor, select 'Google Sheets API', and click 'Add'.";
      } else {
        error = "Could not fetch cell comments. API Response: " + errText;
      }
      return { map: commentsMap, error: error };
    }
    
    var data = JSON.parse(response.getContentText());
    if (!data.sheets || !data.comments) {
      return { map: commentsMap, error: "" };
    }
    
    // 1. Build anchorId to cell mapping
    var anchorToCell = {};
    for (var i = 0; i < data.sheets.length; i++) {
      var sheet = data.sheets[i];
      if (sheet.properties && sheet.properties.sheetId === sheetId) {
        var anchors = sheet.commentAnchors || [];
        for (var j = 0; j < anchors.length; j++) {
          var anchor = anchors[j];
          if (anchor.anchorId && anchor.range) {
            var r = anchor.range.startRowIndex + 1; // Convert 0-based to 1-based
            var c = anchor.range.startColumnIndex + 1; // Convert 0-based to 1-based
            anchorToCell[anchor.anchorId] = { row: r, col: c };
          }
        }
      }
    }
    
    // 2. Map threads to cells
    for (var i = 0; i < data.comments.length; i++) {
      var thread = data.comments[i];
      if (thread.anchorId && anchorToCell[thread.anchorId]) {
        var cell = anchorToCell[thread.anchorId];
        var cellKey = cell.col + "_" + cell.row;
        
        var threadComments = thread.comments || [];
        var messages = [];
        for (var j = 0; j < threadComments.length; j++) {
          if (threadComments[j].content) {
            messages.push(threadComments[j].content.trim());
          }
        }
        
        if (messages.length > 0) {
          commentsMap[cellKey] = messages.join("\n");
        }
      }
    }
  } catch (err) {
    Logger.log("Failed to getCellCommentsMap: " + err.toString());
    error = "Failed to fetch cell comments: " + err.toString();
  }
  return { map: commentsMap, error: error };
}

/**
 * Calculates ratings details for a selected Sunday date
 */
function fetchWeeklyData(sundayDateStr) {
  try {
    var selectedSunday = parseDate(sundayDateStr);
    if (!selectedSunday) {
      throw new Error("Invalid Sunday Date format: " + sundayDateStr);
    }
    var midnightSunday = getMidnightDate(selectedSunday);
    
    // Week ranges
    // Monday = Sunday - 6 days
    var monday = new Date(midnightSunday);
    monday.setDate(monday.getDate() - 6);
    // Saturday = Sunday - 1 day
    var saturday = new Date(midnightSunday);
    saturday.setDate(saturday.getDate() - 1);
    
    // 1. Fetch Interns from Ratings sheet (Column A, Row 6 onwards)
    var ratingsSheet = getRatingsSheet();
    var lastRowRatings = ratingsSheet.getLastRow();
    if (lastRowRatings < 6) {
      return { success: false, message: "No interns found in Ratings sheet." };
    }
    
    var internsList = [];
    var namesRatings = ratingsSheet.getRange(6, 1, lastRowRatings - 5, 1).getValues();
    
    // Find selected Sunday's column index
    var weeks = getWeeksList();
    var colIndex = -1;
    for (var i = 0; i < weeks.length; i++) {
      if (weeks[i].dateStr === sundayDateStr) {
        colIndex = weeks[i].colIndex;
        break;
      }
    }
    
    var existingScores = [];
    var existingNotes = [];
    var commentsMap = {};
    var commentsError = "";
    if (colIndex !== -1) {
      existingScores = ratingsSheet.getRange(6, colIndex, lastRowRatings - 5, 1).getValues();
      existingNotes = ratingsSheet.getRange(6, colIndex, lastRowRatings - 5, 1).getNotes();
      try {
        var commentsResult = getCellCommentsMap(MASTER_SPREADSHEET_ID, ratingsSheet.getSheetId());
        commentsMap = commentsResult.map;
        commentsError = commentsResult.error || "";
      } catch (e) {
        commentsError = "Failed to fetch comments: " + e.toString();
      }
    }
    
    for (var idx = 0; idx < namesRatings.length; idx++) {
      var nameVal = namesRatings[idx][0] ? namesRatings[idx][0].toString().trim() : '';
      if (!nameVal || nameVal.toLowerCase() === 'name') continue;
      
      // Filter out stats and header rows
      var lowerName = nameVal.toLowerCase();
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
      
      var existingVal = (colIndex !== -1 && existingScores[idx]) ? existingScores[idx][0] : '';
      var existingNote = (colIndex !== -1 && existingNotes[idx]) ? existingNotes[idx][0] : '';
      var existingComment = (colIndex !== -1) ? (commentsMap[colIndex + "_" + (idx + 6)] || '') : '';
      
      internsList.push({
        name: nameVal,
        cleanName: cleanName(nameVal),
        rowIndex: idx + 6,
        existingScore: existingVal !== '' ? parseFloat(existingVal) : null,
        existingNote: existingNote,
        existingComment: existingComment
      });
    }
    
    // 2. Scan Attendance Sheet
    var attendanceSheet = getAttendanceSheet();
    var lastColAtt = attendanceSheet.getLastColumn();
    var lastRowAtt = attendanceSheet.getLastRow();
    
    var attColumns = [];
    if (lastColAtt >= 2) {
      var headerRow5 = attendanceSheet.getRange(5, 1, 1, lastColAtt).getValues()[0];
      for (var col = 1; col < headerRow5.length; col++) {
        var hDate = parseDate(headerRow5[col]);
        if (hDate) {
          var midnightHDate = getMidnightDate(hDate);
          if (midnightHDate >= monday && midnightHDate <= saturday) {
            attColumns.push({
              colIndex: col + 1,
              dateStr: Utilities.formatDate(hDate, TIMEZONE, "dd/MM/yyyy")
            });
          }
        }
      }
    }
    
    // Fetch all attendance cells for rapid memory processing
    var attendanceData = {};
    if (attColumns.length > 0 && lastRowAtt >= 6) {
      var namesAtt = attendanceSheet.getRange(6, 1, lastRowAtt - 5, 1).getValues();
      
      for (var k = 0; k < attColumns.length; k++) {
        var colIdx = attColumns[k].colIndex;
        var colValues = attendanceSheet.getRange(6, colIdx, lastRowAtt - 5, 1).getValues();
        
        for (var r = 0; r < namesAtt.length; r++) {
          var cleanAttName = cleanName(namesAtt[r][0]);
          if (!cleanAttName) continue;
          
          if (!attendanceData[cleanAttName]) {
            attendanceData[cleanAttName] = [];
          }
          attendanceData[cleanAttName].push(colValues[r][0]);
        }
      }
    }
    
    // 3. Scan AI Assessment responses
    var aiSheet = SpreadsheetApp.openById(AI_ASSESSMENT_SPREADSHEET_ID).getSheets()[0];
    var aiValues = aiSheet.getDataRange().getValues();
    
    var aiTimestampCol = 0;
    var aiNameCol = 4; // Column E default
    if (aiValues.length > 0) {
      var headers = aiValues[0];
      for (var c = 0; c < headers.length; c++) {
        var hLower = headers[c].toString().toLowerCase().trim();
        if (hLower === 'timestamp') aiTimestampCol = c;
        if (hLower === 'name') aiNameCol = c;
      }
    }
    
    var aiSubmissions = {};
    for (var r = 1; r < aiValues.length; r++) {
      var row = aiValues[r];
      var nameKey = cleanName(row[aiNameCol]);
      var ts = parseDate(row[aiTimestampCol]);
      if (nameKey && ts) {
        if (!aiSubmissions[nameKey]) {
          aiSubmissions[nameKey] = [];
        }
        aiSubmissions[nameKey].push(ts);
      }
    }
    
    // 4. Scan Leagues responses
    var leaguesSheet = SpreadsheetApp.openById(LEAGUES_SPREADSHEET_ID).getSheets()[0];
    var leaguesValues = leaguesSheet.getDataRange().getValues();
    
    var leaguesTimestampCol = 0;
    var leaguesNameCol = 2; // Column C default
    if (leaguesValues.length > 0) {
      var headers = leaguesValues[0];
      for (var c = 0; c < headers.length; c++) {
        var hLower = headers[c].toString().toLowerCase().trim();
        if (hLower === 'timestamp') leaguesTimestampCol = c;
        if (hLower === 'name') leaguesNameCol = c;
      }
    }
    
    var leaguesSubmissions = {};
    for (var r = 1; r < leaguesValues.length; r++) {
      var row = leaguesValues[r];
      var nameKey = cleanName(row[leaguesNameCol]);
      var ts = parseDate(row[leaguesTimestampCol]);
      if (nameKey && ts) {
        if (!leaguesSubmissions[nameKey]) {
          leaguesSubmissions[nameKey] = [];
        }
        leaguesSubmissions[nameKey].push(ts);
      }
    }
    
    // 5. Calculate Final Data Objects
    var finalResult = [];
    
    for (var i = 0; i < internsList.length; i++) {
      var intern = internsList[i];
      var cName = intern.cleanName;
      
      // A. Attendance Calculations
      var attList = attendanceData[cName] || [];
      var presentCount = 0;
      var absentCount = 0;
      var leaveCount = 0;
      
      for (var j = 0; j < attList.length; j++) {
        var val = (attList[j] || '').toString().toLowerCase().trim();
        if (val === 'p' || val === 'present') {
          presentCount++;
        } else if (val === 'leave' || val === 'l' || val === 'exam leave' || val.indexOf('leave') !== -1) {
          leaveCount++;
        } else {
          absentCount++;
        }
      }
      
      // Out of 6: deduct 1 for each absent day
      var attendanceScore = Math.max(0, 6 - absentCount);
      
      // B. AI Assessment Calculation (1 response in the calendar month)
      var internAiList = aiSubmissions[cName] || [];
      var aiMonthlyCount = 0;
      for (var j = 0; j < internAiList.length; j++) {
        var d = internAiList[j];
        if (d.getMonth() === selectedSunday.getMonth() && d.getFullYear() === selectedSunday.getFullYear()) {
          aiMonthlyCount++;
        }
      }
      var aiAssessmentScore = aiMonthlyCount >= 1 ? 1 : 0;
      
      // C. Leagues Calculation (at least 2 responses in the selected week: Monday to Sunday)
      var internLeaguesList = leaguesSubmissions[cName] || [];
      var leaguesWeeklyCount = 0;
      for (var j = 0; j < internLeaguesList.length; j++) {
        var d = getMidnightDate(internLeaguesList[j]);
        if (d >= monday && d <= midnightSunday) {
          leaguesWeeklyCount++;
        }
      }
      var leaguesScore = leaguesWeeklyCount >= 2 ? 1 : 0;
      
      // D. All Criteria Met Score (Present all days (absentCount == 0), AI >= 1, Leagues >= 1)
      var allCriteriaScore = (absentCount === 0 && aiAssessmentScore === 1 && leaguesScore === 1) ? 1 : 0;
      
      // E. Calculate pre-filled manual score
      var manualScore = 0.0;
      if (intern.existingScore !== null) {
        var autoTotal = attendanceScore + aiAssessmentScore + leaguesScore + allCriteriaScore;
        var diff = intern.existingScore - autoTotal;
        if (diff >= 0) {
          manualScore = parseFloat(diff.toFixed(2));
        } else {
          manualScore = 0.0;
        }
      }
      
      finalResult.push({
        name: intern.name,
        rowIndex: intern.rowIndex,
        attendanceDetails: "Presents: " + presentCount + ", Leaves: " + leaveCount + ", Absents: " + absentCount,
        attendanceScore: attendanceScore,
        aiAssessmentCount: aiMonthlyCount,
        aiAssessmentScore: aiAssessmentScore,
        leaguesCount: leaguesWeeklyCount,
        leaguesScore: leaguesScore,
        allCriteriaScore: allCriteriaScore,
        manualScore: manualScore,
        existingScore: intern.existingScore,
        existingNote: intern.existingNote,
        existingComment: intern.existingComment
      });
    }
    
    return {
      success: true,
      sundayDateStr: sundayDateStr,
      data: finalResult,
      commentsError: commentsError
    };
    
  } catch (err) {
    Logger.log("Error in fetchWeeklyData: " + err.toString());
    return { success: false, message: "Failed to fetch ratings details: " + err.toString() };
  }
}

/**
 * Saves and writes the weekly ratings back to the spreadsheet
 */
function submitWeeklyRatings(sundayDateStr, ratingsList) {
  try {
    var sheet = getRatingsSheet();
    var weeks = getWeeksList();
    var colIndex = -1;
    
    for (var i = 0; i < weeks.length; i++) {
      if (weeks[i].dateStr === sundayDateStr) {
        colIndex = weeks[i].colIndex;
        break;
      }
    }
    
    if (colIndex === -1) {
      return { success: false, message: "Date column not found in Ratings sheet: " + sundayDateStr };
    }
    
    // Batch update to avoid quota/performance limits
    var lastRow = sheet.getLastRow();
    var totalRange = sheet.getRange(6, colIndex, lastRow - 5, 1);
    var currentValues = totalRange.getValues();
    var currentNotes = totalRange.getNotes();
    
    // Build names array to double check rows align
    var namesList = sheet.getRange(6, 1, lastRow - 5, 1).getValues();
    
    for (var i = 0; i < ratingsList.length; i++) {
      var updateItem = ratingsList[i];
      var targetRowIndex = updateItem.rowIndex;
      var arrayIdx = targetRowIndex - 6;
      
      // Determine final value and grace ratings based on thresholds
      var calculatedScore = parseFloat(updateItem.totalScore) || 0.0;
      var finalValue;
      var finalGrace = parseFloat(updateItem.manualScore) || 0.0;
      
      if (calculatedScore === 0) {
        finalValue = "leave";
      } else if (calculatedScore < 5.0) {
        var extraGrace = 5.0 - calculatedScore;
        finalGrace = parseFloat((finalGrace + extraGrace).toFixed(1));
        finalValue = 5.0;
      } else {
        finalValue = calculatedScore;
      }
      
      // Fetch cell note at time of submission
      var existingCellNote = "";
      if (arrayIdx >= 0 && arrayIdx < currentNotes.length) {
        existingCellNote = currentNotes[arrayIdx][0] ? currentNotes[arrayIdx][0].toString().trim() : "";
      }
      
      // Preserve original supervisor note (strip previous auto breakdowns)
      var supervisorNote = "";
      if (existingCellNote) {
        var markerIdx = existingCellNote.indexOf("P-");
        if (markerIdx === -1) {
          markerIdx = existingCellNote.indexOf("Present-");
        }
        if (markerIdx === -1) {
          markerIdx = existingCellNote.indexOf("Manual Override applied by Supervisor");
        }
        
        if (markerIdx !== -1) {
          supervisorNote = existingCellNote.substring(0, markerIdx).trim();
        } else {
          supervisorNote = existingCellNote;
        }
      }
      
      // Construct the new breakdown note
      var breakdownNote = "P-" + updateItem.presentCount + "\n" +
        "Ai Assesment: " + (updateItem.aiAssessmentScore === 1 ? "Done" : "Not Done") + "\n" +
        "Leagues: " + updateItem.leaguesCount + "\n" +
        "Grace: " + finalGrace;
      
      var noteText = supervisorNote ? (supervisorNote + "\n\n" + breakdownNote) : breakdownNote;
      
      if (arrayIdx >= 0 && arrayIdx < currentValues.length) {
        // Double check matching name to avoid misaligned cells
        var sheetName = cleanName(namesList[arrayIdx][0]);
        var updateName = cleanName(updateItem.name);
        
        if (sheetName === updateName) {
          currentValues[arrayIdx][0] = finalValue;
          currentNotes[arrayIdx][0] = noteText;
        } else {
          // Fallback searching if row structure shifted
          for (var r = 0; r < namesList.length; r++) {
            if (cleanName(namesList[r][0]) === updateName) {
              // Read current note from the sheet cell
              var fallbackCellNote = sheet.getRange(r + 6, colIndex).getNote().toString().trim();
              var fallbackSupervisorNote = "";
              if (fallbackCellNote) {
                var idxMarker = fallbackCellNote.indexOf("P-");
                if (idxMarker === -1) {
                  idxMarker = fallbackCellNote.indexOf("Present-");
                }
                if (idxMarker === -1) {
                  idxMarker = fallbackCellNote.indexOf("Manual Override applied by Supervisor");
                }
                fallbackSupervisorNote = idxMarker !== -1 ? fallbackCellNote.substring(0, idxMarker).trim() : fallbackCellNote;
              }
              var fallbackNoteText = fallbackSupervisorNote ? (fallbackSupervisorNote + "\n\n" + breakdownNote) : breakdownNote;
              
              sheet.getRange(r + 6, colIndex).setValue(finalValue);
              sheet.getRange(r + 6, colIndex).setNote(fallbackNoteText);
              break;
            }
          }
        }
      }
    }
    
    // Commit the batch values and notes
    totalRange.setValues(currentValues);
    totalRange.setNotes(currentNotes);
    
    return { success: true, message: "Ratings updated successfully for week ending " + sundayDateStr };
  } catch (err) {
    Logger.log("Error in submitWeeklyRatings: " + err.toString());
    return { success: false, message: "Failed to save ratings: " + err.toString() };
  }
}
