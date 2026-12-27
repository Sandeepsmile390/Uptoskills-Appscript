/**
 * Exit Form Response Portal - Backend
 * Serves the web app UI, parses form submissions, and queries ratings and extension records.
 */

// Master Attendance Sheet ID
var TRIGGER_SPREADSHEET_ID = '1hDFLorlFxMUlKhvimVO4aVgYRKJ7r-raC9ZNr7uo7Jc';

// Interns Data & Status Sheet ID
var STATUS_SPREADSHEET_ID = '1V_trDtIPTmjohCAZvo7osDSRKFT2K8DKmvPGBDKybhY';

/**
 * doGet serves the Web App index page
 */
function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Exit Form Response Portal')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Normalizes name values by removing parenthetical designations, punctuation, and spaces
 */
function cleanName(name) {
  if (!name) return "";
  return name.toString()
             .toLowerCase()
             .replace(/\s*\([^)]*\)/g, "") // remove parenthesized content e.g. (Capt), (PH), (TL)
             .replace(/[^a-z0-9]/g, "")    // remove all non-alphanumeric chars
             .trim();
}

/**
 * Fetches all submissions from "Form responses 1" sheet and merges them with Database stats
 */
function getExitSubmissions() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Form responses 1") || ss.getSheets()[0];
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { success: true, data: [] };
    }
    
    var values = sheet.getRange(2, 1, lastRow - 1, 11).getValues();
    
    // Connect to Master Attendance database
    var triggerSs = SpreadsheetApp.openById(TRIGGER_SPREADSHEET_ID);
    
    // Load all ratings
    var ratingsMap = {};
    try {
      var ratingsSheet = getSheetByName(triggerSs, '1 🔐 Ratings')
                      || getSheetByName(triggerSs, 'Ratings')
                      || getSheetByGid(triggerSs, 1101940198, 'ratings');
      if (ratingsSheet) {
        var ratingsLastRow = ratingsSheet.getLastRow();
        if (ratingsLastRow >= 6) {
          var ratingsValues = ratingsSheet.getRange(6, 1, ratingsLastRow - 5, 2).getValues();
          for (var r = 0; r < ratingsValues.length; r++) {
            var rName = ratingsValues[r][0] ? ratingsValues[r][0].toString() : '';
            var val = ratingsValues[r][1];
            var ratingVal = null;
            if (val !== '' && val !== null && val !== undefined) {
              ratingVal = parseFloat(val);
            }
            if (rName) {
              var key = cleanName(rName);
              ratingsMap[key] = (ratingVal !== null && !isNaN(ratingVal)) ? ratingVal.toFixed(2) : 'N/A';
            }
          }
        }
      }
    } catch (e) {
      Logger.log("Ratings read error: " + e.toString());
    }
    
    // Load Overview Extension Day & Date details
    var overviewMap = {};
    try {
      var overviewSheet = getSheetByName(triggerSs, 'Overview')
                       || getSheetByGid(triggerSs, null, 'overview')
                       || triggerSs.getSheets()[0];
      if (overviewSheet) {
        var overviewLastRow = overviewSheet.getLastRow();
        if (overviewLastRow >= 5) {
          var overviewValues = overviewSheet.getRange(1, 1, overviewLastRow, 6).getValues();
          for (var r = 5; r < overviewValues.length; r++) {
            var row = overviewValues[r];
            var oName = row[0] ? row[0].toString() : '';
            if (oName) {
              var key = cleanName(oName);
              overviewMap[key] = {
                startDate:          row[2] ? formatDate(row[2]) : 'N/A',
                endDate:            row[3] ? formatDate(row[3]) : 'N/A',
                extensionDays:      row[4] ? row[4].toString().trim() : 'N/A',
                endDateIfExtension: row[5] ? formatDate(row[5]) : 'N/A'
              };
            }
          }
        }
      }
    } catch (e) {
      Logger.log("Overview read error: " + e.toString());
    }
    
    var list = [];
    for (var i = 0; i < values.length; i++) {
      var row = values[i];
      var name = row[2] ? row[2].toString().trim() : '';
      if (!name) continue;
      
      var key = cleanName(name);
      var rating = ratingsMap[key] || 'N/A';
      var extensionInfo = overviewMap[key] || { startDate: 'N/A', endDate: 'N/A', extensionDays: 'N/A', endDateIfExtension: 'N/A' };
      
      var internCode = row[1] ? row[1].toString().trim() : 'N/A';
      var domain = row[3] ? row[3].toString().trim() : 'N/A';
      var isTL = row[4] ? row[4].toString().trim() : 'No';
      var isCaptain = row[5] ? row[5].toString().trim() : 'No';
      var email = row[6] ? row[6].toString().trim() : 'N/A';
      var gender = row[9] ? row[9].toString().trim() : 'N/A';
      var offerLetterUrl = row[10] ? row[10].toString().trim() : '';
      
      var joinDate = extensionInfo.startDate !== 'N/A' ? extensionInfo.startDate : formatDate(row[7]);
      var endDate = extensionInfo.endDate !== 'N/A' ? extensionInfo.endDate : formatDate(row[8]);
      
      // Build Message
      var message =
        "Official Full Name: " + name + "\n" +
        "Intern Code: " + internCode + "\n" +
        "Project Name : Pragati\n" +
        "Domain Name : " + domain + "\n" +
        "Team Lead (Yes/No) : " + isTL + "\n" +
        "Captain (Yes/No) : " + isCaptain + "\n" +
        "Email ID : " + email + "\n" +
        "Gender : " + gender + "\n" +
        "Date of Joining : " + joinDate + "\n" +
        "Date of completion : " + endDate + "\n" +
        "Extension Day : " + extensionInfo.extensionDays + "\n" +
        "Extension Date : " + extensionInfo.endDateIfExtension + "\n" +
        "Project Handler/TL Name : Sandeep Kumar \n" +
        "Rating : " + rating;
        
      var url = "https://wa.me/?text=" + encodeURIComponent(message);
      
      list.push({
        timestamp:      row[0] ? formatDate(row[0]) : '',
        internCode:     internCode,
        name:           name,
        domain:         domain,
        email:          email,
        isTL:           isTL,
        isCaptain:      isCaptain,
        joinDate:       joinDate,
        endDate:        endDate,
        gender:         gender,
        rating:         rating,
        extensionDay:   extensionInfo.extensionDays,
        extensionDate:  extensionInfo.endDateIfExtension,
        offerLetterUrl: offerLetterUrl,
        messageText:    message,
        whatsappUrl:    url
      });
    }
    
    // Submissions newest first
    list.reverse();
    return { success: true, data: list };
  } catch (err) {
    return { success: false, message: "Error reading submissions: " + err.toString() };
  }
}

/**
 * Triggers status update in the Interns Data & Status Sheet and Form Responses 1 Rating Column N
 */
function markInternCompletedInStatusSheet(name) {
  var report = {
    fetchDatabase: { success: false, error: "Not started" },
    updateFormResponses: { success: false, error: "Not started" },
    updateStatusSheet: { success: false, error: "Not started" }
  };
  
  var sanitizedName = (name || '').toString().trim();
  var keyName = cleanName(sanitizedName);
  if (!keyName) {
    return { success: false, message: "Invalid or empty name provided.", report: report };
  }
  
  var triggerSs;
  var startDate = 'N/A';
  var lastWorkingDate = 'N/A';
  var ratingVal = 'N/A';
  
  // Step 1: Fetch values from Master Attendance Overview & Ratings
  try {
    triggerSs = SpreadsheetApp.openById(TRIGGER_SPREADSHEET_ID);
    
    var overviewSheet = getSheetByName(triggerSs, 'Overview')
                     || getSheetByGid(triggerSs, null, 'overview')
                     || triggerSs.getSheets()[0];
                     
    if (overviewSheet) {
      var lastRow = overviewSheet.getLastRow();
      if (lastRow >= 5) {
        var values = overviewSheet.getRange(5, 1, lastRow - 4, 6).getValues();
        var foundOverview = false;
        for (var i = 0; i < values.length; i++) {
          var oName = values[i][0] ? values[i][0].toString() : '';
          if (cleanName(oName) === keyName) {
            startDate = values[i][2] ? formatDate(values[i][2]) : 'N/A';
            var endDate = values[i][3] ? formatDate(values[i][3]) : 'N/A';
            var extDate = values[i][5] ? formatDate(values[i][5]) : 'N/A';
            lastWorkingDate = (extDate !== 'N/A' && extDate !== 'N.A.' && extDate !== '') ? extDate : endDate;
            foundOverview = true;
            break;
          }
        }
        if (!foundOverview) {
          report.fetchDatabase.error = "Name '" + sanitizedName + "' not found in Overview sheet tab.";
        }
      } else {
        report.fetchDatabase.error = "Overview sheet tab has no data rows.";
      }
    } else {
      report.fetchDatabase.error = "Overview sheet tab could not be found.";
    }

    // Load manual rating
    var ratingsSheet = getSheetByName(triggerSs, '1 🔐 Ratings')
                    || getSheetByName(triggerSs, 'Ratings')
                    || getSheetByGid(triggerSs, 1101940198, 'ratings');
    if (ratingsSheet) {
      var ratingsLastRow = ratingsSheet.getLastRow();
      if (ratingsLastRow >= 6) {
        var ratingsValues = ratingsSheet.getRange(6, 1, ratingsLastRow - 5, 2).getValues();
        var foundRating = false;
        for (var r = 0; r < ratingsValues.length; r++) {
          var rName = ratingsValues[r][0] ? ratingsValues[r][0].toString() : '';
          if (cleanName(rName) === keyName) {
            var val = ratingsValues[r][1];
            if (val !== '' && val !== null && val !== undefined) {
              var p = parseFloat(val);
              if (!isNaN(p)) {
                ratingVal = p.toFixed(2);
              }
            }
            foundRating = true;
            break;
          }
        }
      }
    }
    
    if (startDate !== 'N/A' || ratingVal !== 'N/A') {
      report.fetchDatabase.success = true;
      report.fetchDatabase.error = null;
    }
  } catch (err) {
    report.fetchDatabase.error = "Database connection / Fetch failed: " + err.toString();
  }
  
  // Step 2: Write rating to Column N (Column 14) in current active "Form responses 1" sheet
  try {
    var formSs = SpreadsheetApp.getActiveSpreadsheet();
    var formSheet = formSs.getSheetByName("Form responses 1") || formSs.getSheets()[0];
    if (formSheet) {
      var formLastRow = formSheet.getLastRow();
      if (formLastRow >= 2) {
        var formNames = formSheet.getRange(2, 3, formLastRow - 1, 1).getValues(); // Column C is Name
        var updatedForm = false;
        for (var i = 0; i < formNames.length; i++) {
          var fName = formNames[i][0] ? formNames[i][0].toString() : '';
          if (cleanName(fName) === keyName) {
            var rowNum = i + 2;
            if (ratingVal !== 'N/A') {
              formSheet.getRange(rowNum, 14).setValue(ratingVal); // Column N is 14
              report.updateFormResponses.success = true;
              report.updateFormResponses.error = null;
              updatedForm = true;
            } else {
              report.updateFormResponses.error = "Rating not found in database, skipped setting Column N.";
            }
            break;
          }
        }
        if (!updatedForm && !report.updateFormResponses.error) {
          report.updateFormResponses.error = "Name '" + sanitizedName + "' not found in Form responses 1 sheet.";
        }
      } else {
        report.updateFormResponses.error = "Form responses 1 sheet has no data rows.";
      }
    } else {
      report.updateFormResponses.error = "Form responses 1 sheet tab could not be found.";
    }
  } catch (err) {
    report.updateFormResponses.error = "Failed to update Form responses 1: " + err.toString();
  }
  
  // Step 3: Open Status sheet tab in Interns Data & Status Sheet
  try {
    var statusSs = SpreadsheetApp.openById(STATUS_SPREADSHEET_ID);
    var statusSheet = getSheetByName(statusSs, 'Status') || statusSs.getSheets()[0];
    if (statusSheet) {
      var statusLastRow = statusSheet.getLastRow();
      var foundRowIndex = -1;
      var dataRange = [];
      if (statusLastRow >= 2) {
        dataRange = statusSheet.getRange(2, 1, statusLastRow - 1, 6).getValues();
        for (var i = 0; i < dataRange.length; i++) {
          var rowName = dataRange[i][0] ? dataRange[i][0].toString() : '';
          if (cleanName(rowName) === keyName) {
            foundRowIndex = i + 2;
            break;
          }
        }
      }
      
      if (foundRowIndex !== -1) {
        // Update existing row (Column C: index 3, Column D: index 4, Column E: index 5, Column F: index 6)
        if (startDate !== 'N/A') {
          statusSheet.getRange(foundRowIndex, 3).setValue(startDate); // Column C
        }
        statusSheet.getRange(foundRowIndex, 4).setValue("completed"); // Column D
        statusSheet.getRange(foundRowIndex, 5).setValue("completed"); // Column E
        if (lastWorkingDate !== 'N/A') {
          statusSheet.getRange(foundRowIndex, 6).setValue(lastWorkingDate); // Column F
        }
        report.updateStatusSheet.success = true;
        report.updateStatusSheet.error = null;
      } else {
        // Append a new row if not found: Name, Intern Code, Start Date, Status, Reason, Last Working Date
        var internCode = 'N/A';
        try {
          if (formSheet) {
            var formLastRow = formSheet.getLastRow();
            if (formLastRow >= 2) {
              var formValues = formSheet.getRange(2, 1, formLastRow - 1, 4).getValues();
              for (var i = 0; i < formValues.length; i++) {
                var fName = formValues[i][2] ? formValues[i][2].toString() : '';
                if (cleanName(fName) === keyName) {
                  internCode = formValues[i][1] ? formValues[i][1].toString().trim() : 'N/A';
                }
              }
            }
          }
        } catch (e) {}
        
        statusSheet.appendRow([sanitizedName, internCode, startDate, "completed", "completed", lastWorkingDate]);
        report.updateStatusSheet.success = true;
        report.updateStatusSheet.error = "Intern not found in status sheet, appended new row instead.";
      }
    } else {
      report.updateStatusSheet.error = "Status sheet tab could not be found.";
    }
  } catch (err) {
    report.updateStatusSheet.error = "Failed to update Status sheet: " + err.toString();
  }
  
  var overallSuccess = report.fetchDatabase.success && report.updateFormResponses.success && report.updateStatusSheet.success;
  return {
    success: overallSuccess,
    report: report
  };
}

/**
 * Standardize date values to "dd/MM/yyyy"
 */
function formatDate(date) {
  if (!date) return "N/A";

  if (date instanceof Date) {
    return Utilities.formatDate(date, Session.getScriptTimeZone(), "dd/MM/yyyy");
  }

  var str = date.toString().trim();
  if (/^\d{2}\/\d{2}\/\d{4}$/.test(str)) {
    return str;
  }

  try {
    var parsed = new Date(str);
    if (!isNaN(parsed.getTime())) {
      return Utilities.formatDate(parsed, Session.getScriptTimeZone(), "dd/MM/yyyy");
    }
  } catch (e) {}

  return str;
}

/**
 * Helper to get a sheet tab by name (case-insensitive)
 */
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

/**
 * Helper to get a sheet tab by GID or fallback keyword
 */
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
