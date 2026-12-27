/**
 * Google Forms Name Synchronization Service
 * Fetches intern names from the Attendance grid and updates Form dropdown options.
 */

// ==========================================
// CONFIGURATION: FORM URLs
// ==========================================
var FORM_LINKS = {
  leages: "https://docs.google.com/forms/d/1fU4_rmtCqlUnW0qCxnKs0vg2I6pFmc4AbySX3S9aJVs/edit",
  aiAssessment: "https://docs.google.com/forms/d/1-hFnSQjTNQWNP-xFqiXbSwe77QqZSSmDEZOlOUi9dwg/edit",
  socialMedia: "https://docs.google.com/forms/d/1AN1jraxkSnoWvmWOYfpMYluBIOaIOdOBGPjMYd2LzZI/edit?usp=drive_web&ouid=113321846845757629734"
};

/**
 * Performs synchronization of intern names from Spreadsheet to the 3 Google Forms
 */
function syncInternNamesToForms() {
  try {
    var names = getInternNamesFromAttendanceSheet();
    if (names.length === 0) {
      return { success: false, message: "No intern names found in the active Attendance grid sheet tab." };
    }

    var keys = Object.keys(FORM_LINKS);
    var results = [];

    for (var i = 0; i < keys.length; i++) {
      var key = keys[i];
      var url = FORM_LINKS[key];
      var formId = extractFormId(url);
      
      if (!formId) {
        results.push({ success: false, formName: key, message: "Invalid Form URL configuration." });
        continue;
      }

      try {
        var form = FormApp.openById(formId);
        var formTitle = form.getTitle();
        var items = form.getItems();
        var updated = false;

        for (var j = 0; j < items.length; j++) {
          var item = items[j];
          var title = item.getTitle().trim().toLowerCase();
          
          // Look for any Dropdown, Multiple Choice, or Checkbox question titled "Name"
          if (title === 'name') {
            var itemType = item.getType();
            if (itemType === FormApp.ItemType.LIST) {
              item.asListItem().setChoiceValues(names);
              updated = true;
            } else if (itemType === FormApp.ItemType.MULTIPLE_CHOICE) {
              item.asMultipleChoiceItem().setChoiceValues(names);
              updated = true;
            } else if (itemType === FormApp.ItemType.CHECKBOX) {
              item.asCheckboxItem().setChoiceValues(names);
              updated = true;
            }
          }
        }

        if (updated) {
          results.push({ success: true, formName: formTitle, count: names.length });
        } else {
          results.push({ success: false, formName: formTitle, message: "No choice-based question titled 'Name' (Dropdown, Multiple Choice, Checkbox) was found." });
        }
      } catch (formErr) {
        results.push({ success: false, formName: key, message: "Access Denied / Invalid ID: " + formErr.toString() });
      }
    }

    return { success: true, results: results };
  } catch (err) {
    return { success: false, message: "Internal sync error: " + err.toString() };
  }
}

/**
 * Extracts Google Form ID from Edit URL
 */
function extractFormId(url) {
  if (!url) return null;
  var match = url.match(/\/d\/([a-zA-Z0-9-_]+)/);
  return match ? match[1] : null;
}

/**
 * Extract clean intern names from the Attendance Sheet tab
 */
function getInternNamesFromAttendanceSheet() {
  var sheet = getAttendanceGridSheet(); // Retrieve from SecureAttendance.gs
  if (!sheet) return [];

  var lastRow = sheet.getLastRow();
  if (lastRow < 6) return [];

  var values = sheet.getRange(6, 1, lastRow - 5, 1).getValues();
  var names = [];

  for (var i = 0; i < values.length; i++) {
    var name = values[i][0] ? values[i][0].toString().trim() : '';
    if (!name || name === 'Name') continue;
    
    var lowerName = name.toLowerCase();
    // Exclude header and summary stats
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
    
    names.push(name);
  }

  // Sort alphabetically
  names.sort(function(a, b) {
    return a.localeCompare(b);
  });

  return names;
}

// ==========================================
// INSTALLABLE TRIGGER MANAGEMENT
// ==========================================

/**
 * Setup installable onChange trigger to sync names automatically
 */
function setupFormSyncTrigger() {
  var triggerName = "handleSpreadsheetChange";
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === triggerName) {
      return { success: true, message: "Trigger already installed." };
    }
  }

  ScriptApp.newTrigger(triggerName)
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onChange()
    .create();

  return { success: true, message: "Trigger installed successfully!" };
}

/**
 * Remove the installable onChange trigger
 */
function removeFormSyncTrigger() {
  var triggerName = "handleSpreadsheetChange";
  var triggers = ScriptApp.getProjectTriggers();
  var count = 0;
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === triggerName) {
      ScriptApp.deleteTrigger(triggers[i]);
      count++;
    }
  }
  return { success: true, message: "Uninstalled " + count + " active trigger(s)." };
}

/**
 * Returns whether the background sync trigger is active
 */
function isFormSyncTriggerInstalled() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "handleSpreadsheetChange") {
      return true;
    }
  }
  return false;
}

/**
 * Event handler triggered on spreadsheet structure change (add/delete row or edit cells)
 */
function handleSpreadsheetChange(e) {
  try {
    var changeType = e.changeType;
    // We care about structural additions/deletions or basic cellular edits
    if (changeType === 'EDIT' || changeType === 'INSERT_ROW' || changeType === 'REMOVE_ROW') {
      var activeSheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
      var sheetName = activeSheet.getName().toLowerCase();
      
      // Auto-run sync only if change occurred on the attendance sheet tab
      if (sheetName.indexOf('attendance') !== -1) {
        Logger.log("Attendance list change detected (" + changeType + "). Initiating Forms Sync.");
        syncInternNamesToForms();
      }
    }
  } catch (err) {
    Logger.log("Auto Forms sync failed on trigger: " + err.toString());
  }
}

// ==========================================
// SIDEBAR LAUNCHER & STATE MANAGER
// ==========================================

/**
 * Launch the Forms Sync Sidebar
 */
function showFormSyncSidebar() {
  try {
    var html = HtmlService.createTemplateFromFile('FormSyncSidebar')
      .evaluate()
      .setTitle('Google Form Sync');
    SpreadsheetApp.getUi().showSidebar(html);
  } catch (e) {
    Logger.log("Failed to launch Forms Sync sidebar: " + e.toString());
  }
}

/**
 * Gets details about Forms connections and trigger statuses for rendering in the Sidebar UI
 */
function getFormSyncStatus() {
  var names = [];
  try {
    names = getInternNamesFromAttendanceSheet();
  } catch (e) {
    Logger.log("Error reading intern names: " + e.toString());
  }

  var isInstalled = false;
  try {
    isInstalled = isFormSyncTriggerInstalled();
  } catch (e) {
    Logger.log("Error reading triggers: " + e.toString());
  }

  var formsInfo = [];
  var keys = Object.keys(FORM_LINKS);
  for (var i = 0; i < keys.length; i++) {
    var key = keys[i];
    var url = FORM_LINKS[key];
    var formId = extractFormId(url);
    if (!formId) {
      formsInfo.push({ key: key, name: key, status: "Invalid URL", count: 0 });
      continue;
    }

    try {
      var form = FormApp.openById(formId);
      var formTitle = form.getTitle();
      var items = form.getItems();
      var choiceCount = 0;
      var hasNameField = false;

      for (var j = 0; j < items.length; j++) {
        var item = items[j];
        if (item.getTitle().trim().toLowerCase() === 'name') {
          var type = item.getType();
          if (type === FormApp.ItemType.LIST) {
            choiceCount = item.asListItem().getChoices().length;
            hasNameField = true;
          } else if (type === FormApp.ItemType.MULTIPLE_CHOICE) {
            choiceCount = item.asMultipleChoiceItem().getChoices().length;
            hasNameField = true;
          } else if (type === FormApp.ItemType.CHECKBOX) {
            choiceCount = item.asCheckboxItem().getChoices().length;
            hasNameField = true;
          }
        }
      }

      formsInfo.push({
        key: key,
        name: formTitle,
        status: hasNameField ? "Connected" : "No 'Name' dropdown",
        count: choiceCount
      });
    } catch (err) {
      formsInfo.push({
        key: key,
        name: key,
        status: "Connection Failed",
        count: 0
      });
    }
  }

  return {
    namesCount: names.length,
    triggerActive: isInstalled,
    forms: formsInfo
  };
}
