var GRANTS_FILE_ID = "YOUR_GRANTS_FILE_ID_HERE";
var GRANTS_TAB_NAME = "FY26-27 Grants Tracker";

function findSheetByName(ss, targetName) {
  var exact = ss.getSheetByName(targetName);
  if (exact) return exact;
  var normalized = targetName.trim().toLowerCase();
  var match = null;
  ss.getSheets().forEach(function(sheet) {
    if (sheet.getName().trim().toLowerCase() === normalized) {
      match = sheet;
    }
  });
  return match;
}

function syncGrantsTab() {
  var grantsWb = SpreadsheetApp.openById(GRANTS_FILE_ID);
  var grantsSource = grantsWb.getSheetByName(GRANTS_TAB_NAME);

  if (!grantsSource) {
    Logger.log("Could not find tab: " + GRANTS_TAB_NAME);
    return;
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var grantsDest = findSheetByName(ss, "Grants");

  if (!grantsDest) {
    throw new Error('No tab named "Grants" was found in this spreadsheet. ' +
                    'Existing tabs: ' + ss.getSheets().map(function(s) { return s.getName(); }).join(", "));
  }

  var existingLastRow = grantsDest.getLastRow();
  var savedPriorities = [];
  if (existingLastRow >= 2) {
    savedPriorities = grantsDest.getRange(2, 3, existingLastRow - 1, 1).getValues();
  }

  var sourceRange = grantsSource.getDataRange();
  var numRows = sourceRange.getNumRows();

  var values = sourceRange.getValues();
  var richTextValues = sourceRange.getRichTextValues();

  var remappedValues = [];
  var remappedRichText = [];

  remappedValues.push(["Grant + Link To Folder", "Funder + Link To Opportunity", "Priority", "Deadline", "Notes"]);
  remappedRichText.push([
    SpreadsheetApp.newRichTextValue().setText("Grant + Link To Folder").build(),
    SpreadsheetApp.newRichTextValue().setText("Funder + Link To Opportunity").build(),
    SpreadsheetApp.newRichTextValue().setText("Priority").build(),
    SpreadsheetApp.newRichTextValue().setText("Deadline").build(),
    SpreadsheetApp.newRichTextValue().setText("Notes").build()
  ]);

  var dataRowIndex = 0;
  for (var i = 1; i < numRows; i++) {
    var row = values[i];
    var rt = richTextValues[i];
    if (!row[0] && !row[1]) continue;

    var deadline = "";
    if (row[6] instanceof Date && !isNaN(row[6])) {
      var d = row[6];
      var month = d.getMonth() + 1;
      var day = d.getDate();
      var year = d.getFullYear();
      deadline = month + "/" + day + "/" + year;
    } else if (row[6]) {
      deadline = row[6].toString();
    }

    var priority = (savedPriorities[dataRowIndex] && savedPriorities[dataRowIndex][0])
                   ? savedPriorities[dataRowIndex][0]
                   : "";

    remappedValues.push([
      row[0],
      row[1],
      priority,
      deadline,
      row[7] || ""
    ]);

    remappedRichText.push([
      rt[0],
      rt[1],
      SpreadsheetApp.newRichTextValue().setText(priority).build(),
      SpreadsheetApp.newRichTextValue().setText(deadline).build(),
      SpreadsheetApp.newRichTextValue().setText(row[7] ? row[7].toString() : "").build()
    ]);

    dataRowIndex++;
  }

  grantsDest.clearContents();
  grantsDest.getRange(1, 1, remappedValues.length, 5).setValues(remappedValues);
  grantsDest.getRange(1, 1, remappedRichText.length, 5).setRichTextValues(remappedRichText);
}

function syncP1sToTopPriorities() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var skipSheets = ["Overview", "Top Priorities"];
  var dest = findSheetByName(ss, "Top Priorities");

  if (!dest) {
    throw new Error('No tab named "Top Priorities" was found in this spreadsheet. ' +
                    'Check for a trailing space or different spelling. ' +
                    'Existing tabs: ' + ss.getSheets().map(function(s) { return s.getName(); }).join(", "));
  }

  var lastRow = dest.getLastRow();
  if (lastRow >= 2) {
    dest.getRange(2, 1, lastRow - 1, 7).clearContent();
  }

  var destRow = 2;

  var normalizedSkip = skipSheets.map(function(n) { return n.trim().toLowerCase(); });

  ss.getSheets().forEach(function(sheet) {
    var name = sheet.getName();
    if (normalizedSkip.includes(name.trim().toLowerCase())) return;

    var data = sheet.getDataRange().getValues();
    var richText = sheet.getDataRange().getRichTextValues();

    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      var rt = richText[i];

      if (name === "Grants") {
        // Grants tab: A=Grant+Link, B=Funder+Link, C=Priority, D=Deadline, E=Notes
        var priority = row[2];
        var grant = row[0];

        if (priority === "P1" && grant) {
          dest.getRange(destRow, 1, 1, 7).setValues([[
            "Grants",
            grant,
            "",
            "",
            "",
            row[3] || "",
            row[4] || ""
          ]]);

          dest.getRange(destRow, 2).setRichTextValue(rt[0]);

          destRow++;
        }

      } else {
        // Strategy tabs: A=Strategy, B=Task, C=Status, D=Priority, E=Notes
        var priority = row[3];
        var task = row[1];

        if (priority === "P1" && task) {
          dest.getRange(destRow, 1, 1, 7).setValues([[
            row[0],
            row[1],
            row[2],
            "",
            "",
            row[5] || "",
            row[6] || ""
          ]]);

          dest.getRange(destRow, 2).setRichTextValue(rt[1]);

          destRow++;
        }
      }
    }
  });
}

function syncAll() {
  syncGrantsTab();
  syncP1sToTopPriorities();
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Dashboard Sync")
    .addItem("Sync everything", "syncAll")
    .addSeparator()
    .addItem("Sync Grants tab only", "syncGrantsTab")
    .addItem("Sync Top Priorities only", "syncP1sToTopPriorities")
    .addToUi();
}

function onEdit(e) {
  var skipSheets = ["Overview", "Top Priorities"];
  var editedSheet = e.source.getActiveSheet().getName();
  if (!skipSheets.includes(editedSheet)) {
    syncAll();
  }
}
