var TZ = "Asia/Kolkata";

var SETTINGS_SHEET = "Settings"; // passwords live in the Google Sheet, never in this code
var COLUMN_WIDTH = 119; // pixels
var ZONES = [
  "NIT Zone-I", "NIT Zone-II", "NIT Zone-III", "Old Zone-I",
  "Old Zone-II", "Blb Zone-I", "Blb Zone-II", "Chandawali"
];
var HEADERS = [
  "Date",
  "Zone",
  "Notices Issued (Sec 129/130)",
  "Sealed Property Count",
  "Sr No",
  "Sealed Property IDs",
  "Default Amount (INR)"
];
var MERGE_COLUMNS = [1, 2, 3, 4]; // merged across all property rows of one zone

// Run this once from the Apps Script editor: creates the Settings tab with a random password per zone
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (getSettingsSheet()) return;
  var sheet = ss.insertSheet(SETTINGS_SHEET, ss.getNumSheets());
  sheet.appendRow(["Zone", "Password"]);
  ZONES.forEach(function (zone) { sheet.appendRow([zone, randomPassword()]); });
  sheet.getRange(1, 1, 1, 2).setFontWeight("bold");
  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, 2, 220);
}

// Returns the Settings tab, renaming an older "Passwords" tab so existing passwords are kept
function getSettingsSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SETTINGS_SHEET);
  if (sheet) return sheet;
  var old = ss.getSheetByName("Passwords");
  if (old) old.setName(SETTINGS_SHEET);
  return old;
}

// 8 characters, leaving out look-alikes such as 0/O and 1/l
function randomPassword() {
  var chars = "abcdefghjkmnpqrstuvwxyz23456789";
  var password = "";
  for (var i = 0; i < 8; i++) password += chars.charAt(Math.floor(Math.random() * chars.length));
  return password;
}

function doPost(e) {
  // Prevent race conditions when multiple zones submit simultaneously
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (err) {
    return reply("error", "Server busy. Please try again.");
  }

  try {
    var data = JSON.parse(e.postData.contents);
    var items = Array.isArray(data.properties) ? data.properties : [];
    var sealedCount = Number(data.sealedCount) || 0;

    if (ZONES.indexOf(data.zone) === -1) return reply("error", "Select a valid zone.");

    if (!passwordMatches(data.zone, data.password)) {
      Utilities.sleep(2000); // slows down password guessing
      return reply("error", "Wrong password for " + data.zone + ".");
    }

    if (items.length !== sealedCount) {
      return reply("error", "Property details do not match the count. Refresh the page and try again.");
    }
    for (var i = 0; i < items.length; i++) {
      var amount = items[i].defaultAmount;
      if (!String(items[i].propertyId || "").trim() || amount === "" || amount == null ||
          !isFinite(Number(amount)) || Number(amount) < 0) {
        return reply("error", "Enter a valid Property ID and Default Amount for property #" + (i + 1) + ".");
      }
    }

    // Property IDs may have letters, digits and dashes, and are saved in capitals
    for (var j = 0; j < items.length; j++) {
      items[j].propertyId = String(items[j].propertyId).trim().toUpperCase();
      if (!/^(?=.*[A-Z0-9])[A-Z0-9-]+$/.test(items[j].propertyId)) {
        return reply("error", "Property ID #" + (j + 1) + " can contain only letters, digits and dashes (-).");
      }
    }

    // Date is decided by the server, so it cannot be changed from the browser
    var now = new Date();
    var dateIso = Utilities.formatDate(now, TZ, "yyyy-MM-dd");
    var sheet = getDateSheet(Utilities.formatDate(now, TZ, "dd-MM-yyyy"));
    var previous = findZoneBlock(sheet, data.zone);

    // Date, zone and counts are written only on the first row
    var rows = (items.length ? items : [null]).map(function (item, index) {
      var first = index === 0;
      return [
        first ? dateIso : "",
        first ? data.zone : "",
        first ? Number(data.noticesCount) || 0 : "",
        first ? sealedCount : "",
        item ? index + 1 : "",
        item ? safeText(item.propertyId) : "",
        item ? Number(item.defaultAmount) : ""
      ];
    });

    // Write the new rows first, then delete the old ones, so a failure never loses data
    var start = sheet.getLastRow() + 1;
    var shortBy = start + rows.length - 1 - sheet.getMaxRows();
    if (shortBy > 0) sheet.insertRowsAfter(sheet.getMaxRows(), shortBy);

    sheet.getRange(start, 1, rows.length, 1).setNumberFormat("dd-mm-yyyy");
    sheet.getRange(start, 6, rows.length, 1).setNumberFormat("@"); // keeps leading zeros
    sheet.getRange(start, 7, rows.length, 1).setNumberFormat("#,##0.00");
    var block = sheet.getRange(start, 1, rows.length, HEADERS.length);
    block.setValues(rows).setVerticalAlignment("middle").setWrap(true);
    if (rows.length > 1) {
      MERGE_COLUMNS.forEach(function (col) {
        sheet.getRange(start, col, rows.length, 1).merge();
      });
    }
    block.setBorder(true, true, true, true, true, true);

    if (previous) sheet.deleteRows(previous.start, previous.count);
    sortByZone(sheet);
    markZoneEnds(sheet); // after sorting, so no later border change overwrites the double lines
    SpreadsheetApp.flush();

    return reply("success", previous
      ? "Today's report for " + data.zone + " was replaced with the new data."
      : "Report submitted successfully!");
  } catch (error) {
    return reply("error", error.toString());
  } finally {
    lock.releaseLock();
  }
}

function passwordMatches(zone, password) {
  var sheet = getSettingsSheet();
  var entered = String(password || "").trim();
  if (!sheet || !entered) return false;
  return sheet.getDataRange().getValues().some(function (row) {
    return String(row[0]).trim() === zone && String(row[1]).trim() === entered;
  });
}

// Finds today's rows for a zone: its first row plus the blank-zone rows below it
function findZoneBlock(sheet, zone) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  var zones = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  for (var i = 0; i < zones.length; i++) {
    if (zones[i][0] === zone) {
      var end = i + 1;
      while (end < zones.length && zones[end][0] === "") end++;
      return { start: i + 2, count: end - i };
    }
  }
  return null;
}

// Puts the zone blocks in the order of the ZONES list by moving each one to the bottom in turn.
// Rows are only moved (with their merged cells), never rewritten.
function sortByZone(sheet) {
  ZONES.forEach(function (zone) {
    var block = findZoneBlock(sheet, zone);
    var lastRow = sheet.getLastRow();
    if (!block || block.start + block.count - 1 === lastRow) return;
    if (sheet.getMaxRows() === lastRow) sheet.insertRowsAfter(lastRow, 1);
    sheet.moveRows(sheet.getRange(block.start, 1, block.count, 1), lastRow + 1);
  });
}

// Draws a double line under the last row of every zone's entry
function markZoneEnds(sheet) {
  ZONES.forEach(function (zone) {
    var block = findZoneBlock(sheet, zone);
    if (!block) return;
    sheet.getRange(block.start, 1, block.count, HEADERS.length).setBorder(
      null, null, true, null, null, null, "#000000", SpreadsheetApp.BorderStyle.DOUBLE
    );
  });
}

// Returns the tab for the given date, creating it with headers if needed
function getDateSheet(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(name);

  // Rename the old column heading in place, so today's data stays in this tab
  if (sheet && sheet.getLastRow() > 0 && sheet.getRange(1, 6).getValues()[0][0] === "Property ID") {
    sheet.getRange(1, 6).setValues([["Sealed Property IDs"]]);
  }

  // A tab made with an earlier column layout is kept, but renamed out of the way
  if (sheet && sheet.getLastRow() > 0 &&
      sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].join("|") !== HEADERS.join("|")) {
    sheet.setName(name + " (old " + Date.now() + ")");
    sheet = null;
  }

  if (!sheet) sheet = ss.insertSheet(name, 0);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold").setBackground("#dbe7ff");
    sheet.setFrozenRows(1);
  }
  // Applied every time, so a tab created earlier today gets the new layout too
  sheet.setColumnWidths(1, HEADERS.length, COLUMN_WIDTH);
  sheet.getRange(1, 1, sheet.getLastRow(), HEADERS.length).setWrap(true);
  return sheet;
}

// Stops typed text from being run as a spreadsheet formula
function safeText(value) {
  var text = String(value || "").trim();
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function reply(status, message) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: status, message: message }))
    .setMimeType(ContentService.MimeType.JSON);
}
