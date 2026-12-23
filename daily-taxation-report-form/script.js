function doPost(e) {
  // Prevent race conditions / crashes when multiple zones submit simultaneously
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000); // Wait up to 30 seconds for other submissions to finish
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: "Server busy. Please try again." }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

    // Auto-create headers if the sheet is empty
    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        "Timestamp (Submitted)",
        "Zone",
        "Report Date & Time",
        "Notices Issued (Sec 129/130)",
        "Sealed Property Count",
        "Sealed Property IDs",
        "Dues (INR)"
      ]);
      sheet.getRange(1, 1, 1, 7).setFontWeight("bold");
    }

    var data = JSON.parse(e.postData.contents);

    // Join multiple Property IDs into a clean comma-separated string
    var propertyIds = Array.isArray(data.propertyIds)
      ? data.propertyIds.filter(Boolean).join(", ")
      : (data.propertyIds || "");

    sheet.appendRow([
      new Date(),
      data.zone || "",
      data.reportDateTime || "",
      Number(data.noticesCount) || 0,
      Number(data.sealedCount) || 0,
      propertyIds,
      Number(data.dues) || 0
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ status: "success", message: "Report submitted successfully!" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}
