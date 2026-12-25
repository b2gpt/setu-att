function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var rows = JSON.parse(e.postData.contents).rows;
    if (!rows || !rows.length) throw new Error("rows missing");
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Master_Register") || ss.insertSheet("Master_Register");
    var height = rows.length, width = rows[0].length;
    if (sheet.getMaxRows() < height) sheet.insertRowsAfter(sheet.getMaxRows(), height - sheet.getMaxRows());
    if (sheet.getMaxColumns() < width) sheet.insertColumnsAfter(sheet.getMaxColumns(), width - sheet.getMaxColumns());
    sheet.clear();
    var colors = { P: "#c6efce", L: "#ffd966", A: "#ffc7ce", "-": "#d9d9d9" };
    var backgrounds = rows.map(function (row, i) {
      var isTitle = String(row[0]).indexOf("CLASS: ") === 0;
      return row.map(function (value, col) {
        if (i === 1 || isTitle) return "#d9e1f2";
        return (col >= 7 && colors[value]) || "#ffffff";
      });
    });
    var range = sheet.getRange(1, 1, height, width);
    range.setNumberFormat("@").setValues(rows).setBackgrounds(backgrounds);
    sheet.getRange(1, 1, 2, width).setFontWeight("bold");
    sheet.setFrozenRows(2);
    sheet.setColumnWidth(3, 200);
    return reply({ ok: true });
  } catch (err) {
    return reply({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function reply(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
