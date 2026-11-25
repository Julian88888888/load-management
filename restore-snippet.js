function restoreTookThenDone() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tookOnly = SpreadsheetApp.newDataValidation().requireValueInList(["Взяв"], true).setAllowInvalid(false).build();
  var afterTook = SpreadsheetApp.newDataValidation().requireValueInList(["Зробив"], true).setAllowInvalid(true).build();
  var doneOnly = SpreadsheetApp.newDataValidation().requireValueInList(["Зробив"], true).setAllowInvalid(false).build();
  var count = 0;

  ss.getSheets().forEach(function(sheet) {
    if (!isWorkerTaskSheet_(sheet)) return;
    var last = sheet.getLastRow();
    var e = String(sheet.getRange(1, 5).getValue() || "").trim().toLowerCase();
    var f = String(sheet.getRange(1, 6).getValue() || "").trim().toLowerCase();
    var g = String(sheet.getRange(1, 7).getValue() || "").trim().toLowerCase();
    var extra = (e === "взяв" && f === "зробив") || ((f === "зробив" || f === "") && g === "початок");
    var doneFlags = [];
    if (extra && last >= 3) doneFlags = sheet.getRange(3, 6, last - 2, 1).getValues();
    if (extra) sheet.deleteColumn(6);

    sheet.getRange("E:E").clearDataValidations();
    sheet.getRange(1, 5).setValue("Дія").setFontSize(10).setFontColor("#000000").setFontWeight("bold");
    if (sheet.getColumnWidth(5) < 130) sheet.setColumnWidth(5, 140);

    var height = Math.max(last, 1000) - 2;
    var cells = sheet.getRange(3, 5, height, 1);
    cells.setFontSize(10);
    cells.setFontColor("#000000");
    cells.setVerticalAlignment("middle");
    if (last < 3) {
      cells.setDataValidation(tookOnly);
      count++;
      return;
    }

    var n = last - 2;
    var names = sheet.getRange(3, 1, n, 1).getValues();
    var colors = sheet.getRange(3, 1, n, 1).getBackgrounds();
    var actions = sheet.getRange(3, 5, n, 1).getValues();
    var starts = sheet.getRange(3, 6, n, 1).getValues();
    var ends = sheet.getRange(3, 7, n, 1).getValues();
    var out = [];
    var bgs = [];
    var rules = [];
    for (var i = 0; i < n; i++) {
      var name = String(names[i][0] || "").trim();
      var color = String(colors[i][0] || "").toLowerCase();
      var text = String(actions[i][0] || "").trim().toLowerCase();
      var flagged = doneFlags[i] && (doneFlags[i][0] === true || String(doneFlags[i][0]).toLowerCase() === "true" || String(doneFlags[i][0]).toLowerCase() === "зробив");
      var started = !!starts[i][0] || color === "#00ffff" || text === "взяв" || text === "обрати" || text === "true";
      var done = !!ends[i][0] || color === "#00ff00" || text === "зробив" || flagged;
      if (!name) {
        out.push([""]);
        bgs.push([null]);
        rules.push([tookOnly]);
      } else if (done) {
        out.push(["Зробив"]);
        bgs.push(["#00ff00"]);
        rules.push([doneOnly]);
      } else if (started) {
        out.push(["Взяв"]);
        bgs.push(["#00ffff"]);
        rules.push([afterTook]);
      } else {
        out.push([""]);
        bgs.push([null]);
        rules.push([tookOnly]);
      }
    }
    var block = sheet.getRange(3, 5, n, 1);
    block.setValues(out);
    block.setBackgrounds(bgs);
    block.setDataValidations(rules);
    if (n < height) sheet.getRange(3 + n, 5, height - n, 1).setDataValidation(tookOnly);
    count++;
  });
  ss.toast("Вибір «Взяв», потім «Зробив» повернуто на аркушах: " + count, "Дія", 8);
}
