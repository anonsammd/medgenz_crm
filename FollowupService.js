// Har subah 9:30 AM automatic follow-up email bhejne ke liye function
function sendDailyFollowupReminders() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  var colMap = getColumnMap(sheet);
  var lastRow = sheet.getLastRow();
  if (lastRow < 4) return;

  var todayIso = Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd");
  var values = sheet.getRange(4, 1, lastRow - 3, colMap.maxCol).getDisplayValues();
  var allItems = [];

  for (var i = 0; i < values.length; i++) {
    var r = values[i];
    var leadName = (r[1] || "").toString().trim();
    var status = (r[5] || "WARM").toString().trim();
    if (!leadName || status === "CONVERTED" || status === "LOST") continue;

    var fu = extractNextFollowup(r[colMap.remarksCol - 1] || "");
    if (!fu) continue;

    if (fu.isoDate <= todayIso) {
      allItems.push({
        tag: fu.isoDate < todayIso ? "OVERDUE (" + fu.displayDate + ")" : "TODAY (" + fu.time + ")",
        isOverdue: fu.isoDate < todayIso,
        leadName: leadName,
        hospital: r[3] || "NA",
        phone: r[colMap.phoneCol - 1] || "",
        exec: r[8] || "",
        senior: r[9] || "",
        type: fu.type
      });
    }
  }

  if (allItems.length === 0) return;

  Object.keys(USERS_CONFIG).forEach(function (userEmail) {
    var u = USERS_CONFIG[userEmail];
    var myItems = allItems.filter(function (item) {
      if (u.role === "ADMIN") return true;
      var comb = (item.exec + " " + item.senior).toLowerCase();
      return u.names.some(function (n) { return comb.indexOf(n) !== -1; });
    });

    if (myItems.length > 0) {
      var lines = myItems.map(function (m, idx) {
        return (idx + 1) + ". [" + m.tag + "] " + m.leadName + " (" + m.hospital + ") - " + m.type + " | Ph: " + m.phone + " | Exec: " + m.exec;
      });
      var subject = "MedGenz CRM Reminder: " + myItems.length + " Follow-ups / Visits Due Today";
      var body = "Hello " + u.displayName + ",\n\nAapke aaj ke aur pending follow-ups/visits ki list:\n\n" + lines.join("\n") + "\n\nMedGenz Smart CRM 2026";
      MailApp.sendEmail(userEmail, subject, body);
    }
  });
}

function fixAllPermissions() {
  CalendarApp.getDefaultCalendar();
  var temp = DriveApp.createFolder("temp_auth_test");
  temp.setTrashed(true);
  MailApp.getRemainingDailyQuota();
}
