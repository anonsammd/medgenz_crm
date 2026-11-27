var SHEET_NAME = "MedGenz Client List 2026";

var USERS_CONFIG = {
  "sales@medgenz.com": { role: "ADMIN", displayName: "Admin (Sales)", pin: "1111", names: [] },
  "vishal@medgenz.com": { role: "ADMIN", displayName: "Mr. Vishal", pin: "2222", names: [] },
  "contact@medgenz.com": { role: "SENIOR", displayName: "Mr. Ramanand", pin: "9001", names: ["ramanand"] },
  "krishna.jha@medgenz.com": { role: "SENIOR", displayName: "Mr. Krishna", pin: "9002", names: ["krishna"] },
  "mohd.abid@medgenz.com": { role: "SENIOR", displayName: "Mr. Abid", pin: "9003", names: ["abid"] },
  "komal.medgenz@gmail.com": { role: "SENIOR", displayName: "Mrs. Komal", pin: "3333", names: ["komal"] },
  "kishan.medgenz@gmail.com": { role: "STAFF", displayName: "Mr. Kishan", pin: "4444", names: ["kishan"] },
  "mdmozzamil.medgenz@gmail.com": { role: "STAFF", displayName: "Mr. Mozzamil", pin: "5555", names: ["mozzamil", "muzzamil"] },
  "sanjana.medgenz@gmail.com": { role: "STAFF", displayName: "Mrs. Sanjana", pin: "7777", names: ["sanjana"] },
  "sahil.medgenz@gmail.com": { role: "STAFF", displayName: "Mr. Sahil", pin: "8888", names: ["sahil"] }
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('MedGenz Smart CRM')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getColumnMap(sheet) {
  var lastCol = Math.max(sheet.getLastColumn(), 24);
  var headers = sheet.getRange(3, 1, 1, lastCol).getDisplayValues()[0];

  var addressCol = 11;  // Col K: Address
  var phoneCol = 12;    // Col L: Phone Number
  var waCol = 13;       // Col M: whatsapp
  var amountCol = 17;   // Col Q: Quotation Amount
  var remarksCol = 22;  // Col V: Remarks
  var emailCol = 23;    // Col W: Client Email
  var mapCol = 24;      // Col X: Google Maps Link
  var daysCol = 7;      // Col G: Days Lapsed (default)
  var lastInteractionCol = 0;
  var lastCalledCol = 0;
  var scopeCol = 0;

  for (var c = 0; c < headers.length; c++) {
    var colNum = c + 1;
    var h = (headers[c] || "").toString().toLowerCase().trim();
    if (!h) continue;

    var hn = h.replace(/\s+/g, "");
    if (hn.indexOf("scopeofwork") !== -1) { scopeCol = colNum; continue; }
    if (hn.indexOf("lastcalled") !== -1) { lastCalledCol = colNum; continue; }
    if (hn.indexOf("lastinteraction") !== -1) { lastInteractionCol = colNum; continue; }
    if (hn.indexOf("dayslapsed") !== -1) { daysCol = colNum; continue; }

    if (h === "address" || h === "city" || h === "city / state") {
      addressCol = colNum;
    } else if (h === "phone number" || h === "phone" || h === "mobile" || h === "contact number") {
      phoneCol = colNum;
    } else if (h === "whatsapp") {
      waCol = colNum;
    } else if (h.indexOf("amount") !== -1 || h.indexOf("deal") !== -1) {
      amountCol = colNum;
    } else if (h.indexOf("remark") !== -1 || h.indexOf("conversation") !== -1) {
      remarksCol = colNum;
    } else if (h === "email" || h === "email id" || h === "client email" || h === "mail" || h === "mail id") {
      emailCol = colNum;
    } else if (h === "google maps link" || h === "google map" || h === "map link" || h === "location link" || h === "location") {
      if (colNum !== 11 && colNum !== 15) {
        mapCol = colNum;
      }
    }
  }

  return {
    addressCol: addressCol,
    phoneCol: phoneCol,
    waCol: waCol,
    emailCol: emailCol,
    mapCol: mapCol,
    amountCol: amountCol,
    remarksCol: remarksCol,
    daysCol: daysCol,
    lastInteractionCol: lastInteractionCol,
    lastCalledCol: lastCalledCol,
    scopeCol: scopeCol,
    maxCol: Math.max(lastCol, mapCol)
  };
}

// Sheet ke dropdown (data validation) se options padhna taaki form hamesha sheet se match kare.
// FIX: Ab saari rows ke rules check hote hain aur sabse lambi (latest) list use hoti hai,
// taaki purani rows ka purana rule naye options (Trade India, Ground Level Visit) ko na rok sake.
function getListOptions(sheet, col) {
  var best = [];
  try {
    var n = Math.max(sheet.getLastRow() - 3, 1);
    var rules = sheet.getRange(4, col, n, 1).getDataValidations();
    for (var i = 0; i < rules.length; i++) {
      var rule = rules[i][0];
      if (!rule) continue;
      var type = rule.getCriteriaType();
      var vals = rule.getCriteriaValues();
      var list = [];
      if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
        list = vals[0];
      } else if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE) {
        var grid = vals[0].getDisplayValues();
        for (var r = 0; r < grid.length; r++) {
          for (var k = 0; k < grid[r].length; k++) list.push(grid[r][k]);
        }
      }
      var seen = {}, out = [];
      for (var j = 0; j < list.length; j++) {
        var v = (list[j] || "").toString().trim();
        if (v && !seen[v]) { seen[v] = true; out.push(v); }
      }
      if (out.length > best.length) best = out;
    }
  } catch (e) { }
  return best;
}

// Remarks se latest Scheduled Follow-up Date, Time aur Type nikalna
function extractNextFollowup(remarksText) {
  if (!remarksText) return null;
  var regex = /\[Next Follow-up:\s*(\d{2})-(\d{2})-(\d{2,4})\s+at\s+(\d{2}:\d{2})(?:\s*\|\s*([^\]]+))?\]/i;
  var match = remarksText.match(regex);
  if (!match) return null;

  var dd = match[1];
  var mm = match[2];
  var yy = match[3].length === 2 ? "20" + match[3] : match[3];
  var timeStr = match[4];
  var meetingType = (match[5] || "Call Follow-up").trim();

  return {
    isoDate: yy + "-" + mm + "-" + dd,
    displayDate: dd + "-" + mm + "-" + yy,
    time: timeStr,
    type: meetingType
  };
}

function checkRowPermission(user, salesExec, assignedSenior) {
  if (user.role === "ADMIN") return true;
  var combined = ((salesExec || "") + " " + (assignedSenior || "")).toLowerCase();
  for (var i = 0; i < user.names.length; i++) {
    if (combined.indexOf(user.names[i].toLowerCase()) !== -1) return true;
  }
  return false;
}

function verifyAndGetCRMData(emailInput, pinInput) {
  var email = (emailInput || "").toLowerCase().trim();
  var pin = (pinInput || "").toString().trim();
  var user = USERS_CONFIG[email];

  if (!user || user.pin !== pin) {
    throw new Error("Invalid Email ID ya PIN! Kripya sahi details daalein.");
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  var colMap = getColumnMap(sheet);
  var lastRow = sheet.getLastRow();
  var isAdmin = (user.role === "ADMIN");
  var leads = [];

  if (lastRow >= 4) {
    var values = sheet.getRange(4, 1, lastRow - 3, colMap.maxCol).getDisplayValues();
    for (var i = 0; i < values.length; i++) {
      var r = values[i];
      var leadName = (r[1] || "").toString().trim();
      if (!leadName) continue;

      var salesExec = (r[8] || "").toString().trim();
      var assignedSenior = (r[9] || "").toString().trim();

      if (checkRowPermission(user, salesExec, assignedSenior)) {
        var remarksVal = r[colMap.remarksCol - 1] || "";
        var statusVal = r[5] || "WARM";
        var nextFollowup = (statusVal !== "CONVERTED" && statusVal !== "LOST") ? extractNextFollowup(remarksVal) : null;

        leads.push({
          row: i + 4,
          sn: r[0],
          leadName: leadName,
          category: r[2],
          hospital: r[3],
          leadDate: r[4],
          daysLapsed: (r[colMap.daysCol - 1] || "").toString().trim(),
          lastInteraction: colMap.lastInteractionCol ? (r[colMap.lastInteractionCol - 1] || "").toString().trim() : "",
          lastCalled: colMap.lastCalledCol ? (r[colMap.lastCalledCol - 1] || "").toString().trim() : "",
          scopeOfWork: colMap.scopeCol ? (r[colMap.scopeCol - 1] || "").toString().trim() : "",
          status: statusVal,
          source: r[7],
          salesExec: salesExec || "Unassigned",
          assignedTo: assignedSenior || "Unassigned",
          city: (r[colMap.addressCol - 1] || "").toString().trim(),
          phone: (r[colMap.phoneCol - 1] || "").toString().trim(),
          clientEmail: (r[colMap.emailCol - 1] || "").toString().trim(),
          mapLocation: (r[colMap.mapCol - 1] || "").toString().trim(),
          amount: r[colMap.amountCol - 1] || "0",
          remarks: remarksVal,
          nextFollowup: nextFollowup
        });
      }
    }
  }

  return {
    userEmail: email,
    role: user.role,
    isAdmin: isAdmin,
    displayName: user.displayName,
    categoryOptions: getListOptions(sheet, 3),  // Col C: Category
    sourceOptions: getListOptions(sheet, 8),    // Col H: Lead Came From
    leads: leads.reverse()
  };
}

function updateLeadCRM(payload) {
  var email = (payload.userEmail || "").toLowerCase().trim();
  var user = USERS_CONFIG[email];
  if (!user) throw new Error("Unauthorized user.");

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  var colMap = getColumnMap(sheet);
  var row = parseInt(payload.row, 10);

  var salesExec = sheet.getRange(row, 9).getDisplayValue();
  var assignedTo = sheet.getRange(row, 10).getDisplayValue();

  if (!checkRowPermission(user, salesExec, assignedTo)) {
    throw new Error("Access Denied: Ye lead aapko assigned nahi hai.");
  }

  var clientName = sheet.getRange(row, 2).getDisplayValue();
  var hospitalName = sheet.getRange(row, 4).getDisplayValue();

  if (payload.status) sheet.getRange(row, 6).setValue(payload.status);
  if (payload.city !== undefined) sheet.getRange(row, colMap.addressCol).setValue(payload.city);
  if (payload.phone !== undefined) {
    sheet.getRange(row, colMap.phoneCol).setValue(payload.phone);
    sheet.getRange(row, colMap.waCol).setFormula('=HYPERLINK("http://wa.me/91"&L' + row + ', B' + row + ')');
  }
  if (payload.clientEmail !== undefined) sheet.getRange(row, colMap.emailCol).setValue(payload.clientEmail);
  if (payload.mapLocation !== undefined) sheet.getRange(row, colMap.mapCol).setValue(payload.mapLocation);
  if (payload.amount !== undefined && payload.amount !== "") sheet.getRange(row, colMap.amountCol).setValue(payload.amount);

  if (user.role === "ADMIN") {
    if (payload.salesExec) sheet.getRange(row, 9).setValue(payload.salesExec);
    if (payload.assignedTo) {
      sheet.getRange(row, 10).setValue(payload.assignedTo);
      assignedTo = payload.assignedTo;
    }
  }

  var parts = payload.dateStr.split("-");
  var formattedDate = parts[2] + "-" + parts[1] + "-" + parts[0].slice(-2);

  var fileLinkText = "";
  if (payload.fileData && payload.fileData.bytes) {
    var folderName = "MedGenz Client Files";
    var folders = DriveApp.getFoldersByName(folderName);
    var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);

    var decoded = Utilities.base64Decode(payload.fileData.bytes);
    var blob = Utilities.newBlob(decoded, payload.fileData.mimeType, clientName + " - " + payload.fileData.fileName);
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    fileLinkText = " [File: " + payload.fileData.fileName + " -> " + file.getUrl() + "]";
  }

  var followupText = "";
  if (payload.followupDate) {
    var fTime = payload.followupTime || "11:00";
    var fType = payload.followupType || "Call Follow-up";
    var startDateTime = new Date(payload.followupDate + "T" + fTime + ":00");
    var endDateTime = new Date(startDateTime.getTime() + 30 * 60000);

    var mapInfo = payload.mapLocation ? "\nLocation/Map: " + payload.mapLocation : (payload.city ? "\nCity: " + payload.city : "");
    var eventTitle = "[" + fType + "] " + clientName + (hospitalName ? " (" + hospitalName + ")" : "");
    var eventDesc = "Type: " + fType + "\nSales Exec: " + salesExec + "\nSenior: " + assignedTo + "\nPhone: " + (payload.phone || "") + mapInfo + "\nNote: " + (payload.note || "Follow-up");

    var guests = "vishal@medgenz.com";
    if (email !== "vishal@medgenz.com" && email !== "sales@medgenz.com") guests += "," + email;

    var calendar = CalendarApp.getDefaultCalendar();
    var event = calendar.createEvent(eventTitle, startDateTime, endDateTime, {
      description: eventDesc,
      location: payload.mapLocation || payload.city || "",
      guests: guests,
      sendInvites: true
    });
    event.addPopupReminder(30);
    event.addPopupReminder(10);

    var fParts = payload.followupDate.split("-");
    followupText = " [Next Follow-up: " + fParts[2] + "-" + fParts[1] + "-" + fParts[0].slice(-2) + " at " + fTime + " | " + fType + "]";
  }

  var cell = sheet.getRange(row, colMap.remarksCol);
  var existingText = cell.getDisplayValue();
  var mainNote = payload.note ? payload.note : (fileLinkText ? "File Uploaded" : (followupText ? "Follow-up Scheduled" : "Details Updated"));
  var newEntry = formattedDate + " : " + mainNote + followupText + fileLinkText + " (" + user.displayName + ")";
  var updatedText = existingText ? newEntry + "\n" + existingText : newEntry;

  cell.setValue(updatedText);
  return { success: true };
}

function createNewLeadCRM(leadData) {
  var email = (leadData.userEmail || "").toLowerCase().trim();
  var user = USERS_CONFIG[email];
  if (!user) throw new Error("Unauthorized user.");

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  var colMap = getColumnMap(sheet);
  if (!leadData.leadName) throw new Error("Client Name dalna zaroori hai.");

  var lastRow = sheet.getLastRow();
  var targetRow = -1;

  if (lastRow >= 4) {
    var colBValues = sheet.getRange(4, 2, lastRow - 3, 1).getDisplayValues();
    for (var i = 0; i < colBValues.length; i++) {
      if ((colBValues[i][0] || "").toString().trim() === "") {
        targetRow = i + 4;
        break;
      }
    }
  }

  if (targetRow === -1) {
    targetRow = lastRow + 1;
    var templateRow = Math.max(4, lastRow);
    sheet.getRange(templateRow, 1, 1, colMap.maxCol).copyTo(sheet.getRange(targetRow, 1, 1, colMap.maxCol), { formatOnly: true });
    sheet.getRange(targetRow, 1).setFormula("=A" + (targetRow - 1) + "+1");
  }

  var today = new Date();
  var dd = ("0" + today.getDate()).slice(-2);
  var mm = ("0" + (today.getMonth() + 1)).slice(-2);
  var yyyy = today.getFullYear();
  var todayStr = dd + "/" + mm + "/" + yyyy;

  var execName = user.displayName;
  var seniorName = leadData.assignedSenior || "Mr. Vishal";

  if (user.role === "ADMIN") {
    if (leadData.salesExec) execName = leadData.salesExec;
  } else if (user.role === "SENIOR") {
    seniorName = user.displayName;
  }

  sheet.getRange(targetRow, 2).setValue(leadData.leadName);
  sheet.getRange(targetRow, 3).setValue(leadData.category);
  sheet.getRange(targetRow, 4).setValue(leadData.hospital || "NA");
  sheet.getRange(targetRow, 5).setValue(todayStr);
  sheet.getRange(targetRow, 6).setValue(leadData.status || "WARM");
  sheet.getRange(targetRow, 8).setValue(leadData.source || "Direct");
  sheet.getRange(targetRow, 9).setValue(execName);
  sheet.getRange(targetRow, 10).setValue(seniorName);
  sheet.getRange(targetRow, colMap.addressCol).setValue(leadData.city || "");

  if (leadData.phone) sheet.getRange(targetRow, colMap.phoneCol).setValue(leadData.phone);
  sheet.getRange(targetRow, colMap.waCol).setFormula('=HYPERLINK("http://wa.me/91"&L' + targetRow + ', B' + targetRow + ')');

  if (leadData.clientEmail) sheet.getRange(targetRow, colMap.emailCol).setValue(leadData.clientEmail);
  if (leadData.mapLocation) sheet.getRange(targetRow, colMap.mapCol).setValue(leadData.mapLocation);
  if (leadData.amount) sheet.getRange(targetRow, colMap.amountCol).setValue(leadData.amount);
  if (leadData.scopeOfWork && colMap.scopeCol) sheet.getRange(targetRow, colMap.scopeCol).setValue(leadData.scopeOfWork);

  if (leadData.initialRemark) {
    var shortDate = dd + "-" + mm + "-" + yyyy.toString().slice(-2);
    sheet.getRange(targetRow, colMap.remarksCol).setValue(shortDate + " : " + leadData.initialRemark + " (" + user.displayName + ")");
  }

  return { success: true };
}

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
