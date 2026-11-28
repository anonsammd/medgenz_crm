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

function verifyAndGetCRMData(emailInput, pinInput) {
  var authenticated = authenticateUser(emailInput, pinInput);
  var email = authenticated.email;
  var user = authenticated.user;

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
          qty: colMap.qtyCol ? (r[colMap.qtyCol - 1] || "").toString().trim() : "",
          unit: colMap.unitCol ? (r[colMap.unitCol - 1] || "").toString().trim() : "",
          quotation: colMap.quotationCol ? (r[colMap.quotationCol - 1] || "").toString().trim() : "",
          closingMonth: colMap.closingMonthCol ? (r[colMap.closingMonthCol - 1] || "").toString().trim() : "",
          followupStatus: colMap.followupStatusCol ? (r[colMap.followupStatusCol - 1] || "").toString().trim() : "",
          status: statusVal,
          source: r[7],
          salesExec: salesExec || "Unassigned",
          assignedTo: assignedSenior || "Unassigned",
          city: (r[colMap.addressCol - 1] || "").toString().trim(),
          phone: (r[colMap.phoneCol - 1] || "").toString().trim(),
          clientEmail: (r[colMap.emailCol - 1] || "").toString().trim(),
          mapLocation: colMap.mapCol ? (r[colMap.mapCol - 1] || "").toString().trim() : "",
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
    teamPhoneNumbers: isAdmin ? getTeamPhoneNumbers() : {},
    hasMapCol: colMap.mapCol > 0,
    categoryOptions: getListOptions(sheet, 3),  // Col C: Category
    sourceOptions: getListOptions(sheet, 8),    // Col H: Lead Came From
    scopeOptions: mergeUniqueOptions_(SCOPE_OF_WORK_OPTIONS, colMap.scopeCol ? getListOptions(sheet, colMap.scopeCol) : []),
    unitOptions: mergeUniqueOptions_(UNIT_OPTIONS, colMap.unitCol ? getListOptions(sheet, colMap.unitCol) : []),
    leads: leads.reverse()
  };
}

function updateLeadCRM(payload) {
  var authenticated = authenticateUser(payload.userEmail, payload.userPin);
  var email = authenticated.email;
  var user = authenticated.user;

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

  if (user.role === "ADMIN") {
    if (payload.status) sheet.getRange(row, 6).setValue(payload.status);
    if (payload.city !== undefined) sheet.getRange(row, colMap.addressCol).setValue(payload.city);
    if (payload.phone !== undefined) {
      sheet.getRange(row, colMap.phoneCol).setValue(payload.phone);
      sheet.getRange(row, colMap.waCol).setFormula('=HYPERLINK("http://wa.me/91"&' + colToLetter_(colMap.phoneCol) + row + ', B' + row + ')');
    }
    if (payload.clientEmail !== undefined) sheet.getRange(row, colMap.emailCol).setValue(payload.clientEmail);
    if (payload.mapLocation !== undefined && colMap.mapCol) sheet.getRange(row, colMap.mapCol).setValue(payload.mapLocation);
    if (payload.amount !== undefined && payload.amount !== "") sheet.getRange(row, colMap.amountCol).setValue(payload.amount);
    if (payload.scopeOfWork !== undefined && colMap.scopeCol) {
      sheet.getRange(row, colMap.scopeCol).setValue(normalizeForCellValidation_(sheet, row, colMap.scopeCol, payload.scopeOfWork, "Scope of Work"));
    }
    if (payload.qty !== undefined && colMap.qtyCol) sheet.getRange(row, colMap.qtyCol).setValue(payload.qty);
    if (payload.unit !== undefined && colMap.unitCol) {
      sheet.getRange(row, colMap.unitCol).setValue(normalizeForCellValidation_(sheet, row, colMap.unitCol, payload.unit, "UNIT"));
    }

    if (payload.salesExec) {
      sheet.getRange(row, 9).setValue(payload.salesExec);
      salesExec = payload.salesExec;
    }
    if (payload.assignedTo) {
      sheet.getRange(row, 10).setValue(payload.assignedTo);
      assignedTo = payload.assignedTo;
    }
  }

  var leadPhone = sheet.getRange(row, colMap.phoneCol).getDisplayValue();
  var leadCity = sheet.getRange(row, colMap.addressCol).getDisplayValue();
  var leadMapLocation = colMap.mapCol ? sheet.getRange(row, colMap.mapCol).getDisplayValue() : "";
  var parts = payload.dateStr.split("-");
  var formattedDate = parts[2] + "-" + parts[1] + "-" + parts[0].slice(-2);
  var recordedTime = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "HH:mm:ss");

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

    var mapInfo = leadMapLocation ? "\nLocation/Map: " + leadMapLocation : (leadCity ? "\nCity: " + leadCity : "");
    var eventTitle = "[" + fType + "] " + clientName + (hospitalName ? " (" + hospitalName + ")" : "");
    var eventDesc = "Type: " + fType + "\nSales Exec: " + salesExec + "\nSenior: " + assignedTo + "\nPhone: " + leadPhone + mapInfo + "\nNote: " + (payload.note || "Follow-up");

    var guests = "vishal@medgenz.com";
    if (email !== "vishal@medgenz.com" && email !== "sales@medgenz.com") guests += "," + email;

    var calendar = CalendarApp.getDefaultCalendar();
    var event = calendar.createEvent(eventTitle, startDateTime, endDateTime, {
      description: eventDesc,
      location: leadMapLocation || leadCity || "",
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
  var newEntry = formattedDate + " " + recordedTime + " : " + mainNote + followupText + fileLinkText + " (" + user.displayName + ")";
  var updatedText = existingText ? newEntry + "\n" + existingText : newEntry;

  cell.setValue(updatedText);
  return { success: true };
}

function createNewLeadCRM(leadData) {
  var authenticated = authenticateUser(leadData.userEmail, leadData.userPin);
  var email = authenticated.email;
  var user = authenticated.user;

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
  sheet.getRange(targetRow, colMap.waCol).setFormula('=HYPERLINK("http://wa.me/91"&' + colToLetter_(colMap.phoneCol) + targetRow + ', B' + targetRow + ')');

  if (leadData.clientEmail) sheet.getRange(targetRow, colMap.emailCol).setValue(leadData.clientEmail);
  if (leadData.mapLocation && colMap.mapCol) sheet.getRange(targetRow, colMap.mapCol).setValue(leadData.mapLocation);
  if (leadData.amount) sheet.getRange(targetRow, colMap.amountCol).setValue(leadData.amount);
  if (leadData.scopeOfWork && colMap.scopeCol) {
    sheet.getRange(targetRow, colMap.scopeCol).setValue(normalizeForCellValidation_(sheet, targetRow, colMap.scopeCol, leadData.scopeOfWork, "Scope of Work"));
  }
  if (leadData.qty !== undefined && leadData.qty !== "" && colMap.qtyCol) sheet.getRange(targetRow, colMap.qtyCol).setValue(leadData.qty);
  if (leadData.unit && colMap.unitCol) {
    sheet.getRange(targetRow, colMap.unitCol).setValue(normalizeForCellValidation_(sheet, targetRow, colMap.unitCol, leadData.unit, "UNIT"));
  }

  if (leadData.initialRemark) {
    var shortDate = dd + "-" + mm + "-" + yyyy.toString().slice(-2);
    var recordedTime = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "HH:mm:ss");
    sheet.getRange(targetRow, colMap.remarksCol).setValue(shortDate + " " + recordedTime + " : " + leadData.initialRemark + " (" + user.displayName + ")");
  }

  return { success: true };
}
