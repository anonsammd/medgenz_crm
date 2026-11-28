var EDIT_REQUEST_HEADERS = [
  "Request ID",
  "Requested At",
  "Requested By",
  "Lead Row",
  "Lead Name",
  "Requested Changes",
  "Status",
  "Reviewed By",
  "Reviewed At",
  "Previous Values"
];

function getEditRequestSheet_() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = spreadsheet.getSheetByName(EDIT_REQUESTS_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(EDIT_REQUESTS_SHEET_NAME);
    sheet.getRange(1, 1, 1, EDIT_REQUEST_HEADERS.length).setValues([EDIT_REQUEST_HEADERS]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getLeadEditColumns_(colMap) {
  return {
    leadName: 2,
    category: 3,
    hospital: 4,
    status: 6,
    source: 8,
    salesExec: 9,
    assignedTo: 10,
    city: colMap.addressCol,
    phone: colMap.phoneCol,
    clientEmail: colMap.emailCol,
    mapLocation: colMap.mapCol,
    amount: colMap.amountCol,
    scopeOfWork: colMap.scopeCol,
    qty: colMap.qtyCol,
    unit: colMap.unitCol
  };
}

function getLeadEditValues_(sheet, row, columns) {
  var values = {};
  Object.keys(columns).forEach(function(field) {
    var column = columns[field];
    values[field] = column ? sheet.getRange(row, column).getDisplayValue().toString().trim() : "";
  });
  return values;
}

function createCRMEditRequest(payload) {
  var authenticated = authenticateUser(payload.userEmail, payload.userPin);
  var email = authenticated.email;
  var user = authenticated.user;
  if (user.role === "ADMIN") throw new Error("Admins can edit lead details directly.");

  var row = Number(payload.row);
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var leadSheet = spreadsheet.getSheetByName(SHEET_NAME) || spreadsheet.getSheets()[0];
  if (!row || Math.floor(row) !== row || row < 4 || row > leadSheet.getLastRow()) {
    throw new Error("Invalid lead.");
  }

  var salesExec = leadSheet.getRange(row, 9).getDisplayValue();
  var assignedTo = leadSheet.getRange(row, 10).getDisplayValue();
  if (!checkRowPermission(user, salesExec, assignedTo)) {
    throw new Error("Access Denied: Ye lead aapko assigned nahi hai.");
  }

  var colMap = getColumnMap(leadSheet);
  var columns = getLeadEditColumns_(colMap);
  var currentValues = getLeadEditValues_(leadSheet, row, columns);
  var requestedValues = payload.changes;
  if (!requestedValues || typeof requestedValues !== "object" || Array.isArray(requestedValues)) {
    throw new Error("Please specify the requested changes.");
  }

  var changes = {};
  var previousValues = {};
  Object.keys(requestedValues).forEach(function(field) {
    if (!Object.prototype.hasOwnProperty.call(columns, field)) {
      throw new Error("Invalid lead field: " + field);
    }
    if (!columns[field]) {
      throw new Error("This field is not available in the sheet: " + field);
    }
    if (typeof requestedValues[field] !== "string") {
      throw new Error("Invalid value for " + field + ".");
    }

    var value = normalizeForCellValidation_(leadSheet, row, columns[field], requestedValues[field].trim(), field);
    if (value !== currentValues[field]) {
      changes[field] = value;
      previousValues[field] = currentValues[field];
    }
  });

  if (Object.keys(changes).length === 0) {
    throw new Error("No changes were requested.");
  }

  getEditRequestSheet_().appendRow([
    Utilities.getUuid(),
    new Date(),
    email,
    row,
    currentValues.leadName,
    JSON.stringify(changes),
    "PENDING",
    "",
    "",
    JSON.stringify(previousValues)
  ]);
  return { success: true };
}

function getCRMEditRequests(emailInput, pinInput) {
  var authenticated = authenticateUser(emailInput, pinInput);
  if (authenticated.user.role !== "ADMIN") throw new Error("Admin access required.");

  var sheet = getEditRequestSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var rows = sheet.getRange(2, 1, lastRow - 1, EDIT_REQUEST_HEADERS.length).getValues();
  var requests = [];
  for (var i = rows.length - 1; i >= 0; i--) {
    var row = rows[i];
    if (row[6] !== "PENDING") continue;
    requests.push({
      id: row[0].toString(),
      requestedAt: Utilities.formatDate(new Date(row[1]), Session.getScriptTimeZone(), "dd-MM-yyyy HH:mm:ss"),
      requestedBy: row[2].toString(),
      leadRow: Number(row[3]),
      leadName: row[4].toString(),
      changes: JSON.parse(row[5]),
      previousValues: JSON.parse(row[9])
    });
  }
  return requests;
}

function reviewCRMEditRequest(emailInput, pinInput, requestId, action, overrides) {
  var authenticated = authenticateUser(emailInput, pinInput);
  var email = authenticated.email;
  if (authenticated.user.role !== "ADMIN") throw new Error("Admin access required.");

  var normalizedAction = (action || "").toString().toUpperCase();
  if (normalizedAction !== "APPROVE" && normalizedAction !== "REJECT") {
    throw new Error("Invalid edit request action.");
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var requestSheet = getEditRequestSheet_();
    var lastRequestRow = requestSheet.getLastRow();
    if (lastRequestRow < 2) throw new Error("Edit request not found.");

    var ids = requestSheet.getRange(2, 1, lastRequestRow - 1, 1).getDisplayValues();
    var requestSheetRow = 0;
    for (var i = 0; i < ids.length; i++) {
      if (ids[i][0] === requestId) {
        requestSheetRow = i + 2;
        break;
      }
    }
    if (!requestSheetRow) throw new Error("Edit request not found.");

    var request = requestSheet.getRange(requestSheetRow, 1, 1, EDIT_REQUEST_HEADERS.length).getValues()[0];
    if (request[6] !== "PENDING") throw new Error("This edit request has already been reviewed.");

    if (normalizedAction === "APPROVE") {
      var leadRow = Number(request[3]);
      var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
      var leadSheet = spreadsheet.getSheetByName(SHEET_NAME) || spreadsheet.getSheets()[0];
      if (!leadRow || Math.floor(leadRow) !== leadRow || leadRow < 4 || leadRow > leadSheet.getLastRow()) {
        throw new Error("The requested lead no longer exists.");
      }

      var colMap = getColumnMap(leadSheet);
      var columns = getLeadEditColumns_(colMap);
      var changes = JSON.parse(request[5]);
      if (!changes || typeof changes !== "object" || Array.isArray(changes)) {
        throw new Error("The edit request contains invalid changes.");
      }
      if (overrides && typeof overrides === "object" && !Array.isArray(overrides)) {
        Object.keys(overrides).forEach(function(field) {
          if (Object.prototype.hasOwnProperty.call(changes, field) && typeof overrides[field] === "string") {
            changes[field] = overrides[field].trim();
          }
        });
      }

      var fields = Object.keys(changes);
      if (fields.length === 0) throw new Error("The edit request contains no changes.");
      var normalizedChanges = {};
      fields.forEach(function(field) {
        if (!Object.prototype.hasOwnProperty.call(columns, field)) {
          throw new Error("Invalid lead field in edit request: " + field);
        }
        if (!columns[field] || typeof changes[field] !== "string") {
          throw new Error("Invalid value in edit request for " + field + ".");
        }
        normalizedChanges[field] = normalizeForCellValidation_(leadSheet, leadRow, columns[field], changes[field], field);
      });

      fields.forEach(function(field) {
        leadSheet.getRange(leadRow, columns[field]).setValue(normalizedChanges[field]);
        if (field === "phone") {
          leadSheet.getRange(leadRow, colMap.waCol).setFormula(
            '=HYPERLINK("http://wa.me/91"&' + colToLetter_(colMap.phoneCol) + leadRow + ', B' + leadRow + ')'
          );
        }
      });
      requestSheet.getRange(requestSheetRow, 6).setValue(JSON.stringify(normalizedChanges));
    }

    requestSheet.getRange(requestSheetRow, 7, 1, 3).setValues([[
      normalizedAction === "APPROVE" ? "APPROVED" : "REJECTED",
      email,
      new Date()
    ]]);
    return { success: true };
  } finally {
    lock.releaseLock();
  }
}
