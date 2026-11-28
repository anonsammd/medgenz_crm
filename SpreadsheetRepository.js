function getColumnMap(sheet) {
  var lastCol = Math.max(sheet.getLastColumn(), 24);
  var headers = sheet.getRange(3, 1, 1, lastCol).getDisplayValues()[0];

  var addressCol = 11;         // Col K: Address
  var phoneCol = 12;           // Col L: Phone Number
  var waCol = 13;              // Col M: whatsapp
  var emailCol = 14;           // Col N: MAIL ID
  var scopeCol = 15;           // Col O: SCOPE OF WORK
  var qtyCol = 16;             // Col P: QTY
  var unitCol = 17;            // Col Q: UNIT
  var quotationCol = 18;       // Col R: Quotation
  var amountCol = 19;          // Col S: DEAL AMOUNT
  var closingMonthCol = 20;    // Col T: Closing month
  var followupStatusCol = 21;  // Col U: FOLLOW-UP STATUS
  var lastInteractionCol = 22; // Col V: LAST INTERACTION DATE
  var lastCalledCol = 23;      // Col W: Last Called laps
  var remarksCol = 24;         // Col X: LAST INTERACTION
  var daysCol = 7;             // Col G: Days Lapsed
  var mapCol = 0;              // Optional Google Maps Link column

  for (var c = 0; c < headers.length; c++) {
    var colNum = c + 1;
    var h = (headers[c] || "").toString().toLowerCase().trim();
    if (!h) continue;

    var hn = h.replace(/\s+/g, "");
    if (hn.indexOf("scopeofwork") !== -1) { scopeCol = colNum; continue; }
    if (hn.indexOf("lastcalled") !== -1) { lastCalledCol = colNum; continue; }
    if (hn.indexOf("lastinteractiondate") !== -1) { lastInteractionCol = colNum; continue; }
    if (hn === "lastinteraction" || h.indexOf("remark") !== -1 || h.indexOf("conversation") !== -1) {
      remarksCol = colNum;
      continue;
    }
    if (hn.indexOf("dayslapsed") !== -1) { daysCol = colNum; continue; }
    if (hn.indexOf("closingmonth") !== -1) { closingMonthCol = colNum; continue; }
    if (hn.indexOf("follow-upstatus") !== -1 || hn.indexOf("followupstatus") !== -1) {
      followupStatusCol = colNum;
      continue;
    }

    if (h === "address" || h === "city" || h === "city / state") {
      addressCol = colNum;
    } else if (h === "phone number" || h === "phone" || h === "mobile" || h === "contact number") {
      phoneCol = colNum;
    } else if (h === "whatsapp") {
      waCol = colNum;
    } else if (h === "qty" || h === "quantity") {
      qtyCol = colNum;
    } else if (h === "unit" || h === "units") {
      unitCol = colNum;
    } else if (h === "quotation") {
      quotationCol = colNum;
    } else if (h.indexOf("amount") !== -1 || h.indexOf("deal") !== -1) {
      amountCol = colNum;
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
    scopeCol: scopeCol,
    qtyCol: qtyCol,
    unitCol: unitCol,
    quotationCol: quotationCol,
    amountCol: amountCol,
    closingMonthCol: closingMonthCol,
    followupStatusCol: followupStatusCol,
    remarksCol: remarksCol,
    daysCol: daysCol,
    lastInteractionCol: lastInteractionCol,
    lastCalledCol: lastCalledCol,
    maxCol: Math.max(lastCol, remarksCol, mapCol)
  };
}

function colToLetter_(colNum) {
  var letter = "";
  var n = colNum;
  while (n > 0) {
    var rem = (n - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    n = Math.floor((n - 1) / 26);
  }
  return letter;
}

function mergeUniqueOptions_(primary, secondary) {
  var seen = {};
  var out = [];
  [primary || [], secondary || []].forEach(function(arr) {
    for (var i = 0; i < arr.length; i++) {
      var val = (arr[i] || "").toString().trim();
      if (val && !seen[val]) {
        seen[val] = true;
        out.push(val);
      }
    }
  });
  return out;
}

function getRuleAllowedValues_(rule) {
  if (!rule) return null;
  var type = rule.getCriteriaType();
  var vals = rule.getCriteriaValues();
  var list = [];
  if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
    list = vals[0] || [];
  } else if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE) {
    var grid = vals[0].getDisplayValues();
    for (var r = 0; r < grid.length; r++) {
      for (var k = 0; k < grid[r].length; k++) list.push(grid[r][k]);
    }
  } else {
    return null;
  }
  var seen = {}, out = [];
  for (var i = 0; i < list.length; i++) {
    var v = (list[i] || "").toString().trim();
    if (v && !seen[v]) { seen[v] = true; out.push(v); }
  }
  return out;
}

function normalizeForCellValidation_(sheet, row, col, value, fieldLabel) {
  var v = (value || "").toString().trim();
  if (!v) return "";
  var cell = sheet.getRange(row, col);
  var rule = cell.getDataValidation();
  if (!rule) return v;
  var allowed = getRuleAllowedValues_(rule);
  if (!allowed || allowed.length === 0) return v;

  var low = v.toLowerCase();
  for (var i = 0; i < allowed.length; i++) {
    if (allowed[i] === v) return v;
  }
  for (var j = 0; j < allowed.length; j++) {
    if (allowed[j].toLowerCase() === low) return allowed[j];
  }
  if (!rule.getAllowInvalid()) {
    throw new Error((fieldLabel || "Field") + ' "' + v + '" is not in the sheet dropdown list. Please choose a valid option.');
  }
  return v;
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
      var out = getRuleAllowedValues_(rules[i][0]);
      if (out && out.length > best.length) best = out;
    }
  } catch (e) { }
  return best;
}

// Remarks se latest Scheduled Follow-up Date, Time aur Type nikalna
