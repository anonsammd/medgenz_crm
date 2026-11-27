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
