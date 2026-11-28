var SHEET_NAME = "MedGenz Client List 2026";
var EDIT_REQUESTS_SHEET_NAME = "CRM Edit Requests";

var SCOPE_OF_WORK_OPTIONS = [
  "MOT",
  "SEMI-MOT",
  "MOT-OPHTH",
  "MOT-CATH",
  "MOT-IVF",
  "OT-RENO",
  "MGPS",
  "MGPS-MAN",
  "MGPS-OUT",
  "MGPS-BHP",
  "MGPS-PEND",
  "DOOR-HERM",
  "DOOR-PPGI",
  "DOOR-LEAD",
  "FLOOR-ESD",
  "FLOOR-EPOXY",
  "HVAC-AHU",
  "PASS-BOX",
  "SCRUB-STN",
  "XRAY-VIEW",
  "CTRL-PNL",
  "CSSD",
  "AUTO-CLV",
  "ETO-STER",
  "ULTR-CLN",
  "FURN-HOSP",
  "BED-ICU",
  "BED-GEN",
  "OT-TABLE",
  "OT-LIGHT",
  "TROLLEY",
  "ANESTH-WS",
  "PARA-MON",
  "AMC-MOT",
  "AMC-MGPS",
  "CONS-DESIGN",
  "MOT + MGPS",
  "MOT + MGPS + CSSD",
  "MOT + FURN-HOSP",
  "ICU-SETUP",
  "NICU-SETUP",
  "ICU-CUBICLE",
  "NICU-WARMER",
  "NICU-PHOTO",
  "NICU-INCUB",
  "VENT-ICU",
  "INF-PUMP",
  "MOT + ICU",
  "MOT + MGPS + ICU",
  "MGPS-REG"
];

var UNIT_OPTIONS = [
  "Nos.",
  "Lot",
  "Job",
  "Lot / Set",
  "Beds / Points",
  "Sq. Ft. / Lot",
  "Year"
];

// Dummy placeholders: replace with each person's WhatsApp number, country code followed by digits.
var USERS_CONFIG = {
  "sales@medgenz.com": { role: "ADMIN", displayName: "Admin (Sales)", pin: "1111", phone: "910000000001", names: [] },
  "vishal@medgenz.com": { role: "ADMIN", displayName: "Mr. Vishal", pin: "2222", phone: "91882830112", names: [] },
  "contact@medgenz.com": { role: "SENIOR", displayName: "Mr. Ramanand", pin: "9001", phone: "910000000003", names: ["ramanand"] },
  "krishna.jha@medgenz.com": { role: "SENIOR", displayName: "Mr. Krishna", pin: "9002", phone: "910000000004", names: ["krishna"] },
  "mohd.abid@medgenz.com": { role: "SENIOR", displayName: "Mr. Abid", pin: "9003", phone: "910000000005", names: ["abid"] },
  "komal.medgenz@gmail.com": { role: "SENIOR", displayName: "Mrs. Komal", pin: "3333", phone: "910000000006", names: ["komal"] },
  "kishan.medgenz@gmail.com": { role: "STAFF", displayName: "Mr. Kishan", pin: "4444", phone: "919289994974", names: ["kishan"] },
  "mdmozzamil.medgenz@gmail.com": { role: "STAFF", displayName: "Mr. Mozzamil", pin: "5555", phone: "910000000008", names: ["mozzamil", "muzzamil"] },
  "sanjana.medgenz@gmail.com": { role: "STAFF", displayName: "Mrs. Sanjana", pin: "7777", phone: "910000000009", names: ["sanjana"] },
  "sahil.medgenz@gmail.com": { role: "STAFF", displayName: "Mr. Sahil", pin: "8888", phone: "910000000010", names: ["sahil"] }
};

function getTeamPhoneNumbers() {
  var phoneNumbers = {};
  Object.keys(USERS_CONFIG).forEach(function(email) {
    var user = USERS_CONFIG[email];
    if (user.phone) phoneNumbers[user.displayName.toLowerCase()] = user.phone;
  });
  return phoneNumbers;
}
