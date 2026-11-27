function authenticateUser(emailInput, pinInput) {
  var email = (emailInput || "").toLowerCase().trim();
  var pin = (pinInput || "").toString().trim();
  var user = USERS_CONFIG[email];

  if (!user || user.pin !== pin) {
    throw new Error("Invalid Email ID ya PIN! Kripya sahi details daalein.");
  }
  return { email: email, user: user };
}

function checkRowPermission(user, salesExec, assignedSenior) {
  if (user.role === "ADMIN") return true;
  var combined = ((salesExec || "") + " " + (assignedSenior || "")).toLowerCase();
  for (var i = 0; i < user.names.length; i++) {
    if (combined.indexOf(user.names[i].toLowerCase()) !== -1) return true;
  }
  return false;
}
