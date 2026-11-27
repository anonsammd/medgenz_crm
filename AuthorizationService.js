function checkRowPermission(user, salesExec, assignedSenior) {
  if (user.role === "ADMIN") return true;
  var combined = ((salesExec || "") + " " + (assignedSenior || "")).toLowerCase();
  for (var i = 0; i < user.names.length; i++) {
    if (combined.indexOf(user.names[i].toLowerCase()) !== -1) return true;
  }
  return false;
}
