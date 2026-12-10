const newAudit = document.querySelector("#nueva");
function showNewAudit() {
  if (window.location.hash === "#nueva" && newAudit) {
    newAudit.open = true;
  }
}
window.addEventListener("hashchange", showNewAudit);
showNewAudit();
