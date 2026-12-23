// Night printing was dropped on 08-Dec-2026, and its 8 am email in Code.gs v18. This file stays because the automatic deploy
// never deletes a file from Apps Script. If the old timer still calls it, it only switches that timer off.
function nightPrintEmail() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'nightPrintEmail') ScriptApp.deleteTrigger(t);
  });
}
