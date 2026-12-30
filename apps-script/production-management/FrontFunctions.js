function onOpen() {

  const ui = SpreadsheetApp.getUi();

  const dataManagement = ui.createMenu("Data Management")
    .addItem("Store Data", "storeDataRunner")
    .addItem("Retrieve Data", "retrieveDataRunner");

  const testingSite = ui.createMenu("Testing Sites")
    .addItem("Testing Functions", "testingSite")
    .addItem("Testing GUI", "testingSiteHTML_A");

  ui.createMenu("Task Manager")
    .addItem("Complete Synchronization", "completeSynchronzationRunner")
    .addItem("Production Status Sync", "productionStatusSyncRunner")
    .addItem("Distribute New Tasks", "distributeNewTasksRunner")
    .addSeparator()
    .addSubMenu(dataManagement)
    .addSeparator()
    .addSubMenu(testingSite)
    .addToUi();  

}

function uiTester(a) {

  const start = Date.now();

  while (Date.now() - start < 3000) {

  }

  if (a === "error") {
    throw new Error();
  } 

  return "Success bruh...";

}

function testingSite() {

  //alertDialog("loadingUI", "Hello, this is a message.", "Title", "Header", 0);
  //tableRowAdjustment(5, "minus", "PRODUCTION-TASKS");

  //retrieveData(["all"], "2026-08-01", "2026-08-29");

  Logger.log(getActiveAndPausedClients());

}

function testingSiteHTML_A() {
  const html  = HtmlService.createHtmlOutputFromFile("TestingSite");
  SpreadsheetApp.getUi().showModalDialog(html.setHeight(350).setWidth(500), "TestingSite");
}
function testingSiteHTML_B(parameterA, parameterB, parameterC) {
  Logger.log("Start Date: " + JSON.stringify(parameterA));
  Logger.log("End Date: " + JSON.stringify(parameterB));
  Logger.log("Array: " + JSON.stringify(parameterC));
}

function underMaintenance() {
  alert("Error:", "The chosen function is currently under maintenance.");
}




