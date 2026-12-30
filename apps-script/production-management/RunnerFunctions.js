function completeSynchronzationRunner() {
  alertDialog("loadingUI", "Complete Synchronization is currently running. Please wait a moment.", "Syncing", "Complete Synchronization", 1);
}

function productionStatusSyncRunner() {
  alertDialog("loadingUI", "Status Syncing is currently running. Please wait a moment.", "Syncing", "Production Status Sync", 2);
}

function distributeNewTasksRunner() {
  alertDialog("loadingUI", "Task Distribution is currently running. Please wait a moment.", "Distributing", "Distribute New Task", 3);
}

function divisionOfTasksRunner() {
  alertDialog("loadingUI", "Newly inputted tasks are being allocated. Please wait a moment.", "Allocating", "New Task Input", 4);
}

function storeDataRunner() {
  alertDialog("loadingUI", "Data are being stored on the database. Please wait a moment.", "Storing", "Store Data", 5);
}

function retrieveDataRunner() {
  const html = HtmlService.createHtmlOutputFromFile("DataRetrieval");
  SpreadsheetApp.getUi().showModalDialog(html.setWidth(500).setHeight(350), "Retrieve Data");
}