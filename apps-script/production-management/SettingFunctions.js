function getClients(status, clientRateType, employeeRateType, withRevisionExpense, revisionRateType) {
  const refLinkProdMan = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F17").getValue().split("/");
  const refIDProdMan = refLinkProdMan[5];
  
  const dFile = SpreadsheetApp.openById(refIDProdMan);
  const clientSettingsSheet = dFile.getSheetByName("CLIENT-SETTINGS");
  const lastRow = clientSettingsSheet.getLastRow();

  let clients = [];
  if (lastRow > 6) {
    clients = clientSettingsSheet.getRange(7, 1, lastRow - 6, 18).getValues().filter(row => row[0] !== "");
  }

  if (clients.length > 0 && status) {
    clients = clients.filter(row => String(row[1]).toUpperCase() === String(status).toUpperCase());
  }

  if (clients.length > 0 && clientRateType) {
    clients = clients.filter(row => String(row[3]).toUpperCase() === String(clientRateType).toUpperCase());
  }

  if (clients.length > 0 && employeeRateType) {
    clients = clients.filter(row => String(row[7]).toUpperCase() === String(employeeRateType).toUpperCase());
  }

  if (clients.length > 0 && String(withRevisionExpense).toUpperCase() === "YES") {
    clients = clients.filter(row => (row[14] !== "" && row[14] !== "---") && (row[15] !== "" && row[15] !== "---") && (row[16] !== "" && row[16] !== "---"));
    if (revisionRateType) {
      clients = clients.filter(row => String(row[14]).toUpperCase() === String(revisionRateType).toUpperCase());
    }
  }

  return clients;

}

function getEmployees() {
  const refLinkProdMan = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F5").getValue().split("/");
  const refIDProdMan = refLinkProdMan[5];
  
  const file = SpreadsheetApp.openById(refIDProdMan);
  const main = file.getSheetByName("MAIN DASHBOARD");
  const lastRow = main.getLastRow();

  try {
    return main.getRange(9, 14, lastRow-8, 2).getValues().filter(row => row[1] !== "Terminated" && row[1] !== "Quit" && row[1] !== "").map(row => row[0]);
  } catch {
    return [];
  }
}

function getActiveAndPausedClients() {
  const activeClients = getClients("Active");
  const pausedClients = getClients("Paused");

  return [...activeClients, ...pausedClients];

}