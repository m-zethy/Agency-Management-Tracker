function getPrimaryCurrency() {

  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const settings = activeFile.getSheetByName("SETTINGS");
  
  let primaryCurrency = settings.getRange(7, 3).getValue();
  if (primaryCurrency !== "") {
    primaryCurrency = "USD";
  }

  return primaryCurrency;

}

function getSecondaryCurrency() {

  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const settings = activeFile.getSheetByName("SETTINGS");

  let secondaryCurrency = settings.getRange(9, 3).getValue();
  switch (secondaryCurrency) {
    case "":
      secondaryCurrency = "";
      break;

    case "Philippine Peso":
      secondaryCurrency = "PHP";
      break;

    case "Malaysian Ringgit":
      secondaryCurrency = "MYR";
      break;

    case "Singapore Dollar":
      secondaryCurrency = "SGD";
      break;

    case "Euro":
      secondaryCurrency = "EUR";
      break;

    case "British Pound Sterling":
      secondaryCurrency = "GBP";
      break;

    case "Australian Dollar":
      secondaryCurrency = "AUD";
      break;

    case "Canadian Dollar":
      secondaryCurrency = "CAD";
      break;

    case "New Zealand Dollar":
      secondaryCurrency = "NZD";
      break;

    case "UAE Dirham":
      secondaryCurrency = "AED";
      break;

    case "Saudi Riyal":
      secondaryCurrency = "SAR";
      break;

    case "Indian Rupee":
      secondaryCurrency = "INR";
      break;

    case "Pakistani Rupee":
      secondaryCurrency = "PKR";
      break;

    case "Bangladeshi Taka":
      secondaryCurrency = "BDT";
      break;

    case "Indonesian Rupiah":
      secondaryCurrency = "IDR";
      break;

    case "Thai Baht":
      secondaryCurrency = "THB";
      break;

    case "Vietnamese Dong":
      secondaryCurrency = "VND";
      break;

    case "Japanese Yen":
      secondaryCurrency = "JPY";
      break;

    case "South Korean Won":
      secondaryCurrency = "KRW";
      break;

    case "Chinese Yuan":
      secondaryCurrency = "CNY";
      break;

    case "Hong Kong Dollar":
      secondaryCurrency = "HKD";
      break;

    case "Brazilian Real":
      secondaryCurrency = "BRL";
      break;

    case "Mexican Peso":
      secondaryCurrency = "MXN";
      break;

    case "South African Rand":
      secondaryCurrency = "ZAR";
      break;

    case "Nigerian Naira":
      secondaryCurrency = "NGN";
      break;

    default:
      secondaryCurrency = "";
  }

  return secondaryCurrency;

}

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

function getPersonnels(personnelType, whichDepartment, closerAcquisition, status, employmentType) {
  const refLinkProdMan = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F17").getValue().split("/");
  const refIDProdMan = refLinkProdMan[5];
  
  const dFile = SpreadsheetApp.openById(refIDProdMan);
  const personnelSettingsSheet = dFile.getSheetByName("PERSONNEL-SETTINGS");
  const lastRow = personnelSettingsSheet.getLastRow();
  
  let personnels = [];
  if (lastRow > 6) {
    personnels = personnelSettingsSheet.getRange(7, 1, lastRow-6, 7).getValues().filter(row => row[0] !== "");
  }

  if (personnels.length  > 0 && personnelType) {
    personnels = personnels.filter(row => String(row[1]).toUpperCase() === String(personnelType).toUpperCase());
  }

  if (personnels.length  > 0 && whichDepartment) {
    personnels = personnels.filter(row => String(row[2]).toUpperCase() === String(whichDepartment).toUpperCase());
  }

  if (personnels.length  > 0 && closerAcquisition) {
    personnels = personnels.filter(row => String(row[4]).toUpperCase() === String(closerAcquisition).toUpperCase());
  }

  if (personnels.length  > 0 && status) {
    personnels = personnels.filter(row => String(row[5]).toUpperCase() === String(status).toUpperCase());
  }

  if (personnels.length  > 0 && employmentType) {
    personnels = personnels.filter(row => String(row[6]).toUpperCase() === String(employmentType).toUpperCase());
  }

  return personnels;
}

function getPositions() {
  const refLinkProdMan = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F17").getValue().split("/");
  const refIDProdMan = refLinkProdMan[5];
  
  const dFile = SpreadsheetApp.openById(refIDProdMan);
  const generalSettingsSheet = dFile.getSheetByName("GENERAL-SETTINGS");
  const lastRow = generalSettingsSheet.getLastRow();

  let otherPositions = [];
  try {
    otherPositions = generalSettingsSheet.getRange(7, 1, lastRow - 6, 1).getValues().flat().filter(String);
  } catch {
    otherPositions = [];
  }

  return otherPositions;
}

function getRevisionClients() {
  return getClients("", "", "", "Yes");
}

function getNonRevisionClients() {
  const allClients = getClients();
  const revisonClients = getClients("", "", "", "Yes");

  const allClientNamesUpper = allClients.map(row => row[0].toUpperCase().trim());
  const revisionClientNamesUpper = revisonClients.map(row => row[0].toUpperCase().trim());

  let nonRevisionClients = [];

  for (let i = 0; i < allClientNamesUpper.length; i++) {
    if (revisionClientNamesUpper.includes(allClientNamesUpper[i])) continue;
    nonRevisionClients.push(allClients[i]);
  }

  return nonRevisionClients;
}

function getRegularEmployees() {
  return getPersonnels("Employee", "", "", "", "Regular");
} 