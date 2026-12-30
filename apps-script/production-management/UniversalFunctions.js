// PULLING MASTER DASHBOARD FILE ----- //
function masterFile() {
  const refLinkProdMan = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F5").getValue().split("/");
  const refIDProdMan = refLinkProdMan[5];
  return SpreadsheetApp.openById(refIDProdMan);
}

// PULLING PRODUCTION MANAGEMENT FILE ----- //
function productionFile() {
  const refLinkProdMan = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F8").getValue().split("/");
  const refIDProdMan = refLinkProdMan[5];
  return SpreadsheetApp.openById(refIDProdMan);
}

// PULLING EMPLOYEE TRACKER FILE ----- //
function employeeFile() {
  const refLinkEmpTra = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F11").getValue().split("/");
  const refIDEmpTra = refLinkEmpTra[5];
  return SpreadsheetApp.openById(refIDEmpTra);
}

// PULLING FINANCIAL MANAGEMENT FILE ----- //
function financialFile() {
  const refLinkFinMan = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F14").getValue().split("/");
  const refIDFinMan = refLinkFinMan[5];
  return SpreadsheetApp.openById(refIDFinMan);
}

// PULLING DATABASE FILE ----- //
function databaseFile() {
  const refLinkDatBas = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F17").getValue().split("/");
  const refIDDatBas = refLinkDatBas[5];
  return SpreadsheetApp.openById(refIDDatBas);
}

// NOTIFICATION DIALOGS ----- //
function alertDialog(mode, message, title, header, whichFunction, rightButton, leftButton) {
  const html = HtmlService.createTemplateFromFile("AlertDialog");
  html.mode = mode;
  html.message = message;
  html.title = title;
  html.rButton = rightButton;
  html.lButton = leftButton;
  html.whichFunction = whichFunction;

  if (header) {
    SpreadsheetApp.getUi().showModalDialog(html.evaluate().setWidth(500).setHeight(350), header);
  }
  else {
    SpreadsheetApp.getUi().showModalDialog(html.evaluate().setWidth(500).setHeight(350), " ");
  }
  
}

// FUNCTION TO RUN ----- //
function runWhichFunction(number) {
  switch (number) {
    case 0:
      return uiTester("success");

    case 1:
      return completeSynchronzation();

    case 2:
      return productionStatusSync();

    case 3:
      return distributeNewTasks();

    case 4:
      return divisionOfTasks();

    case 5:
      return storeData();

    case 6:
      return retrieveData();    

    default:
      throw new Error("Invalid function number: " + number);
  }
}




