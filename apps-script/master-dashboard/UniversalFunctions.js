function masterFile() {
  const refLinkProdMan = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F5").getValue().split("/");
  const refIDProdMan = refLinkProdMan[5];
  return SpreadsheetApp.openById(refIDProdMan);
}

function productionFile() {
  const refLinkProdMan = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F8").getValue().split("/");
  const refIDProdMan = refLinkProdMan[5];
  return SpreadsheetApp.openById(refIDProdMan);
}

function employeeFile() {
  const refLinkEmpTra = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F11").getValue().split("/");
  const refIDEmpTra = refLinkEmpTra[5];
  return SpreadsheetApp.openById(refIDEmpTra);
}

function incomeFile() {
  const refLinkFinMan = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F14").getValue().split("/");
  const refIDFinMan = refLinkFinMan[5];
  return SpreadsheetApp.openById(refIDFinMan);
}

function databaseFile() {
  const refLinkDatBas = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F17").getValue().split("/");
  const refIDDatBas = refLinkDatBas[5];
  return SpreadsheetApp.openById(refIDDatBas);
}

function alert(title, message) {
  const ui = SpreadsheetApp.getUi();
  ui.alert(title, message, ui.ButtonSet.OK)
}

function alertDialog(mode, message, title) {
  const html = HtmlService.createTemplateFromFile("AlertDialog");
  html.mode = mode;
  html.message = message;
  html.title = title;
  SpreadsheetApp.getUi().showModalDialog(html.evaluate().setWidth(500).setHeight(350), " ");
}