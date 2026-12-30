// GENERAL FUNCTIONS ================================================== //

function onOpen() {

  const ui = SpreadsheetApp.getUi();

  const changePersonnelDetails = ui.createMenu("Change Personnel Details")
  .addItem("Change Owner Details", "changeOwnerDetails")
  .addItem("Change Employee Details", "changeEmployeeDetails");

  const insertNewPersonnel = ui.createMenu("Insert Personnel")
    .addItem("Insert New Owner", "insertNewOwners")
    .addItem("Insert New Employee", "insertNewEmployees");

  const insertNew = ui.createMenu("Insert New")
    .addItem("Insert New Client", "addingNewClients")
    .addSubMenu(insertNewPersonnel);

  const changeDetails = ui.createMenu("Change Details")
    .addItem("Change Client Details", "changeDetailsClients")
    .addSubMenu(changePersonnelDetails);

  const rateAdjustment = ui.createMenu("Rate Adjustment")
    .addItem("Adjust Client Revenue", "changeClientRevenue")
    .addItem("Adjust Employee Expense", "changeEmployeeExpense")
    .addItem("Adjust Regular Employee Expense", "changeRegEmpExpense");

  const revisionExpense = ui.createMenu("Revision Expense")
    .addItem("New Revision Expense", "newRevisionExpense")
    .addItem("Adjust Revision Expense", "adjustRevisionExpense")
    .addItem("Delete Revision Expense", "deletingRevisionExpense");

  const managementFunctions = ui.createMenu("Management Functions")
    .addSubMenu(insertNew)
    .addSubMenu(changeDetails)
    .addSubMenu(rateAdjustment)
    .addSubMenu(revisionExpense);

  const databaseFunctions = ui.createMenu("Database Functions")
    .addItem("Update Production Database", "databaseUpdateProduction")
    .addItem("Update Employee Database", "databaseUpdateEmployee")
    .addItem("Testing Site", "testingSite");  

  ui.createMenu("Task Manager")
    .addSubMenu(managementFunctions)
    .addSubMenu(databaseFunctions)
    .addToUi();  

}

function uiTester(a) {

  const start = Date.now();

  while (Date.now() - start < 3000) {

  }

  if (a === "error") {
    throw new Error();
  } 

}

function testingSite() {

  alertDialog("successUI", "This is a message", "Title");

}

function underMaintenance() {
  alert("Error:", "The chosen function is currently under maintenance.");
}










