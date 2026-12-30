// UPDATE ========================================================================= //
// > Everything is already completed but not optimized.
// > You need to add more validation of  existence and  error handling feature.
// > Overall, it functions as intended.
// > NOTE:  YOU MUST ADJUST THE HTML FOR PROPER FLOW OF SYSTEM.
// ================================================================================ //


function changeClientRevenue() {
  const html = HtmlService.createTemplateFromFile("AdjustingRevenue");
  html.mode = "Client";
  SpreadsheetApp.getUi().showModalDialog(html.evaluate().setHeight(350).setWidth(500), "Adjusting Client Revenue");
}
function changingClientRevenue(name, newRateType, newCurrency, newAmount) { 
  const firstCurrency = getPrimaryCurrency();
  const secondCurrency = getSecondaryCurrency();

  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const dFile = databaseFile();
  
  const main = activeFile.getSheetByName("CLIENT DASHBOARD");
  const dataB = dFile.getSheetByName("CLIENT-SETTINGS");

  const preHisRecLifecycle = previousHistoricalRecord(name, "client", "rateHis", "latestLifecycle");
  if (!preHisRecLifecycle) {
    throw new Error("This Client has no recorded data. Please make sure to use Insert Client before adjusting its rate details.");
  }
  Logger.log(preHisRecLifecycle);
  let newLifecycle = "";
  const previousLifecycleUpper = preHisRecLifecycle.toUpperCase().trim();
  if (previousLifecycleUpper === "ACTIVATED" || previousLifecycleUpper === "ADJUSTED" || previousLifecycleUpper === "REACTIVATED") {
    newLifecycle = "Adjusted";
  } else if (previousLifecycleUpper === "DELETED") {
    throw new Error("This Client has already been deleted. No existing data can be adjusted.");
  }

  const clients = getClients().map(client => client[0]);

  if (clients.length > 0) {

    let clientNumber = -1;  
    for (let i = 0; i < clients.length; i++) {
      if (clients[i].toUpperCase() !== name.toUpperCase()) continue;
      clientNumber = i + 1;
      break;
    }

    if (clientNumber === -1) {
      throw new Error("Client chosen doesn't exists on the Client list. Please try again.");
    }

    let newRevenue = [];

    if (newCurrency === firstCurrency) {
      newRevenue = [newRateType,newAmount,`=GOOGLEFINANCE("CURRENCY:${firstCurrency+secondCurrency}")*F${clientNumber+8}`];
    } else if (newCurrency === secondCurrency){
      newRevenue = [newRateType,`=GOOGLEFINANCE("CURRENCY:${secondCurrency+firstCurrency}")*G${clientNumber+8}`,newAmount];
    }

    main.getRange(clientNumber+8, 5, 1, 3).clearContent();
    main.getRange(clientNumber+8, 5, 1, 3).setValues([newRevenue]);

    SpreadsheetApp.flush();

    const bothAmounts = main.getRange(clientNumber+8, 6, 1, 2).getValues().flat(); //Logger.log([name, newRateType]); Logger.log(bothAmounts);

    dataB.getRange(clientNumber + 6, 4, 1, 4).clearContent();
    dataB.getRange(clientNumber + 6, 4, 1, 4).setValues([[newRateType, newCurrency, ...bothAmounts]]);

    historicalRecord([name, newLifecycle, newRateType, newCurrency, ...bothAmounts], "Client", "rateHis");

    return "Client revenue was adjusted successfully.";

  } else {
    throw new Error("There are no listed Clients. Please insert a Client and try again.");
  }
} // COMPLETE


function changeEmployeeExpense() {
  const html = HtmlService.createTemplateFromFile("AdjustingRevenue");
  html.mode = "Employee";
  SpreadsheetApp.getUi().showModalDialog(html.evaluate().setHeight(350).setWidth(500), "Adjusting Employee Expense");
}
function changingEmployeeExpense(name, newRateType, newCurrency, newAmount) { 
  const firstCurrency = getPrimaryCurrency();
  const secondCurrency = getSecondaryCurrency();

  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const dFile = databaseFile();
  
  const main = activeFile.getSheetByName("CLIENT DASHBOARD");
  const dataB = dFile.getSheetByName("CLIENT-SETTINGS");

  const preHisRecLifecycle = previousHistoricalRecord(name, "client", "rateHis", "latestLifecycle");
  if (!preHisRecLifecycle) {
    throw new Error("This Client has no recorded data. Please make sure to use Insert Client before adjusting its rate details.");
  }

  let newLifecycle = "";
  const previousLifecycleUpper = preHisRecLifecycle.toUpperCase().trim();
  if (previousLifecycleUpper === "ACTIVATED" || previousLifecycleUpper === "ADJUSTED" || previousLifecycleUpper === "REACTIVATED") {
    newLifecycle = "Adjusted";
  } else if (previousLifecycleUpper === "DELETED") {
    throw new Error("This Client has already been deleted. No existing data can be adjusted.");
  }

  const clients = getClients().map(client => client[0]);

  if (clients.length > 0) {

    let clientNumber = -1;  
    for (let i = 0; i < clients.length; i++) {
      if (clients[i].toUpperCase() !== name.toUpperCase()) continue;
      clientNumber = i + 1;
      break;
    }

    if (clientNumber === -1) {
      throw new Error("Client chosen doesn't exists on the Client list. Please try again.");
    }

    let newRevenue = [];

    if (newCurrency === firstCurrency) {
      newRevenue = [newRateType,newAmount,`=GOOGLEFINANCE("CURRENCY:${firstCurrency+secondCurrency}")*I${clientNumber+8}`];
    } else if (newCurrency === secondCurrency){
      newRevenue = [newRateType,`=GOOGLEFINANCE("CURRENCY:${secondCurrency+firstCurrency}")*J${clientNumber+8}`,newAmount];
    }

    main.getRange(clientNumber+8, 8, 1, 3).clearContent();
    main.getRange(clientNumber+8, 8, 1, 3).setValues([newRevenue]);

    SpreadsheetApp.flush();

    const bothAmounts = main.getRange(clientNumber+8, 9, 1, 2).getValues().flat(); //Logger.log([name, newRateType]); Logger.log(bothAmounts);

    dataB.getRange(clientNumber + 6, 8, 1, 4).clearContent();
    dataB.getRange(clientNumber + 6, 8, 1, 4).setValues([[newRateType, newCurrency, ...bothAmounts]]);

    historicalRecord([name, newLifecycle, newRateType, newCurrency, ...bothAmounts], "Personnel", "rateHis");

    return "Client revenue was adjusted successfully.";

  } else {
    throw new Error("There are no listed Clients. Please insert a Client and try again.");
  }
} // COMPLETE


function changeRegEmpExpense() {
  const html = HtmlService.createTemplateFromFile("AdjustingRevenue");
  html.mode = "Regular";
  SpreadsheetApp.getUi().showModalDialog(html.evaluate().setHeight(350).setWidth(500), "Adjusting Employee Expense");
}
function changingRegEmpExpense(name, newRateType, newCurrency, newAmount) {
  const pCurrency = getPrimaryCurrency();
  const sCurrency = getSecondaryCurrency();

  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const dFile = databaseFile();
  
  const main = activeFile.getSheetByName("PERSONNEL DASHBOARD");
  const dataB = dFile.getSheetByName("PERSONNEL-SETTINGS");

  const preHisRecLifecycle = previousHistoricalRecord(name, "personnel", "regularHis", "latestLifecycle");
  if (!preHisRecLifecycle) {
    throw new Error("This Employee has no recorded data for being Regular. Please make sure to use change their employment before adjusting their regular rate details.");
  }
  Logger.log(preHisRecLifecycle);
  let newLifecycle = "";
  const previousLifecycleUpper = preHisRecLifecycle.toUpperCase().trim();
  if (previousLifecycleUpper === "ACTIVATED" || previousLifecycleUpper === "ADJUSTED" || previousLifecycleUpper === "REACTIVATED") {
    newLifecycle = "Adjusted";
  } else if (previousLifecycleUpper === "DELETED") {
    throw new Error("The regulars rate detail on thos Employee has already been deleted. No data can be adjusted.");
  }

  const personnels = getPersonnels().map(personnel => personnel[0]);
  let personnelRowIndex = -1;
  for (let i = 0; i < personnels.length; i++) {
    if (personnels[i].toUpperCase().trim() === name.toUpperCase().trim()) {
      personnelRowIndex = i + 1;
    }
  }

  const mainLastRow = main.getLastRow();
  let regularEmployees = [];
  try {
    regularEmployees = main.getRange(9, 14, mainLastRow - 8, 4).getValues().filter(row => row[0] !== "");
  } catch {
    regularEmployees = [];
  }

  let personnelRowINdexDashboard = -1;
  if (regularEmployees.length > 0) {

    let doExist = false;

    for (let i = 0; i < regularEmployees.length; i++) {

      const eachRow = regularEmployees[i];

      if (eachRow[0].toUpperCase() !== name.toUpperCase()) continue;

      eachRow[1] = newRateType;
      
      if (newCurrency.toUpperCase() === pCurrency.toUpperCase()) {
        eachRow[2] = newAmount;
        eachRow[3] = `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*P${i + 9}`;
      } else if (newCurrency.toUpperCase() === sCurrency.toUpperCase()) {
        eachRow[2] = `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*Q${i + 9}`;
        eachRow[3] = newAmount;
      }

      main.getRange(9, 14, mainLastRow - 8, 4).clearContent();
      main.getRange(9, 14, regularEmployees.length, 4).setValues(regularEmployees);
      doExist = true;

      personnelRowINdexDashboard = i + 1;
      SpreadsheetApp.flush();
      break;

    }

    const bothAmounts = main.getRange(personnelRowINdexDashboard + 8, 16, 1, 2).getValues().flat();

    dataB.getRange(personnelRowIndex + 6, 8, 1, 4).clearContent();
    dataB.getRange(personnelRowIndex + 6, 8, 1, 4).setValues([[newRateType, newCurrency, ...bothAmounts]]);

    historicalRecord([name, newLifecycle, newRateType, newCurrency, ...bothAmounts], "personnel", "regularHis");

    if (!doExist) {
      throw new Error("The Employee chosen doesn't exist on the Regular Employee List. PLease try again.");
    } else {
      return "Regular rate details have been adjusted successfully.";
    }

  } else {
    alert("Error:", "There are no listed Regular Employees. Please insert an Employee and try again.");
  }
} // COMPLETE