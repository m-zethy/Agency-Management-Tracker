function newRevisionExpense() {
  const html = HtmlService.createTemplateFromFile("RevisionDetails");
  html.mode = "newRevision";
  SpreadsheetApp.getUi().showModalDialog(html.evaluate().setHeight(350).setWidth(500), "New Revision Expense");
}
function newRevExpense(name, amount, currency) {

  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const dFile = databaseFile();

  const main = activeFile.getSheetByName("CLIENT DASHBOARD");
  const dataB = dFile.getSheetByName("CLIENT-SETTINGS");

  const lastRow = main.getLastRow();
  let revisions = [];
  let rowNumber = 0;
  try {
    revisions = main.getRange(9, 16, lastRow-8, 1).getValues().filter(String).flat();
    rowNumber = revisions.length+8;
  } catch {
    revisions = [];
    rowNumber = 8;
  }

  if (revisions.map(client => client.toUpperCase()).includes(name.toUpperCase())) {
    throw new Error("There is an existing revision expense for Client " + name + ". Use Adjust Revision Expense to adjust its details.");
  }

  const lastRowDataB = dataB.getLastRow();
  let clientNumber = -1;
  if (lastRowDataB >= 7) {
    const clientNamesUpper = getClients().map(row => row[0].toUpperCase().trim());
    for (let i = 0; i < clientNamesUpper.length; i++) {
      if (clientNamesUpper[i] === name.toUpperCase().trim()) {
        clientNumber = i + 1;
      }
    }
  } else {
    throw new Error("There are no existing clients on the database. PLease innsert one before introducing revision details.");
  }

  if (clientNumber === -1) {
    throw new Error("The chosen Client does not exists in the database. PLlease make sure it is alredy inserted before adding it's revition details.");
  }

  const previousLifecycle = previousHistoricalRecord(name, "Client", "revisionHis", "latestLifecycle");
  let newLifecycle = "";
  if (Array.isArray(previousLifecycle) && previousLifecycle.every(value => value === "")) {
    newLifecycle = "Activated";
  } else if (typeof previousLifecycle === "string" && previousLifecycle.toUpperCase().trim() === "DELETED") {
    newLifecycle = "Reactivated";
  } else {
    throw new Error("The chosen Client has contradicting records. Plet use the Reconcile function an dtry again.");
  }

  let inputValues = [];
  if (currency === "USD") {
    inputValues = [name, amount, `=GOOGLEFINANCE("CURRENCY:USDPHP")*Q${rowNumber+1}`];
  } else {
    inputValues = [name, `=GOOGLEFINANCE("CURRENCY:PHPUSD")*R${rowNumber+1}`, amount];
  }

  main.getRange(rowNumber+1, 16, 1, 3).setValues([inputValues]);
  SpreadsheetApp.flush();

  const toBeRecorded = main.getRange(rowNumber+1, 17, 1, 2).getValues().flat();

  dataB.getRange(clientNumber + 6, 15, 1, 3).clearContent();
  dataB.getRange(clientNumber + 6, 15, 1, 3).setValues([[currency, ...toBeRecorded]]);

  historicalRecord([name, newLifecycle, currency, ...toBeRecorded], "Client", "revisionHis");

  return "New Revision Expense was added successfully.";
} // COMPLETE - NEEDS PROPER HTML (UI) DIALOG
 

function adjustRevisionExpense() {
  const html = HtmlService.createTemplateFromFile("RevisionDetails");
  html.mode = "adjustingRevision";
  SpreadsheetApp.getUi().showModalDialog(html.evaluate().setHeight(350).setWidth(500), "Adjusting Revision Expense");
}
function adjustRevExpense(name, amount, currency) {

  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const dFile = databaseFile();

  const main = activeFile.getSheetByName("CLIENT DASHBOARD");
  const dataB = dFile.getSheetByName("CLIENT-SETTINGS");

  const lastRow = main.getLastRow();
  let revisions = [];
  try {
    revisions = main.getRange(9, 16, lastRow-8, 1).getValues().filter(String).flat();
  } catch {
    revisions = [];
  }

  if (revisions.length < 1) {
    throw new Error("There are no existing Revision Expense. Please insert at least one and try again.");
  }

  let clientNumber = -1;
  if (!(revisions.map(client => client.toUpperCase()).includes(name.toUpperCase()))) {
    throw new Error("Client " + name + " doesn't have an existing Revision Expense. Insert new one before adjusting and try again.");

  } else {
    for (let i = 0; i < revisions.length; i++) {
      if (revisions[i].toUpperCase() === name.toUpperCase()) {
        clientNumber = i + 1;
        break;
      }
    }
  }

  const preHisRecLifecycle = previousHistoricalRecord(name, "client", "revisionHis", "latestLifecycle");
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
  
  const lastRowDataB = dataB.getLastRow();
  let clientNumberDatabase = -1;
  if (lastRowDataB >= 7) {
    const clientNamesUpper = getClients().map(row => row[0].toUpperCase().trim());
    for (let i = 0; i < clientNamesUpper.length; i++) {
      if (clientNamesUpper[i] === name.toUpperCase().trim()) {
        clientNumberDatabase = i + 1;
      }
    }
  } else {
    throw new Error("There are no existing clients on the database. PLease innsert one before introducing revision details.");
  }

  let inputValues = [];  
  if (currency === "USD") {
    inputValues = [amount, `=GOOGLEFINANCE("CURRENCY:USDPHP")*Q${clientNumber+8}`];
  } else {
    inputValues = [`=GOOGLEFINANCE("CURRENCY:PHPUSD")*R${clientNumber+8}`, amount];
  }

  main.getRange(clientNumber+8, 17, 1, 2).clearContent();
  main.getRange(clientNumber+8, 17, 1, 2).setValues([inputValues]);

  SpreadsheetApp.flush();

  const toBeRecorded = main.getRange(clientNumber+8, 17, 1, 2).getValues().flat();

  dataB.getRange(clientNumberDatabase + 6, 16, 1, 2).clearContent();
  dataB.getRange(clientNumberDatabase + 6, 16, 1, 2).setValues([toBeRecorded]);

  historicalRecord([name, newLifecycle, currency, ...toBeRecorded], "Client", "revisionHis");

  return "Client " + name + " Revision Expense was adjusted successfully.";
} // COMPLETE - NEEDS PROPER HTML (UI) DIALOG


function deletingRevisionExpense() {
  const html = HtmlService.createTemplateFromFile("RevisionDetails");
  html.mode = "deletingRevision";
  SpreadsheetApp.getUi().showModalDialog(html.evaluate().setHeight(350).setWidth(500), "Deleting Revision Expense");
}
function deletingRevExpense(name) {

  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const dFile = databaseFile();

  const main = activeFile.getSheetByName("CLIENT DASHBOARD");
  const dataB = dFile.getSheetByName("CLIENT-SETTINGS");

  const lastRow = main.getLastRow();
  let revisions = [];
  try {
    revisions = main.getRange(9, 16, lastRow-8, 1).getValues().filter(String).flat();
  } catch {
    revisions = [];
  }

  if (revisions.length < 1) {
    throw new Error("There are no existing Revision Expense. Please insert at least one and try again.");
  }

  if (!(revisions.map(client => client.toUpperCase()).includes(name.toUpperCase()))) {
    throw new Error("Client " + name + " doesn't have an existing Revision Expense.");
  }

  let revisionBelowDataValues = [];
  let revisionBelowDataFormulas = [];

  let rowNumber = 8;
  for (let i = 0; i < revisions.length; i++) {
    if (revisions[i].toUpperCase() === name.toUpperCase()) {
      rowNumber = rowNumber+i;
    } else continue;

    try {
      revisionBelowDataValues = main.getRange(rowNumber+1, 16, lastRow-rowNumber, 3).getValues().filter(row => row[0] != "");
      revisionBelowDataFormulas = main.getRange(rowNumber+1, 16, lastRow-rowNumber, 3).getFormulas().filter(row => row[1] != "" || row[2] != "");
    } catch {
      revisionBelowDataValues = [];
      revisionBelowDataFormulas = [];
    }

    revisionBelowDataValues.splice(0, 1);
    revisionBelowDataFormulas.splice(0, 1);
    
    main.getRange(rowNumber+1, 16, lastRow-rowNumber, 3).clearContent();
    historicalRecord([name, "Deleted", "---", "---", "---"], "Client", "revisionHis");
    break;
  }

  if (revisionBelowDataValues.length < 1 || revisionBelowDataFormulas.length < 1) return;
  if (revisionBelowDataValues.length != revisionBelowDataFormulas.length) return;

  let inputData = [];
  for (let i = 0; i < revisionBelowDataValues.length; i++) {
    const rowValues = revisionBelowDataValues[i];
    const rowFormulas = revisionBelowDataFormulas[i];

    //Logger.log(rowValues);
    //Logger.log(rowFormulas);

    let newRow = [];
    if (rowFormulas[1] !== "") {
      newRow = [rowValues[0], `=GOOGLEFINANCE("CURRENCY:PHPUSD")*R${rowNumber+1+i}`, rowValues[2]];
    } else if (rowFormulas[2] !== "") {
      newRow = [rowValues[0], rowValues[1], `=GOOGLEFINANCE("CURRENCY:USDPHP")*Q${rowNumber+1+i}`];
    } else continue;

    inputData.push(newRow);
  }

  let clientNumber = -1;
  const clientNamesUpper = getClients().map(row => row[0].toUpperCase().trim());
  for (let i = 0; i < clientNamesUpper.length; i++) {
    if (clientNamesUpper[i] === name.toUpperCase().trim()) {
      clientNumber = i + 1;
      break;
    }
  }
  

  if (inputData.length > 0) {
    main.getRange(rowNumber+1, 16, inputData.length, 3).setValues(inputData);
  }

  if (clientNumber !== -1) {
    dataB.getRange(clientNumber + 6, 15, 1, 3).clearContent();
    dataB.getRange(clientNumber + 6, 15, 1, 3).setValues([["---", "---", "---"]]);
  }

  return "Client " + name + " Revision Expense was deleted successfully.";
} // COMPLETE - NEEDS PROPER HTML (UI) DIALOG