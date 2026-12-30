// IMPORTANT MESSAGE ========================================================================================================

/*
Finish the inputValuesIncomeManagement() function first before working on the other functions.
*/

// TAB CREATION ===================================================================================================================

function onOpen() {
  
  const main = SpreadsheetApp.getUi();

  const payroll = main.createMenu("Main Payroll")
    .addItem("Generate Main Payroll", "generateMainPayroll")
    .addItem("Duplicate Main Payroll", "duplicateMainPayroll")
    .addItem("Generate New Payroll", "generateNewPayroll");

  const revenue = main.createMenu("Client Revenue")
    .addItem("Generate Client Revenue", "generateClientRevenue")
    .addItem("Duplicate Client Revenue", "duplicateClientRevenue")
    .addItem("Generate New Revenue", "generateNewRevenue");

  const finMovement = main.createMenu("Financial Movement")
    .addItem("Record Revenue", "recordRevenue")
    .addItem("Record Expense", "recordExpense");

  main.createMenu("Financials")
    .addSubMenu(payroll)
    .addSubMenu(revenue)
    .addSubMenu(finMovement)
    .addItem("Testing Site", "testingSite")
    .addToUi();  

}

// TESTING SITE =====================================================================================================================

function testingSite() {

  //const sample = [[1,2,3]];
  //Logger.log(sample.length);

  //monthlyPayroll(2026, 8, "PHP", "generate");

  const rateTypeHistory = previousHistoricalRecord("all", "Client", "rateChange", "complete");
  const employeeEmploymentHistory = previousHistoricalRecord("all", "Client", "employmentChange", "complete");

  Logger.log(rateTypeHistory);
  Logger.log(employeeEmploymentHistory);

  alert("Error:", "Just an example.");

}


// MIAN FUNCTION - ON TAB ========================================================================================================

function generateMainPayroll() {
  buttonPayroll("generate");
} // INCOMPLETE - Currency Change


function duplicateMainPayroll() {

  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = activeFile.getSheetByName("MAIN PAYROLL");
  const numberOfRow = sheetName.getMaxRows();
  const numberOfColumn = sheetName.getMaxColumns();
  const template = activeFile.getSheetByName("[PAYROLL TEMPLATE]");

  if (template) {

    const newPayroll = template.copyTo(activeFile);
    newPayroll.showSheet();
    
    for (let i = 0; i < 100; i++) {

      const existingPayroll = activeFile.getSheetByName("DUPLICATE PAYROLL " + (i + 1));
      if (existingPayroll) continue;
      else {
        newPayroll.setName("DUPLICATE PAYROLL " + (i + 1));
        newPayroll.getRange(1, 1).setValue("DUPLICATE PAYROLL " + (i + 1));

        const existingData = sheetName.getRange(3, 1, numberOfRow - 2, numberOfColumn).getValues();
        templateAdjustment("DUPLICATE PAYROLL " + (i + 1), numberOfColumn - 3, numberOfRow - 7);
        newPayroll.getRange(3, 1, numberOfRow - 2, numberOfColumn).setValues(existingData);
        return;
      }

    }

  } else {

    alert("MASSIVE ERROR!", template + " sheet is missing from the Financial Management File. Please check the Financial Management File if the sheet exists but with a different name of the sheet.\n\nYou may also reset the Financial Management File to it's original settings.");
    return;

  }

} // INCOMPLETE - Currency Change


function generateNewPayroll() {
  buttonPayroll("new");
} // INCOMPLETE - Currency Change


function generateClientRevenue() {
  buttonRevenue("generate");
} // INCOMPLETE - Currency Change


function duplicateClientRevenue() {

  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = activeFile.getSheetByName("CLIENT REVENUE");
  const numberOfRow = sheetName.getMaxRows();
  const template = activeFile.getSheetByName("[REVENUE TEMPLATE]");

  if (template) {

    const newRevenue = template.copyTo(activeFile);
    newRevenue.showSheet();
    
    for (let i = 0; i < 100; i++) {

      const existingRevenue = activeFile.getSheetByName("DUPLICATE REVENUE " + (i + 1));
      if (existingRevenue) continue;
      else {
        newRevenue.setName("DUPLICATE REVENUE " + (i + 1));
        newRevenue.getRange(1, 1).setValue("DUPLICATE REVENUE " + (i + 1));

        const existingData = sheetName.getRange(3, 1, numberOfRow - 2, 6).getValues();
        templateAdjustment("DUPLICATE REVENUE " + (i + 1), [numberOfRow - 7, 0], "revenue");
        newRevenue.getRange(3, 1, numberOfRow - 2, 6).setValues(existingData);
        return;
      }

    }

  } else {

    alert("MASSIVE ERROR!", template + " sheet is missing from the Financial Management File. Please check the Financial Management File if the sheet exists but with a different name of the sheet.\n\nYou may also reset the Financial Management File to it's original settings.");
    return;

  }

} // INCOMPLETE - Currency Change


function generateNewRevenue() {
  buttonRevenue("new");
} // INCOMPLETE - Currency Change


// CATEGORY A - ADDITIONAL REVENUE AND/OR EXPENSE (OVERALL COMPLETE)
function recordRevenue() {
  recordRevAndExp("revenue");
}
function recordExpense() {
  recordRevAndExp("expense");
}
function recordRevAndExp(whichMode) {

  const html = HtmlService.createTemplateFromFile("RecordingFinancials");
  html.mode = whichMode;

  if (whichMode === "revenue") {
    SpreadsheetApp.getUi().showModalDialog(html.evaluate().setHeight(350).setWidth(500), "Recording Additional Revenue");
  } else if (whichMode === "expense") {
    SpreadsheetApp.getUi().showModalDialog(html.evaluate().setHeight(350).setWidth(500), "Recording Additional Expense");
  }

}
function recordingRevenue(date, currency, amount, description) {
  
  const pCurrency = getPrimaryCurrency();
  const sCurrency = getSecondaryCurrency();

  const dFile = databaseFile();
  const addtionalRevenueSheet_Database = dFile.getSheetByName("ADDITIONAL-REVENUE");

  if (!addtionalRevenueSheet_Database) {
    alert("MASSIVE ERROR!", addtionalRevenueSheet_Database + " sheet is missing from the Database File. Please check the Database File if the sheet exists but with a different name of the sheet.\n\nYou may also reset the Database File to it's original settings. But be warned that archived data will be deleted at once.");
    return;
  }

  const sheetLastRow = addtionalRevenueSheet_Database.getLastRow();

  let inputValue = [];
  if (currency.toUpperCase() === pCurrency) {
    inputValue = [new Date(date), currency, amount, `=GOOGLEFINANCE("CURRENCY:USDPHP")*C${sheetLastRow + 1}`, description];
  } else if (currency.toUpperCase() === sCurrency) {
    inputValue = [new Date(date), currency, `=GOOGLEFINANCE("CURRENCY:PHPUSD")*D${sheetLastRow + 1}`, amount, description];
  }

  allDataAdjustments_Database([inputValue], "ADDITIONAL-REVENUE");

  SpreadsheetApp.flush();

  if (sheetLastRow + 1 > 6) {
    const amounts = addtionalRevenueSheet_Database.getRange(sheetLastRow + 1, 3, 1, 2).getValues();
    addtionalRevenueSheet_Database.getRange(sheetLastRow + 1, 3, 1, 2).clearContent();
    addtionalRevenueSheet_Database.getRange(sheetLastRow + 1, 3, 1, 2).setValues(amounts);
  }

}
function recordingExpense(date, currency, amount, description) {

  const pCurrency = getPrimaryCurrency();
  const sCurrency = getSecondaryCurrency();

  const dFile = databaseFile();
  const addtionalRevenueSheet_Database = dFile.getSheetByName("ADDITIONAL-EXPENSE");

  if (!addtionalRevenueSheet_Database) {
    alert("MASSIVE ERROR!", addtionalRevenueSheet_Database + " sheet is missing from the Database File. Please check the Database File if the sheet exists but with a different name of the sheet.\n\nYou may also reset the Database File to it's original settings. But be warned that archived data will be deleted at once.");
    return;
  }

  const sheetLastRow = addtionalRevenueSheet_Database.getLastRow();

  let inputValue = [];
  if (currency.toUpperCase() === pCurrency) {
    inputValue = [new Date(date), currency, amount, `=GOOGLEFINANCE("CURRENCY:USDPHP")*C${sheetLastRow + 1}`, description];
  } else if (currency.toUpperCase() === sCurrency) {
    inputValue = [new Date(date), currency, `=GOOGLEFINANCE("CURRENCY:PHPUSD")*D${sheetLastRow + 1}`, amount, description];
  }

  allDataAdjustments_Database([inputValue], "ADDITIONAL-EXPENSE");

  SpreadsheetApp.flush();

  if (sheetLastRow + 1 > 6) {
    const amounts = addtionalRevenueSheet_Database.getRange(sheetLastRow + 1, 3, 1, 2).getValues();
    addtionalRevenueSheet_Database.getRange(sheetLastRow + 1, 3, 1, 2).clearContent();
    addtionalRevenueSheet_Database.getRange(sheetLastRow + 1, 3, 1, 2).setValues(amounts);
  }

}


// MAIN FUNCTION - ON BUTTON =======================================================================================================


// CATEGORY B - GENERATING EMPLOYEE PAYROLL AND OTHER RELATED FUCTIONS (OVERALL COMPLETE)
function buttonPayroll(whichMode) {

  const html = HtmlService.createTemplateFromFile("PayrollGenerator");
  html.mode = whichMode;
  SpreadsheetApp.getUi().showModalDialog(html.evaluate().setHeight(350).setWidth(500), "Payroll Settings");

}
function generatePayroll(compensationType, details, currency, mode) {

  switch(compensationType) {

    case "monthlyPayroll":
          const yearMonthly = details[0];
          const monthMonthly = details[1];
          const currencyMonthly = currency;
          monthlyPayroll(yearMonthly, monthMonthly, currencyMonthly, mode);
          break;

    case "biweeklyPayroll":
          const yearBiweekly = details[0];
          const monthBiweekly = details[1];
          const dayBiweekly = details[2];
          const currencyBiweekly = currency;
          biweeklyPayroll(yearBiweekly, monthBiweekly, dayBiweekly, currencyBiweekly, mode);
          break;

    case "customizedPayroll":
          const startDate = details[0];
          const endDate = details[1];
          const currencyCustomized = currency;
          customizedPayroll(startDate, endDate, currencyCustomized, mode);
          break;

    default:
          throw new Error();             

  }

}
function monthlyPayroll(year, month, currency, mode) { 
  
  const allClientData = getAllClientData(); 

  const filteredData = allClientData.filter(row => {
                                              const date = row[2];
                                              const taskYear = date.getFullYear();
                                              const taskMonth = date.getMonth();

                                              return taskYear === year && taskMonth+1 === month;
                                            });
                                       
  const clientsInvolved = [...new Set(filteredData.map(row => row[14]))].sort((a, b) => a.localeCompare(b)); 
  const employeesInvolved = [...new Set(filteredData.map(row => row[6]))].sort((a, b) => a.localeCompare(b)).map(employee => [employee]);

  let sheetName = "";
  if (mode === "generate") {
    sheetName = "MAIN PAYROLL";
  } else if (mode === "new") {

    const activeFile = SpreadsheetApp.getActiveSpreadsheet();
    const template = activeFile.getSheetByName("[PAYROLL TEMPLATE]");

    const newPayroll = template.copyTo(activeFile);
      newPayroll.showSheet();

    for (let i = 0; i < 100; i++) {
      
      const existingPayroll = activeFile.getSheetByName("NEW PAYROLL (MONTHLY) " + (i + 1));
      if (existingPayroll) continue;
      else {
        newPayroll.setName("NEW PAYROLL (MONTHLY) " + (i + 1));

        newPayroll.getRange(1, 1).setValue("NEW PAYROLL (MONTHLY)   -   YEAR: " + year + "   MONTH: " + monthConvertion(month));

        sheetName = "NEW PAYROLL (MONTHLY) " + (i + 1);
        break;
      }
    }
  } 

  templateAdjustment(sheetName, [employeesInvolved.length, clientsInvolved.length], "payroll");
  inputValuesAndFormulasPayroll(sheetName, filteredData, [employeesInvolved, clientsInvolved], currency);

}
function biweeklyPayroll(year, month, day, currency, mode) {

  const allClientData = getAllClientData();

  let range = [];
  if (day === 1) {
    range = [1, 15];
  } else if (day === 2) {
    range = [16, 31];
  } else {
    range = [1, 31];
  }

  const filteredData = allClientData.filter(row => {
                                              const date = row[2];
                                              const taskYear = date.getFullYear();
                                              const taskMonth = date.getMonth();
                                              const taskDay = date.getDate();

                                              return taskYear === year && taskMonth+1 === month && taskDay >= range[0] && taskDay <= range[1];
                                            });

  const clientsInvolved = [...new Set(filteredData.map(row => row[14]))].sort((a, b) => a.localeCompare(b)); 
  const employeesInvolved = [...new Set(filteredData.map(row => row[6]))].sort((a, b) => a.localeCompare(b)).map(employee => [employee]);

  let sheetName = "";
  if (mode === "generate") {
    sheetName = "MAIN PAYROLL";
  } else if (mode === "new") {
    
    let date = ""
    if (day === 1) {
      date = "15th";
    } else if (day === 2) {
      date = "30th";
    }

    const activeFile = SpreadsheetApp.getActiveSpreadsheet();
    const template = activeFile.getSheetByName("[PAYROLL TEMPLATE]");

    const newPayroll = template.copyTo(activeFile);
      newPayroll.showSheet();

    for (let i = 0; i < 100; i++) {
      
      const existingPayroll = activeFile.getSheetByName("NEW PAYROLL (BI-WEEKLY) " + (i + 1));
      if (existingPayroll) continue;
      else {
        newPayroll.setName("NEW PAYROLL (BI-WEEKLY) " + (i + 1));

        newPayroll.getRange(1, 1).setValue("NEW PAYROLL (BI-WEEKLY)   -   YEAR: " + year + "   MONTH: " + monthConvertion(month) + "   DATE: " + date);

        sheetName = "NEW PAYROLL (BI-WEEKLY) " + (i + 1);
        break;
      }
    }
  } 

  templateAdjustment(sheetName, [employeesInvolved.length, clientsInvolved.length], "payroll");
  inputValuesAndFormulasPayroll(sheetName, filteredData, [employeesInvolved, clientsInvolved], currency);                                   

}
function customizedPayroll(startDate, endDate, currency, mode) {

  const allClientData = getAllClientData();

  let startDay = 0;
  let endDay = 0;

  if (startDate !== "" && endDate !== "") {
    startDay = new Date(startDate).getTime();
    const endDayObject = new Date(endDate);
      endDayObject.setDate(endDayObject.getDate() + 1);
    endDay = endDayObject.getTime();
  } else {
    alert("Error:", "Please select a proper start or end date and try again.");
    return;
  }

  const filteredData = allClientData.filter(row => {
                                              const date = row[2].getTime();

                                              return startDay <= date && date < endDay;
                                            });

  const clientsInvolved = [...new Set(filteredData.map(row => row[14]))].sort((a, b) => a.localeCompare(b)); 
  const employeesInvolved = [...new Set(filteredData.map(row => row[6]))].sort((a, b) => a.localeCompare(b)).map(employee => [employee]);

  let sheetName = "";
  if (mode === "generate") {
    sheetName = "MAIN PAYROLL";
  } else if (mode === "new") {

    const activeFile = SpreadsheetApp.getActiveSpreadsheet();
    const template = activeFile.getSheetByName("[PAYROLL TEMPLATE]");

    const newPayroll = template.copyTo(activeFile);
      newPayroll.showSheet();

    for (let i = 0; i < 100; i++) {
      
      const existingPayroll = activeFile.getSheetByName("NEW PAYROLL (CUSTOMIZED) " + (i + 1));
      if (existingPayroll) continue;
      else {
        newPayroll.setName("NEW PAYROLL (CUSTOMIZED) " + (i + 1));

        newPayroll.getRange(1, 1).setValue("NEW PAYROLL (CUSTOMIZED)   -   START DATE: " + startDate + "   END DATE: " + endDate);

        sheetName = "NEW PAYROLL (CUSTOMIZED) " + (i + 1);
        break;
      }
    }
  } 

  templateAdjustment(sheetName, [employeesInvolved.length, clientsInvolved.length], "payroll");
  inputValuesAndFormulasPayroll(sheetName, filteredData, [employeesInvolved, clientsInvolved], currency);                                          

}


// CATEGORY B - GENERATING CLIENT REVENUE AND OTHER RELATED FUCTIONS (OVERALL COMPLETE)
function buttonRevenue(whichMode) {

  const html = HtmlService.createTemplateFromFile("RevenueGenerator");
  html.mode = whichMode;
  SpreadsheetApp.getUi().showModalDialog(html.evaluate().setHeight(350).setWidth(500), "Revenue Settings");

}
function generateRevenue(revenueType, details, currency, mode) {

  switch(revenueType) {

    case "monthlyRevenue":
          const yearMonthly = details[0];
          const monthMonthly = details[1];
          const currencyMonthly = currency;
          monthlyRevenue(yearMonthly, monthMonthly, currencyMonthly, mode);
          break;

    case "biweeklyRevenue":
          const yearBiweekly = details[0];
          const monthBiweekly = details[1];
          const dayBiweekly = details[2];
          const currencyBiweekly = currency;
          biweeklyRevenue(yearBiweekly, monthBiweekly, dayBiweekly, currencyBiweekly, mode);
          break;

    case "customizedRevenue":
          const startDate = details[0];
          const endDate = details[1];
          const currencyCustomized = currency;
          customizedRevenue(startDate, endDate, currencyCustomized, mode);
          break;

    default:
          throw new Error();              

  }

}
function monthlyRevenue(year, month, currency, mode) {

  const allClientData = getAllClientData(); 

  const filteredData = allClientData.filter(row => {
                                              const date = row[2];
                                              const taskYear = date.getFullYear();
                                              const taskMonth = date.getMonth();

                                              return taskYear === year && taskMonth+1 === month;
                                            });
                                       
  const clientsInvolved = [...new Set(filteredData.map(row => row[14]))].sort((a, b) => a.localeCompare(b)); 

  let sheetName = "";
  if (mode === "generate") {
    sheetName = "CLIENT REVENUE";
  } else if (mode === "new") {

    const activeFile = SpreadsheetApp.getActiveSpreadsheet();
    const template = activeFile.getSheetByName("[REVENUE TEMPLATE]");

    const newRevenue = template.copyTo(activeFile);
      newRevenue.showSheet();

    for (let i = 0; i < 100; i++) {
      
      const existingRevenue = activeFile.getSheetByName("NEW REVENUE (MONTHLY) " + (i + 1));
      if (existingRevenue) continue;
      else {
        newRevenue.setName("NEW REVENUE (MONTHLY) " + (i + 1));

        newRevenue.getRange(1, 1).setValue("NEW REVENUE (MONTHLY)   -   YEAR: " + year + "   MONTH: " + monthConvertion(month));

        sheetName = "NEW REVENUE (MONTHLY) " + (i + 1);
        break;
      }
    }
  }

  templateAdjustment(sheetName, [clientsInvolved.length, 0], "revenue");
  inputValuesAndFormulasRevenue(sheetName, filteredData, clientsInvolved, currency, "Monthly Revenue", ["", ""]);

}
function biweeklyRevenue(year, month, day, currency, mode) {

  const allClientData = getAllClientData();

  let range = [];
  if (day === 1) {
    range = [1, 15];
  } else if (day === 2) {
    range = [16, 31];
  } else {
    range = [1, 31];
  }

  const filteredData = allClientData.filter(row => {
                                              const date = row[2];
                                              const taskYear = date.getFullYear();
                                              const taskMonth = date.getMonth();
                                              const taskDay = date.getDate();

                                              return taskYear === year && taskMonth+1 === month && taskDay >= range[0] && taskDay <= range[1];
                                            });

  const clientsInvolved = [...new Set(filteredData.map(row => row[14]))].sort((a, b) => a.localeCompare(b));

  let sheetName = "";
  if (mode === "generate") {
    sheetName = "CLIENT REVENUE";
  } else if (mode === "new") {
    
    let date = ""
    if (day === 1) {
      date = "15th";
    } else if (day === 2) {
      date = "30th";
    }

    const activeFile = SpreadsheetApp.getActiveSpreadsheet();
    const template = activeFile.getSheetByName("[REVENUE TEMPLATE]");

    const newRevenue = template.copyTo(activeFile);
      newRevenue.showSheet();

    for (let i = 0; i < 100; i++) {
      
      const existingRevenue = activeFile.getSheetByName("NEW REVENUE (BI-WEEKLY) " + (i + 1));
      if (existingRevenue) continue;
      else {
        newRevenue.setName("NEW REVENUE (BI-WEEKLY) " + (i + 1));

        newRevenue.getRange(1, 1).setValue("NEW REVENUE (BI-WEEKLY)   -   YEAR: " + year + "   MONTH: " + monthConvertion(month) + "   DATE: " + date);

        sheetName = "NEW REVENUE (BI-WEEKLY) " + (i + 1);
        break;
      }
    }
  }

  templateAdjustment(sheetName, [clientsInvolved.length, 0], "revenue");
  inputValuesAndFormulasRevenue(sheetName, filteredData, clientsInvolved, currency, "Bi-Weekly Revenue", ["", ""]);

}
function customizedRevenue(startDate, endDate, currency, mode) {

  const allClientData = getAllClientData();

  let startDay = 0;
  let endDay = 0;

  if (startDate !== "" && endDate !== "") {
    startDay = new Date(startDate).getTime();
    const endDayObject = new Date(endDate);
      endDayObject.setDate(endDayObject.getDate() + 1);
    endDay = endDayObject.getTime();
  } else {
    alert("Error:", "Please select a proper start or end date and try again.");
    return;
  }

  const filteredData = allClientData.filter(row => {
                                              const date = row[2].getTime();

                                              return startDay <= date && date < endDay;
                                            });

  const clientsInvolved = [...new Set(filteredData.map(row => row[14]))].sort((a, b) => a.localeCompare(b)); 

  let sheetName = "";
  if (mode === "generate") {
    sheetName = "CLIENT REVENUE";
  } else if (mode === "new") {

    const activeFile = SpreadsheetApp.getActiveSpreadsheet();
    const template = activeFile.getSheetByName("[REVENUE TEMPLATE]");

    const newRevenue = template.copyTo(activeFile);
      newRevenue.showSheet();

    for (let i = 0; i < 100; i++) {
      
      const existingRevenue = activeFile.getSheetByName("NEW REVENUE (CUSTOMIZED) " + (i + 1));
      if (existingRevenue) continue;
      else {
        newRevenue.setName("NEW REVENUE (CUSTOMIZED) " + (i + 1));

        newRevenue.getRange(1, 1).setValue("NEW REVENUE (CUSTOMIZED)   -   START DATE: " + startDate + "   END DATE: " + endDate);

        sheetName = "NEW REVENUE (CUSTOMIZED) " + (i + 1);
        break;
      }
    }
  }

  templateAdjustment(sheetName, [clientsInvolved.length, 0], "revenue");
  inputValuesAndFormulasRevenue(sheetName, filteredData, clientsInvolved, currency, "Customized Revenue", [startDate, endDate]);

}


function additionalRevOrExp() {

  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = activeFile.getSheetByName("FINANCIAL MOVEMENT");
  const sheetLasRow = sheetName.getLastRow();
  let existingData = [];
  if (sheetLasRow > 6) {
    existingData = sheetName.getRange(6, 1, sheetLasRow, 6).getValues().filter(row => row[0] !== "");
  }

  if (existingData.length > 0) {

    const revenueInputs = existingData.filter(row => row[2] === "Revenue");
    const expenseInputs = existingData.filter(row => row[2] === "Expense");

    const pCurrency = getPrimaryCurrency();
    const sCurrency = getSecondaryCurrency();

    if (revenueInputs.length > 0) {

      let newRevenueInputs = [];
      const databaseSheet = databaseFile().getSheetByName("ADDITIONAL-REVENUE");
      const databaseSheetLastRow = databaseSheet.getLastRow();

      for (let i = 0; i < revenueInputs.length; i++) {

        const eachRow = revenueInputs[i];

        const date = eachRow[1];
        const currency = eachRow[3];
        const amount = eachRow[4];
        const description = eachRow[5];

        if (currency.toUpperCase() === pCurrency.toUpperCase()) {
          newRevenueInputs.push([date, currency, amount, `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*C${databaseSheetLastRow + 1 + i}`, description]);
        } else if (currency.toUpperCase() === sCurrency.toUpperCase()) {
          newRevenueInputs.push([date, currency, `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*D${databaseSheetLastRow + 1 + i}`, amount,description]);
        }

      }

      allDataAdjustments_Database(newRevenueInputs, "ADDITIONAL-REVENUE");
      const amounts = databaseSheet.getRange(databaseSheetLastRow + 1, 3, revenueInputs.length, 2).getValues();
      databaseSheet.getRange(databaseSheetLastRow + 1, 3, revenueInputs.length, 2).clearContent();
      databaseSheet.getRange(databaseSheetLastRow + 1, 3, revenueInputs.length, 2).setValues(amounts);

    }

    if (expenseInputs.length > 0) {

      let newExpenseInputs = [];
      const databaseSheet = databaseFile().getSheetByName("ADDITIONAL-EXPENSE");
      const databaseSheetLastRow = databaseSheet.getLastRow();

      for (let i = 0; i < expenseInputs.length; i++) {

        const eachRow = expenseInputs[i];

        const date = eachRow[1];
        const currency = eachRow[3];
        const amount = eachRow[4];
        const description = eachRow[5];

        if (currency.toUpperCase() === pCurrency.toUpperCase()) {
          newExpenseInputs.push([date, currency, amount, `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*C${databaseSheetLastRow + 1 + i}`, description]);
        } else if (currency.toUpperCase() === sCurrency.toUpperCase()) {
          newExpenseInputs.push([date, currency, `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*D${databaseSheetLastRow + 1 + i}`, amount,description]);
        }

      }

      allDataAdjustments_Database(newExpenseInputs, "ADDITIONAL-EXPENSE");
      const amounts = databaseSheet.getRange(databaseSheetLastRow + 1, 3, revenueInputs.length, 2).getValues();
      databaseSheet.getRange(databaseSheetLastRow + 1, 3, revenueInputs.length, 2).clearContent();
      databaseSheet.getRange(databaseSheetLastRow + 1, 3, revenueInputs.length, 2).setValues(amounts);

    }

    sheetName.getRange(6, 1, sheetLasRow, 6).clearContent();
    SpreadsheetApp.flush();
    alert("Update: ", "Additional revenue and/or expense has been successfully recorded.");

  } else {
    alert("Error: ", "There are no inputted data on the sheet. Please input at least one and try again.");
  }

}


function buttonNetIncome() {

  const html = HtmlService.createHtmlOutputFromFile("NetIncomeGenerator");
  SpreadsheetApp.getUi().showModalDialog(html, "Income Management Setting");

}
function generateNetIncome(incomeType, details, currency) {

  switch(incomeType) {

    case "monthlyNetIncome":
          const yearMonthly = details[0];
          const monthMonthly = details[1];
          const currencyMonthly = currency;
          monthlyNetIncome(yearMonthly, monthMonthly, currencyMonthly);
          break;

    case "biweeklyNetIncome":
          const yearBiweekly = details[0];
          const monthBiweekly = details[1];
          const dayBiweekly = details[2];
          const currencyBiweekly = currency;
          biweeklyNetIncome(yearBiweekly, monthBiweekly, dayBiweekly, currencyBiweekly);
          break;

    case "customizedNetIncome":
          const startDate = details[0];
          const endDate = details[1];
          const currencyCustomized = currency;
          customizedNetIncome(startDate, endDate, currencyCustomized);
          break;

    default:
          alert("Error:", "The chosen net income is unavailable or blank. Please try again.");
          return;              

  }

}
function monthlyNetIncome(year, month, currency) {

  const allClientData = getAllClientData();
  const dFile = databaseFile();
  
  let additionalRevAndExpAllData = [];

  const additionalRevenueSheet = dFile.getSheetByName("ADDITIONAL-REVENUE");
  const additionalRevenueSheetLastRow = additionalRevenueSheet.getLastRow();
  if (additionalRevenueSheetLastRow > 6) {
    const additionalRevenueAllData = additionalRevenueSheet.getRange(7, 1, additionalRevenueSheetLastRow - 6, 5).getValues();
    additionalRevenueAllData.forEach(row => {additionalRevAndExpAllData.push([row[0], row[4], row[3], ""]);});
  }

  const additionalExpenseSheet = dFile.getSheetByName("ADDITIONAL-EXPENSE");
  const additionalExpenseSheetLastRow = additionalExpenseSheet.getLastRow();
  if (additionalExpenseSheetLastRow > 6) {
    const additionalExpenseAllData = additionalExpenseSheet.getRange(7, 1, additionalExpenseSheetLastRow - 6, 5).getValues();
    additionalExpenseAllData.forEach(row => {additionalRevAndExpAllData.push([row[0], row[4], "", row[3]]);});
  }

  const filteredData = allClientData.filter(row => {
                                              const date = row[2];
                                              const taskYear = date.getFullYear();
                                              const taskMonth = date.getMonth();

                                              return taskYear === year && taskMonth+1 === month;
                                            });
                                       
  const clientsInvolved = [...new Set(filteredData.map(row => row[14]))].sort((a, b) => a.localeCompare(b));
  const employeesInvolved = [...new Set(filteredData.map(row => row[6]))].sort((a, b) => a.localeCompare(b));

  inputValuesIncomeManagement(clientsInvolved, employeesInvolved, filteredData, additionalRevAndExpAllData);

}
function biweeklyNetIncome(year, month, day, currency) {

  const allClientData = getAllClientData();

  let range = [];
  if (day === 1) {
    range = [1, 15];
  } else if (day === 2) {
    range = [16, 31];
  } else {
    range = [1, 31];
  }

  const filteredData = allClientData.filter(row => {
                                              const date = row[2];
                                              const taskYear = date.getFullYear();
                                              const taskMonth = date.getMonth();
                                              const taskDay = date.getDate();

                                              return taskYear === year && taskMonth+1 === month && taskDay >= range[0] && taskDay <= range[1];
                                            });

  const clientsInvolved = [...new Set(filteredData.map(row => row[14]))].sort((a, b) => a.localeCompare(b));

  let sheetName = "";
  if (mode === "generate") {
    sheetName = "CLIENT REVENUE";
  } else if (mode === "new") {
    
    let date = ""
    if (day === 1) {
      date = "15th";
    } else if (day === 2) {
      date = "30th";
    }

    const activeFile = SpreadsheetApp.getActiveSpreadsheet();
    const template = activeFile.getSheetByName("[REVENUE TEMPLATE]");

    const newRevenue = template.copyTo(activeFile);
      newRevenue.showSheet();

    for (let i = 0; i < 100; i++) {
      
      const existingRevenue = activeFile.getSheetByName("NEW REVENUE (BI-WEEKLY) " + (i + 1));
      if (existingRevenue) continue;
      else {
        newRevenue.setName("NEW REVENUE (BI-WEEKLY) " + (i + 1));

        newRevenue.getRange(1, 1).setValue("NEW REVENUE (BI-WEEKLY)   -   YEAR: " + year + "   MONTH: " + monthConvertion(month) + "   DATE: " + date);

        sheetName = "NEW REVENUE (BI-WEEKLY) " + (i + 1);
        break;
      }
    }
  }

  templateAdjustment(sheetName, [clientsInvolved.length, 0], "revenue");
  inputValuesAndFormulasRevenue(sheetName, filteredData, clientsInvolved, currency, "Bi-Weekly Revenue", ["", ""]);

}
function customizedNetIncome(startDate, endDate, currency) {

  const allClientData = getAllClientData();

  let startDay = 0;
  let endDay = 0;

  if (startDate !== "" && endDate !== "") {
    startDay = new Date(startDate).getTime();
    const endDayObject = new Date(endDate);
      endDayObject.setDate(endDayObject.getDate() + 1);
    endDay = endDayObject.getTime();
  } else {
    alert("Error:", "Please select a proper start or end date and try again.");
    return;
  }

  const filteredData = allClientData.filter(row => {
                                              const date = row[2].getTime();

                                              return startDay <= date && date < endDay;
                                            });

  const clientsInvolved = [...new Set(filteredData.map(row => row[14]))].sort((a, b) => a.localeCompare(b)); 

  let sheetName = "";
  if (mode === "generate") {
    sheetName = "CLIENT REVENUE";
  } else if (mode === "new") {

    const activeFile = SpreadsheetApp.getActiveSpreadsheet();
    const template = activeFile.getSheetByName("[REVENUE TEMPLATE]");

    const newRevenue = template.copyTo(activeFile);
      newRevenue.showSheet();

    for (let i = 0; i < 100; i++) {
      
      const existingRevenue = activeFile.getSheetByName("NEW REVENUE (CUSTOMIZED) " + (i + 1));
      if (existingRevenue) continue;
      else {
        newRevenue.setName("NEW REVENUE (CUSTOMIZED) " + (i + 1));

        newRevenue.getRange(1, 1).setValue("NEW REVENUE (CUSTOMIZED)   -   START DATE: " + startDate + "   END DATE: " + endDate);

        sheetName = "NEW REVENUE (CUSTOMIZED) " + (i + 1);
        break;
      }
    }
  }

  templateAdjustment(sheetName, [clientsInvolved.length, 0], "revenue");
  inputValuesAndFormulasRevenue(sheetName, filteredData, clientsInvolved, currency, "Customized Revenue", [startDate, endDate]);

}


// PRE-MADE MAIN FUNCTIONS =========================================================================================================

// Get all the amount data on active, archived, and deleted trackers.
// Can be used for all functions.
function getAllClientData() {

  const dFile = databaseFile();

  const allArchivedDataSheet_Database = dFile.getSheetByName("PRODUCTION-TASKS-ARCHIVED");
  const allArchivedDataSheetLastRow_Database = allArchivedDataSheet_Database.getLastRow();
  let allClientArchivedData_Database = [];
  if (allArchivedDataSheetLastRow_Database > 6) {
    allClientArchivedData_Database = allArchivedDataSheet_Database.getRange(7, 1, allArchivedDataSheetLastRow_Database-6, 15).getValues().filter(row => row[0] != "");
  } else {
    allClientArchivedData_Database = [];
  }

  const allDeletedDataSheet_Database = dFile.getSheetByName("PRODUCTION-TASKS-DELETED");
  const allDeletedDataSheetLastRow_Database = allDeletedDataSheet_Database.getLastRow();
  let allClientDeletedData_Database = [];
  if (allDeletedDataSheetLastRow_Database > 6) {
    allClientDeletedData_Database = allDeletedDataSheet_Database.getRange(7, 1, allDeletedDataSheetLastRow_Database-6, 15).getValues().filter(row => row[0] != "");
  } else {
    allClientDeletedData_Database = [];
  }
  
  const clients = getClients().map(row => row[0]);
  const pFile = productionFile();

  let allData = [];

  for (let i = 0; i < clients.length; i++) {

    const clientsheet = pFile.getSheetByName(clients[i].toUpperCase());
    if (clientsheet) {
      const lastClientRow = clientsheet.getLastRow();
      if (lastClientRow < 6) continue;

      const clientData1 = clientsheet.getRange(6,1,lastClientRow-5,14).getValues().filter(row => row[0] !== "" && row[2] !== "" && row[7] !== "");
      const clientData2 = clientData1.map(row => [...row,clientsheet.getName()]);

      allData.push(...clientData2);
    }

    const filteredClientArchivedData_Database = allClientArchivedData_Database.filter(row => row[14] === clients[i].toUpperCase());
    if (filteredClientArchivedData_Database.length > 0) {
      allData.push(...filteredClientArchivedData_Database);
    }     

    const filteredClientDeletedData_Database = allClientDeletedData_Database.filter(row => row[14] === clients[i].toUpperCase());
    if (filteredClientDeletedData_Database.length > 0) {
      allData.push(...filteredClientDeletedData_Database);
    } 

  }

  if (allData.length > 0) {
    //Logger.log(allData);
    return allData;
  } else {
    return [];
  }

}

// Convert the number of column to it's complementary letter in google sheet.
// Can be used for all functions.
function columnToLetter(column) {
  let letter = "";

  while (column > 0) {
    column--;

    letter =
      String.fromCharCode(65 + (column % 26)) + letter;

    column = Math.floor(column / 26);
  }

  return letter;
}

// Record additional revenue and/or expense on the database.
// Only used by functions on CATEGORY A.
function allDataAdjustments_Database(details, sheetName) {

  const sheet = databaseFile().getSheetByName(sheetName);

  const minimumRow = 46;
  const titleRows = 6;
  const blankRows = 1;
  const allColumn = sheet.getMaxColumns();
  const detailsLength = details.length;

  const currentDataRows = sheet.getLastRow() - titleRows;
  const currentTotalRows = sheet.getMaxRows();
  
  const requiredDataRows = currentDataRows + detailsLength;
  const requiredTotalRows = Math.max(minimumRow, titleRows + requiredDataRows + blankRows);

  if (requiredTotalRows > currentTotalRows) {
    sheet.insertRowsAfter(currentTotalRows, requiredTotalRows - currentTotalRows);
  } else if (requiredTotalRows < currentTotalRows) {
    sheet.deleteRows(requiredTotalRows + 1, currentTotalRows - requiredTotalRows);
  }

  if (detailsLength > 0) {
    const startRowInput = titleRows + currentDataRows + 1;
    sheet.getRange(startRowInput, 1, detailsLength, allColumn).setValues(details);
  }

}

// Adjusting the template of Client Revenue and Employee Expense.
// Only used by functions on CATEGORY B.
function templateAdjustment(sheetName, row_column, payroll_revenue) {

  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const payrollSheet = activeFile.getSheetByName(sheetName);

  const rowSpace = payrollSheet.getMaxRows() - 7;
  const columnSpace = payrollSheet.getMaxColumns() - 3;

  const rowDetails = row_column[0];
  const columnDetails = row_column[1];

  if (payroll_revenue === "payroll") {

    if (columnDetails > 5) {
      if (columnDetails !== columnSpace) {
        if (columnDetails > columnSpace) {
          payrollSheet.insertColumnsAfter(2, columnDetails - columnSpace);
        } else if (columnDetails < columnSpace) {
          payrollSheet.deleteColumns(3, columnSpace - columnDetails);
        }
      }
    } else {
      if (columnSpace !== 5) {
        if (columnSpace > 5) {
          payrollSheet.deleteColumns(3, columnSpace - 5);
        } else if (columnSpace < 5) {
          payrollSheet.insertColumnsAfter(2, 5 - columnSpace);
        }
      }
    }

    if (rowDetails > 5) {
      if (rowDetails !== rowSpace) {
        if (rowDetails > rowSpace) {
          payrollSheet.insertRowsAfter(7, rowDetails - rowSpace);
        } else if (rowDetails < rowSpace) {
          payrollSheet.deleteRows(8, rowSpace - rowDetails);
        }
      }
    } else {
      if (rowSpace !== 5) {
        if (rowSpace > 5) {
          payrollSheet.deleteRows(8, rowSpace - 5);
        } else if (rowSpace < 5) {
          payrollSheet.insertRowsAfter(7, 5 - rowSpace);
        }
      }
    }

    if (columnDetails > 5) {
      if (rowDetails > 5) {
        payrollSheet.getRange(5, 2, 2, columnDetails).clearContent();
        payrollSheet.getRange(7, 1, rowDetails, columnDetails + 1).clearContent();
        payrollSheet.getRange(5, columnDetails + 2, rowDetails + 2, 1).clearContent();
      } else {
        payrollSheet.getRange(5, 2, 2, columnDetails).clearContent();
        payrollSheet.getRange(7, 1, 5, columnDetails + 1).clearContent();
        payrollSheet.getRange(5, columnDetails + 2, 7, 1).clearContent();
      }
    } else {
      if (rowDetails > 5) {
        payrollSheet.getRange(5, 2, 2, 5).clearContent();
        payrollSheet.getRange(7, 1, rowDetails, 6).clearContent();
        payrollSheet.getRange(5, 7, rowDetails + 2, 1).clearContent();
      } else {
        payrollSheet.getRange(5, 2, 2, 5).clearContent();
        payrollSheet.getRange(7, 1, 5, 6).clearContent();
        payrollSheet.getRange(5, 7, 7, 1).clearContent();
      }
    }

  } else if (payroll_revenue === "revenue") {

    if (rowDetails > 5) {
      if (rowDetails !== rowSpace) {
        if (rowDetails > rowSpace) {
          payrollSheet.insertRowsAfter(7, rowDetails - rowSpace);
        } else if (rowDetails < rowSpace) {
          payrollSheet.deleteRows(8, rowSpace - rowDetails);
        }
      }
    } else {
      if (rowSpace !== 5) {
        if (rowSpace > 5) {
          payrollSheet.deleteRows(8, rowSpace - 5);
        } else if (rowSpace < 5) {
          payrollSheet.insertRowsAfter(7, 5 - rowSpace);
        }
      }
    }

    if (rowDetails > 5) {
      payrollSheet.getRange(7, 1, rowDetails, 5).clearContent();
    } else {
      payrollSheet.getRange(7, 1, 5, 5).clearContent();
    }
    payrollSheet.getRange(3, 6).clearContent();

  }

}

// Inputting values on main sheets and templates of Employee Expense.
// Only used by functions on CATEGORY B.
function inputValuesAndFormulasPayroll(sheetName, filteredData, row_column, currency) {

  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const payrollSheet = activeFile.getSheetByName(sheetName);

  const rowDetails = row_column[0];
  const columnDetails = row_column[1];

  // READY INPUT | AMOUNTS ----------------------------------------------------------------- //

    let groupedData = {};

    filteredData.forEach(row => {

      const employee = row[6];
      const client = row[14];
      const amount = row[12];

      if (!groupedData[employee]) {
        groupedData[employee] = {};
      }

      if (!groupedData[employee][client]) {
        groupedData[employee][client] = 0;
      }

      groupedData[employee][client] += amount;

    });

    let inputAmounts = [];

    if(columnDetails.length > 0 && rowDetails.length > 0) {
      for (let i = 0; i < rowDetails.length; i++) {

        let preInputAmounts = [];
        const employee = rowDetails[i];

        for (let j = 0; j < columnDetails.length; j++) {

          let amount = "";
          const client = columnDetails[j];

          if (groupedData[employee]) {
            if (groupedData[employee][client] !== undefined) {
              amount = groupedData[employee][client];
            }
          }

          preInputAmounts.push(amount);

        }

        inputAmounts.push(preInputAmounts);

      }
    }

    // READY INPUT | FORMULAS -------------------------------------------------------- //

    let lettersInvolved = [];
    let clientFormulas = [];
    let employeeFormulas = [];
    let overallTotal = "";

    if (columnDetails.length > 0) {
      for (let i = 0; i < columnDetails.length; i++) {

        const letterCode = i + 2;
        const letter = columnToLetter(letterCode);

        const numberOfRows = rowDetails.length + 6;

        const clientFormula = `=IF(SUM(${letter}7:${letter}${numberOfRows})=0,"",SUM(${letter}7:${letter}${numberOfRows}))`;

        lettersInvolved.push(letter);  
        clientFormulas.push(clientFormula);

      }   
    } 

    if (rowDetails.length > 0) {

      const startLetter = lettersInvolved[0]; 
      const endLetter = lettersInvolved[lettersInvolved.length - 1]; 

      for (let i = 0; i < rowDetails.length; i++) {

        const employeeFormula = `=IF(SUM(${startLetter}${i+7}:${endLetter}${i+7})=0, "", SUM(${startLetter}${i+7}:${endLetter}${i+7}))`;
        employeeFormulas.push([employeeFormula]);

      }

    }

    // INPUTTING VALUES AND FORMULAS ------------------------------------------------------------ //

    if (columnDetails.length > 0) {
      payrollSheet.getRange(5, 2, 1, columnDetails.length).setValues([columnDetails]);
      payrollSheet.getRange(6, 2, 1, clientFormulas.length).setValues([clientFormulas]);
    }

    if (rowDetails.length > 0) {
      payrollSheet.getRange(7, 1, rowDetails.length, 1).setValues(rowDetails.map(employee => [employee]));
    }

    if (columnDetails.length > 0 && rowDetails.length > 0) {
      payrollSheet.getRange(7, 2, rowDetails.length, columnDetails.length).setValues(inputAmounts);
    }
  
    if (columnDetails.length > 5) {
      const whichLetter = columnToLetter(columnDetails.length + 2);
      if (rowDetails.length > 5) {
        overallTotal = `=IF(SUM(${whichLetter}7:${whichLetter}${rowDetails.length + 6})=0, "", SUM(${whichLetter}7:${whichLetter}${rowDetails.length + 6}))`;
        payrollSheet.getRange(5, columnDetails.length + 2).setValue(overallTotal);
      } else {
        overallTotal = `=IF(SUM(${whichLetter}7:${whichLetter}11)=0, "", SUM(${whichLetter}7:${whichLetter}11))`;
        payrollSheet.getRange(5, columnDetails.length + 2).setValue(overallTotal);
      }

      if (rowDetails.length > 0) {
        payrollSheet.getRange(7, columnDetails.length + 2, employeeFormulas.length, 1).setValues(employeeFormulas);
      }
    } else {
      if (rowDetails.length > 5) {
        overallTotal = `=IF(SUM(G7:G${rowDetails.length + 6})=0, "", SUM(G7:G${rowDetails.length + 6}))`;
        payrollSheet.getRange(5, 7).setValue(overallTotal);
      } else {
        overallTotal = `=IF(SUM(G7:G11)=0, "", SUM(G7:G11))`;
        payrollSheet.getRange(5, 7).setValue(overallTotal);
      }

      if (rowDetails.length > 0) {
        payrollSheet.getRange(7, 7, employeeFormulas.length, 1).setValues(employeeFormulas);
      }
    }

}

// Inputting values on main sheets and templates of Client Revenue.
// Only used by functions on CATEGORY B.
function inputValuesAndFormulasRevenue(sheetName, filteredData, row, currency, revenueType, dateDetails) {

  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const revenueSheet = activeFile.getSheetByName(sheetName);

  const rateTypeHistory = previousHistoricalRecord("all", "Client", "rateChange", "complete");
  const clientDetails = row;

  // READY INPUT - COLUMNS ------------------------------------------------------------------------- //
  
  let groupedData = {};

  filteredData.forEach(row => {

    const client = row[14];
    const date = row[2];

    let rateTypeRow = [];
    if (rateTypeHistory.length > 0) {
      const rateTypeDivision = rateTypeHistory.filter(row => row[0].toUpperCase() === client.toUpperCase());
      if (rateTypeDivision.length > 0) {
        const rateTypeFilter = rateTypeDivision.filter(row => row[5] <= date);
        if (rateTypeFilter.length > 0) {
          rateTypeRow = rateTypeFilter.reduce((latestRow, currentRow) => currentRow[5] >= latestRow[5] ? currentRow : latestRow);
        }
      }
    }

    const historicAmount = rateTypeRow[4];
    const rateType = rateTypeRow[1];
    const amount = row[11];
    const estimatedAmount = row[11];

    if (!groupedData[client]) {
      groupedData[client] = {};
    }

    if (!groupedData[client]["processedDate"]) {
      groupedData[client]["processedDate"] = [];
    }

    if (rateType !== null) {
      const hasRate = "hasRate";

      if (!groupedData[client][hasRate]) {
        groupedData[client][hasRate] = [];
        groupedData[client][hasRate].push(rateType);
      } else {
        if (!(groupedData[client][hasRate].includes(rateType))) {
          groupedData[client][hasRate].push(rateType);
        }
      }
    }

    if (amount !== null) {
      const hasAmount = "hasAmount"; 

      if (!groupedData[client][hasAmount]) {
        groupedData[client][hasAmount] = 0;
        if (typeof amount === "number" && !isNaN(amount)) {
          groupedData[client][hasAmount] += amount;
        }
      } else {
        if (typeof amount === "number" && !isNaN(amount)) {
          groupedData[client][hasAmount] += amount;
        }
      }
    }

    if (estimatedAmount !== null) {
      const hasEstimatedAmount = "hasEstimatedAmount"; 

      let startDate = 0; 
      let endDate = 0;
      if (revenueType === "Customized Revenue") {
        startDate = new Date(dateDetails[0]).getTime();
        const endDayObject = new Date(dateDetails[1]);
          endDayObject.setDate(endDayObject.getDate() + 1);
        endDate = endDayObject.getTime();
      }

      if (!groupedData[client][hasEstimatedAmount]) {
        groupedData[client][hasEstimatedAmount] = 0;
      }
      if (!(typeof estimatedAmount === "number" && !isNaN(estimatedAmount))) {
        if (rateType === "Monthly Rate") {
          if (groupedData[client][hasEstimatedAmount] === 0) {
            if (revenueType === "Monthly Revenue") {
              groupedData[client][hasEstimatedAmount] = historicAmount;
            } else if (revenueType === "Bi-Weekly Revenue") {
              groupedData[client][hasEstimatedAmount] = historicAmount / 2;
            } else if (revenueType === "Customized Revenue") {
              groupedData[client][hasEstimatedAmount] += (historicAmount / 30) * ((endDate - startDate) / (1000 * 60 * 60 * 24) + 1);
            }
          }
        } else if (rateType === "Daily Rate" || rateType === "Hourly Rate") {
          let currentDate = row[1].getTime();
          if (!(groupedData[client]["processedDate"].includes(currentDate))) {
            groupedData[client][hasEstimatedAmount] += historicAmount;
            groupedData[client]["processedDate"].push(currentDate);
          }
        }
      }

    }

  });

  let toInput = [];

  if (clientDetails.length > 0) {

    for (let i = 0; i < clientDetails.length; i++) {

      let preToInput = [];  

      preToInput.push(clientDetails[i]);
      const eachClientInput = [];
      const client = clientDetails[i];

      if (groupedData[client]) {
        if (groupedData[client]["hasRate"] !== undefined) {
          if (groupedData[client]["hasRate"].length > 1) {
            let rateTypesInput = "";
            for (let j = 0; j < groupedData[client]["hasRate"].length; j++) {
              if (j === groupedData[client]["hasRate"].length - 1) {
                rateTypesInput = rateTypesInput + groupedData[client]["hasRate"][j];
              } else {
                rateTypesInput = rateTypesInput + groupedData[client]["hasRate"][j] + " & ";
              }
            }
            eachClientInput.push(rateTypesInput);
          } else if (groupedData[client]["hasRate"].length === 1) {
            eachClientInput.push(...groupedData[client]["hasRate"]);
          } else {
            eachClientInput.push("");
          }
        } else {
          eachClientInput.push("");
        }

        if (groupedData[client]["hasAmount"] !== undefined) {
          eachClientInput.push(groupedData[client]["hasAmount"]);
        } else {
          eachClientInput.push("");
        }

        if (groupedData[client]["hasEstimatedAmount"] !== undefined) {
          eachClientInput.push(groupedData[client]["hasEstimatedAmount"]);
        } else {
          eachClientInput.push("");
        }
      }

      preToInput.push(...eachClientInput, `=IF(SUM(C${i+7}:D${i+7})=0, "", SUM(C${i+7}:D${i+7}))`);
      toInput.push(preToInput);
        
    }

  }

  // INPUTTING COLUMNS ------------------------------------------------------------------------------- //

  if (clientDetails.length > 0) {
    revenueSheet.getRange(7, 1, clientDetails.length, 5).setValues(toInput);
    revenueSheet.getRange(3, 6).setValue(`=IF(SUM(E7:E${clientDetails.length + 6})=0, "", SUM(E7:E${clientDetails.length + 6}))`);
  }

}

// Pulling historcial record on the database involving status, employment type, and rate type.
// Can be used for all functions.
function previousHistoricalRecord(name, client_employee, type, range) {

  // NOTE FOR THE PARAMETERS ================================================================ //
  // > name: the name of the client or employee or all
  // > client_employee: use "Client" or "Employee"
  // > type: use "statusChange" or "rateChange" or "employmentChange" or "revisionChange"
  // > range: use "complete" or "latestRow" or "latestStatus"
  // ======================================================================================== //

  const dFile = databaseFile();

  let sheetName_Database = "";
  let columnNumber = 0;
  let numberOfColumn = 0;
  switch (type) {

    case "statusChange":
          sheetName_Database = "STATUS-CHANGES";
          numberOfColumn = 3;
          if (client_employee === "Client") {
            columnNumber = 1;
          } else if (client_employee === "Employee") {
            columnNumber = 4;
          }
          break;
          
    case "rateChange":
          sheetName_Database = "RATE-CHANGES";
          numberOfColumn = 6;
          if (client_employee === "Client") {
            columnNumber = 1;
          } else if (client_employee === "Employee") {
            columnNumber = 6;
          }
          break;

    case "employmentChange":
          sheetName_Database = "EMPLOYMENT-CHANGES";
          columnNumber = 1;
          numberOfColumn = 3;
          break;

    case "revisionChange":
          sheetName_Database = "REVISION-CHANGES";
          columnNumber = 1;
          numberOfColumn = 6;
          break;      

    default:
          alert("Error:", "Historical changes wasn't recorded successfully. Please try again.");
          return;    

  }

  const whichSheet_Database = dFile.getSheetByName(sheetName_Database);

  if (!whichSheet_Database) {
    alert("MASSIVE ERROR!", sheetName_Database + " sheet is missing from the Database File. Please check the Database File if the sheet exists but with a different name of the sheet.\n\nYou may also reset the Database File to it's original settings. But be warned that archived data will be deleted at once.");
    //Logger.log("Error: The databasesheet is missing.")
    return;
  }

  const whichSheetLastRow_Database = whichSheet_Database.getLastRow();
  let historicalData = [];
  try {
    historicalData = whichSheet_Database.getRange(7, columnNumber, whichSheetLastRow_Database-6, numberOfColumn).getValues();
  } catch {
    historicalData = []
  } 
  
  if (historicalData.length < 1) {
    //Logger.log("Error: The database is empty.");
    return [];
  } else {

    if (name === "all") { //Logger.log(historicalData);

      return historicalData;

    } else {

      const filteredData = historicalData.filter(row => row[0].toUpperCase() === name.toUpperCase() && row[1] != ""); //Logger.log(filteredData);
      if (filteredData.length < 1) {
        //Logger.log("Error: No filtered Data found.");
        return [];
      }

      switch (range) {

        case "complete":
              //Logger.log(filteredData);
              return filteredData;

        case "latestRow":
              const latestRow = filteredData.reduce((latestRow, currentRow) => currentRow[numberOfColumn-1] >= latestRow[numberOfColumn-1] ? currentRow : latestRow);
              //Logger.log(latestRow);
              return latestRow;

        case "latestStatus":
              const latestStatus = filteredData.reduce((latestRow, currentRow) => currentRow[numberOfColumn-1] >= latestRow[numberOfColumn-1] ? currentRow : latestRow);
              //Logger.log(latestStatus[1]);
              return latestStatus[1];

        default:
              //Logger.log("Error: Historical changes wasn't recorded successfully. Please try again.");  
              alert("Error:", "Historical changes wasn't recorded successfully. Please try again.");
              return;

      }

    }

  }

}

// Inputting values on the Income Management Sheet for every generation.
function inputValuesIncomeManagement(clientList, employeeList, filteredData, additionalRevAndExpAllData) {

  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = activeFile.getSheetByName("INCOME MANAGEMENT");
  const sheetLasRow = sheetName.getLastRow();

  // READY INPUT - VALUES ---------------------------------------------------------------------------- //

  let groupedDataRevenue = {};
  let groupedDataExpense = {};

  const rateTypeHistory = previousHistoricalRecord("all", "Client", "rateChange", "complete");
  const employeeEmploymentHistory = previousHistoricalRecord("all", "Client", "employmentChange", "complete");

  if (filteredData.length > 0) {

    filteredData.forEach(row => {

      const client = row[14];
      const employee = row[6];
      const date = row[2];

      // Getting the previous latest rate type for each client.
      let rateTypeRow = [];
      if (rateTypeHistory.length > 0) {
        const rateTypeDivision = rateTypeHistory.filter(row => row[0].toUpperCase() === client.toUpperCase());
        if (rateTypeDivision.length > 0) {
          const rateTypeFilter = rateTypeDivision.filter(row => row[5] <= date);
          if (rateTypeFilter.length > 0) {
            rateTypeRow = rateTypeFilter.reduce((latestRow, currentRow) => currentRow[5] >= latestRow[5] ? currentRow : latestRow);
          }
        }
      }

      // Getting the previous latest employment status for each employee.
      let employeeEmploymentRow = [];
      if (employeeEmploymentHistory.length > 0) {
        const employeeEmploymentDivision = employeeEmploymentHistory.filter(row => row[0].toUpperCase() === employee.toUpperCase());
        if (employeeEmploymentDivision.length > 0) {
          const employeeEmploymentFilter = employeeEmploymentDivision.filter(row => row[2] <= date);
          if (employeeEmploymentFilter.length > 0) {
            employeeEmploymentRow = employeeEmploymentFilter.reduce((latestRow, currentRow) => currentRow[2] >= latestRow[2] ? currentRow : latestRow);
          }
        }
      }

      const historicAmount = rateTypeRow[4];
      const rateType = rateTypeRow[1];
      const amount = row[11];
      const estimatedAmount = row[11];

      if (!groupedDataRevenue[client]) {
        groupedDataRevenue[client] = {};
      }

      if (!groupedDataRevenue[client]["processedDate"]) {
        groupedDataRevenue[client]["processedDate"] = [];
      }

      if (rateType !== null) {
        const hasRate = "hasRate";

        if (!groupedDataRevenue[client][hasRate]) {
          groupedDataRevenue[client][hasRate] = [];
          groupedDataRevenue[client][hasRate].push(rateType);
        } else {
          if (!(groupedDataRevenue[client][hasRate].includes(rateType))) {
            groupedDataRevenue[client][hasRate].push(rateType);
          }
        }
      }

      if (amount !== null) {
        const hasAmount = "hasAmount"; 

        if (!groupedDataRevenue[client][hasAmount]) {
          groupedDataRevenue[client][hasAmount] = 0;
          if (typeof amount === "number" && !isNaN(amount)) {
            groupedDataRevenue[client][hasAmount] += amount;
          }
        } else {
          if (typeof amount === "number" && !isNaN(amount)) {
            groupedDataRevenue[client][hasAmount] += amount;
          }
        }
      }

      if (estimatedAmount !== null) {
        const hasEstimatedAmount = "hasEstimatedAmount"; 

        let startDate = 0; 
        let endDate = 0;
        if (revenueType === "Customized Revenue") {
          startDate = new Date(dateDetails[0]).getTime();
          const endDayObject = new Date(dateDetails[1]);
            endDayObject.setDate(endDayObject.getDate() + 1);
          endDate = endDayObject.getTime();
        }

        if (!groupedDataRevenue[client][hasEstimatedAmount]) {
          groupedDataRevenue[client][hasEstimatedAmount] = 0;
        }
        if (!(typeof estimatedAmount === "number" && !isNaN(estimatedAmount))) {
          if (rateType === "Monthly Rate") {
            if (groupedDataRevenue[client][hasEstimatedAmount] === 0) {
              if (revenueType === "Monthly Revenue") {
                groupedDataRevenue[client][hasEstimatedAmount] = historicAmount;
              } else if (revenueType === "Bi-Weekly Revenue") {
                groupedDataRevenue[client][hasEstimatedAmount] = historicAmount / 2;
              } else if (revenueType === "Customized Revenue") {
                groupedDataRevenue[client][hasEstimatedAmount] += (historicAmount / 30) * ((endDate - startDate) / (1000 * 60 * 60 * 24) + 1);
              }
            }
          } else if (rateType === "Daily Rate" || rateType === "Hourly Rate") {
            let currentDate = row[1].getTime();
            if (!(groupedDataRevenue[client]["processedDate"].includes(currentDate))) {
              groupedDataRevenue[client][hasEstimatedAmount] += historicAmount;
              groupedDataRevenue[client]["processedDate"].push(currentDate);
            }
          }
        }

      }

    });

  } 

  /*
  if (sheetLasRow > 8) {
    sheetName.getRange(9, 2, sheetLasRow - 8, 12).clearContent();
  }

  if (clientRevenue.length > 0) {
    sheetName.getRange(9, 2, clientRevenue.length, 3).setValues(clientRevenue);
  }

  if (employeeExpense.length > 0) {
    sheetName.getRange(9, 6, employeeExpense.length, 3).setValues(employeeExpense);
  }

  if (otherRevAndExp.length > 0) {
    sheetName.getRange(9, 10, otherRevAndExp.length, 4).setValues(otherRevAndExp);
  }
  */

} // INCOMPLETE 


// UNIVERSAL FUNCTIONS AND VARIABLES ================================================================================================

// Getting client list from the Master Dashboard File.
function getClients() {
  const refLinkProdMan = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F5").getValue().split("/");
  const refIDProdMan = refLinkProdMan[5];
  
  const file = SpreadsheetApp.openById(refIDProdMan);
  const main = file.getSheetByName("MAIN DASHBOARD");
  const lastRow = main.getLastRow();
  try {
    return main.getRange(9, 6, lastRow-8, 1).getValues().flat().filter(String);
  } catch {
    return [];
  }
}

// Getting employee list from the Master Dashboard File.
function getEmployees() {
  const refLinkProdMan = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F5").getValue().split("/");
  const refIDProdMan = refLinkProdMan[5];
  
  const file = SpreadsheetApp.openById(refIDProdMan);
  const main = file.getSheetByName("MAIN DASHBOARD");
  const lastRow = main.getLastRow();

  try {
    return main.getRange(9, 14, lastRow-8, 1).getValues().flat().filter(String);
  } catch {
    return [];
  }
}

// Pulling the Master Dashboard File using Referential Tab links.
function masterFile() {
  const refLinkProdMan = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F5").getValue().split("/");
  const refIDProdMan = refLinkProdMan[5];
  return SpreadsheetApp.openById(refIDProdMan);
}

// Pulling the Production Management File using Referential Tab links.
function productionFile() {
  const refLinkProdMan = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F8").getValue().split("/");
  const refIDProdMan = refLinkProdMan[5];
  return SpreadsheetApp.openById(refIDProdMan);
}

// Pulling the Employee Tracker File using Referential Tab links.
function employeeFile() {
  const refLinkEmpTra = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F11").getValue().split("/");
  const refIDEmpTra = refLinkEmpTra[5];
  return SpreadsheetApp.openById(refIDEmpTra);
}

// Pulling the Financial Management File using Referential Tab links.
function incomeFile() {
  const refLinkFinMan = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F14").getValue().split("/");
  const refIDFinMan = refLinkFinMan[5];
  return SpreadsheetApp.openById(refIDFinMan);
}

// Pulling the Database File using Referential Tab links.
function databaseFile() {
  const refLinkDatBas = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F17").getValue().split("/");
  const refIDDatBas = refLinkDatBas[5];
  return SpreadsheetApp.openById(refIDDatBas);
}

// Calling function for immediate alert UI.
function alert(title, message) {
  const ui = SpreadsheetApp.getUi();
  ui.alert(title, message, ui.ButtonSet.OK)
}

// Converting numbered months into their complementary names.
function monthConvertion(month) {

  if (month === 1) {
    month = "January";
  } else if (month === 2) {
    month = "February";
  } else if (month === 3) {
    month = "March";
  } else if (month === 4) {
    month = "April";
  } else if (month === 5) {
    month = "May";
  } else if (month === 6) {
    month = "June";
  } else if (month === 7) {
    month = "July";
  } else if (month === 8) {
    month = "August";
  } else if (month === 9) {
    month = "September";
  } else if (month === 10) {
    month = "October";
  } else if (month === 11) {
    month = "November";
  } else if (month === 12) {
    month = "December";
  }

  return month;

}

// Pulling data from Master Dashboard File on the setted primary currency.
function getPrimaryCurrency() {

  const mFile = masterFile();
  const settings = mFile.getSheetByName("SETTINGS");
  
  let primaryCurrency = settings.getRange(7, 3).getValue();
  if (primaryCurrency !== "") {
    primaryCurrency = "USD";
  }

  return primaryCurrency;

}

// Pulling data from Master Dashboard File on the setted secondary currency.
function getSecondaryCurrency() {

  const mFile = masterFile();
  const settings = mFile.getSheetByName("SETTINGS");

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
