// ============================================================ //
// ON EDIT FUNCTIONS
// ============================================================ //

// WITH LOCK SERVICE - DONE
function statusChange(e) {

  const clientSheet = e.range.getSheet();
  const columnOfChange = e.range.getColumn();
  if (columnOfChange !== 8) return;
  const rowOfChange = e.range.getRow();
  if (rowOfChange < 6) return;

  const lock = LockService.getScriptLock();
  lock.waitLock(60000);

  try {

    const clientP = clientSheet.getRange(1, 1).getValue();
    const statusP = clientSheet.getRange(rowOfChange, columnOfChange).getValue();
    const employeeP = clientSheet.getRange(rowOfChange, columnOfChange - 1).getValue();
    const taskNameP = clientSheet.getRange(rowOfChange, columnOfChange - 6).getValue();
    const numberP = clientSheet.getRange(rowOfChange, columnOfChange - 7).getValue();

    const eFile = employeeFile();
    const employeeSheet = eFile.getSheetByName(employeeP);

    const lastRow = employeeSheet.getLastRow();

    const clientsE = employeeSheet.getRange(6,4,lastRow-5,1).getValues().flat().filter(String);
    const taskNamesE = employeeSheet.getRange(6,2,lastRow-5,1).getValues().flat().filter(String);
    const numbersE = employeeSheet.getRange(6,1,lastRow-5,1).getValues().flat().filter(String);

    let findingRow = -1;

    for (let i = 0; i < taskNamesE.length; i++) {
      if (taskNamesE[i] === taskNameP && clientsE[i] === clientP.toUpperCase() && numbersE[i] === numberP) {
        findingRow = i + 6;
        break;
      }
    }

    if (findingRow > 0) {
      employeeSheet.getRange(findingRow,9).setValue(statusP);
    }

  } finally {

    lock.releaseLock();

  } 

} // COMPLETE



// ============================================================ //
// SHEET & CELL VALIDATION
// ============================================================ //

function setDate() {
  const regularEmployeesPerformance = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REGULAR EMPLOYEES");
  const inputTaskSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("INPUT TASK");
  const rule = SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build();

  regularEmployeesPerformance.getRange(5, 18, 2, 1).setDataValidation(rule);
  regularEmployeesPerformance.getRange(5, 18, 2, 1).setNumberFormat("mm-dd-yyyy");

  inputTaskSheet.getRange(6, 4, inputTaskSheet.getMaxRows()-5, 1).setDataValidation(rule);
  inputTaskSheet.getRange(6, 4, inputTaskSheet.getMaxRows()-5, 1).setNumberFormat("mm-dd-yyyy");

} // COMPLETE



// ============================================================ //
// TITE-TRIGGER FUNCTIONS
// ============================================================ //

// WITH LOCK SERVICE - DONE
function autoSync() {

  const lock = LockService.getScriptLock();
  lock.waitLock(60000);

  try {

    const clients = getClients();
    const employees = getEmployees();
    const pFile = productionFile();
    const eFile = employeeFile();

    // PULLING DATA FROM PRODUCTION FILE -------------------------------------------------------------------------

    let allClientData = [];

    for (let i = 0; i < clients.length; i++) {

      const clientSheet = pFile.getSheetByName(clients[i].toUpperCase());
      if (!clientSheet) continue;

      const clientSheetLastRow = clientSheet.getLastRow();
      if (clientSheetLastRow < 6) continue; 

      const pulledClientData = clientSheet.getRange(6, 1, clientSheetLastRow-5, 14).getValues();
      const finalClientData = pulledClientData.map(row => [...row, clientSheet.getName().toUpperCase()]);

      allClientData.push(...finalClientData);

    }

    // PULLING DATA FROM EMPLOYEE FILE ------------------------------------------------------------------------------

    let allEmployeeData = [];

    for (let i = 0; i < employees.length; i++) {

      const employeeSheet = eFile.getSheetByName(employees[i].toUpperCase());
      if (!employeeSheet) continue;

      const employeeSheetLastRow = employeeSheet.getLastRow();
      if (employeeSheetLastRow < 6) continue;

      const pulledEmployeeData = employeeSheet.getRange(6, 1, employeeSheetLastRow-5, 12).getValues();
      const finalEmployeeData = pulledEmployeeData.map(row => [...row, employeeSheet.getName().toUpperCase()]);

      allEmployeeData.push(...finalEmployeeData);

    }

    // SYNCING STATUS WITH PRODUCTION FILE AS TRUTH -------------------------------------------------------------------

    let lookupEmployeeData = {};

    for (let i = 0; i < allEmployeeData.length; i++) {

      const valueEmployeeData = allEmployeeData[i];
      const keyEmployeeData = valueEmployeeData[0] + "|" + valueEmployeeData[1] + "|" + valueEmployeeData[2] + "|" + valueEmployeeData[12] + "|" + valueEmployeeData[3]

      lookupEmployeeData[keyEmployeeData] = valueEmployeeData;

    }

    for (let i = 0; i < allClientData.length; i++) {

      const valueClientData = allClientData[i];
      const keyClientData = valueClientData[0] + "|" + valueClientData[1] + "|" + valueClientData[2] + "|" + valueClientData[6].toUpperCase() + "|" + valueClientData[14];

      const lookedupTask = lookupEmployeeData[keyClientData];

      if (lookedupTask) {

        lookedupTask[8] = valueClientData[7];

      }

    }

    // INPUTTING ADJUSTED DATA TO EMPLOYEE FILE --------------------------------------------------------------------

  
    for (let i = 0; i < employees.length; i ++) {

      const filteredEmployees = allEmployeeData.filter(row => row[12] === employees[i].toUpperCase());
      const readyInput = filteredEmployees.map(row => row.slice(0,12));

      const getClientSheet = eFile.getSheetByName(employees[i].toUpperCase());
      const getLastRowClientSheet = getClientSheet.getLastRow();

      if (getLastRowClientSheet >= 6) {
        etClientSheet.getRange(6, 1, getLastRowClientSheet-5, 12).clearContent();
      }

      if (filteredEmployees.length > 0) {
        getClientSheet.getRange(6, 1, filteredEmployees.length, 12).setValues(readyInput);
      }
    
    }

  } finally {

    lock.releaseLock();

  }

} // INCOMPLETE - ERROR






