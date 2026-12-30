// WITH LOCK SERVICE - DONE
function completeSynchronzation() {

  const lock = LockService.getScriptLock(); 
  if (!lock.tryLock(0)) {
    alert("Auto Sync In Progress", "Automatic Synchronization is currently running. Please try again later.");
    return;
  }

  try {

    // PULL DATA FROM CLIENT FILE ---------------------------------------------------------------------------

    const clients = getClients();
    const employees = getEmployees();
    const fileA = productionFile();
    const fileB = employeeFile();

    let allDataA = []; 

    for (let i = 0; i < clients.length; i++) {
      
      const clientSheet = fileA.getSheetByName(clients[i].toUpperCase()); 
      if (!clientSheet) continue;
    
      const clientSheetLastRow = clientSheet.getLastRow(); // Logger.log(clientSheetLastRow);
      if (clientSheetLastRow < 6) continue;

      const clientData1 = clientSheet.getRange(6,1,clientSheetLastRow-5,14).getValues();
      const clientData2 = clientData1.map(row => [...row,clientSheet.getName().toUpperCase()]);

      allDataA.push(...clientData2);  

    }

    // CREATE OBJECT FOR THE ARRAY OF DATA PULLED -----------------------------------------------------------  

    const lookupA = {};

    for (let i = 0; i < allDataA.length; i++) {

      const rowA = allDataA[i];

      const keyA = rowA[0] + "|" + rowA[1] + "|" + rowA[2] + "|" + rowA[6].toUpperCase() + "|" + rowA[14];

       lookupA[keyA] = rowA;

    }

    // PULL DATA FROM EDITOR FILE ----------------------------------------------------------------------------

    let allDataB = []; 

    Logger.log(employees);

    for (let i = 0; i < employees.length; i++) { 

      const employeesheet = fileB.getSheetByName(employees[i].toUpperCase()); 
      if (!employeesheet) continue; 

      const employeeSheetLastRow = employeesheet.getLastRow(); 
      if (employeeSheetLastRow < 6) continue;

      const employeeData1 = employeesheet.getRange(6,1,employeeSheetLastRow-5,12).getValues();
      const employeeData2 = employeeData1.map(row => [...row,employeesheet.getName().toUpperCase()]);

      allDataB.push(...employeeData2);  

    }

    // SYNCING STATUS -----------------------------------------------------------------------------------------

    for (let i = 0; i < allDataB.length; i++) {

      const rowB = allDataB[i];

      const keyB = rowB[0] + "|" + rowB[1] + "|" + rowB[2] + "|" + rowB[12] + "|" + rowB[3];

      const rowA = lookupA[keyB];

      if (rowA) {

        rowA[7] = rowB[8];      

      }

    }

    // BRING BACK VALUES -----------------------------------------------------------------------------------------

    for (let i = 0; i < clients.length; i++) { 
      
      const divideClients = allDataA.filter(row => row[14] === clients[i].toUpperCase());
      const readyInput = divideClients.map(row => row.slice(0,14));

      const inputA = readyInput.map(row => [row[1],row[2]]);
      const inputB = readyInput.map(row => [row[6],row[7],row[8],row[9],row[10]]);
      const inputC = readyInput.map(row => [row[13]]);

      const getClientSheet = fileA.getSheetByName(clients[i].toUpperCase());
      const clientSheetLastRow = getClientSheet.getLastRow();

      if (clientSheetLastRow >= 6) {

        getClientSheet.getRange(6,2,clientSheetLastRow-5,2).clearContent();
        getClientSheet.getRange(6,7,clientSheetLastRow-5,5).clearContent();
        getClientSheet.getRange(6,14,clientSheetLastRow-5,1).clearContent();    

      }

      if (divideClients.length > 0) {
      
        getClientSheet.getRange(6,2,divideClients.length,2).setValues(inputA);
        getClientSheet.getRange(6,7,divideClients.length,5).setValues(inputB);
        getClientSheet.getRange(6,14,divideClients.length,1).setValues(inputC);

      }  
    
    }

    // TASK DISTRIBUTION ------------------------------------------------------------------------------------------

    let employeeData2 = [];
    let employeeData3 = [];

    for (let i = 0; i < employees.length; i++) {

      const employeesheet = fileB.getSheetByName(employees[i].toUpperCase())

      if (!employeesheet) continue;

      const employeeData1 = allDataA.filter(row => row[6] === employees[i]).sort((a,b) => a[2] - b[2]);

      employeeData2 = employeeData1.map(row => [row[0],row[1],row[2],row[14]]);
      employeeData3 = employeeData1.map(row => [row[7],row[8],row[12],row[13]]);

      const lastEmployeeData = employeesheet.getLastRow();

      if (lastEmployeeData >= 6) {
        employeesheet.getRange(6,1,lastEmployeeData-5,4).clearContent();
        employeesheet.getRange(6,9,lastEmployeeData-5,4).clearContent();
      }

      if (employeeData2.length > 0 && employeeData3.length > 0) {
        employeesheet.getRange(6,1,employeeData2.length,4).setValues(employeeData2);
        employeesheet.getRange(6,9,employeeData2.length,4).setValues(employeeData3);
      }
    
    }

    SpreadsheetApp.getUi().alert("Task and status was updated successfully!");

  } finally {

    lock.releaseLock();

  }

} // INCOMPLETE - ARCHIVED AND DELETED


// WITH LOCK SERVICE - DONE
function productionStatusSync() {

  const lock = LockService.getScriptLock(); 
  if (!lock.tryLock(0)) {
    alert("Auto Sync In Progress", "Automatic Synchronization is currently running. Please try again later.");
    return;
  }

  try {
    
    // PULL DATA FROM CLIENT FILE ---------------------------------------------------------------------------

    const clients = getClients();
    const editors = getEmployees();
    const fileA = productionFile();
    const fileB = employeeFile();

    let allDataA = []; let totalsecclient = 0; 

    for (let i = 0; i < clients.length; i++) { // const startclient = Date.now();
      
      const clientSheet = fileA.getSheetByName(clients[i].toUpperCase()); 
      if (!clientSheet) continue; // Logger.log(clientSheet.getName());
    
      const clientSheetLastRow = clientSheet.getLastRow(); // Logger.log(clientSheetLastRow);
      if (clientSheetLastRow < 6) continue;

      const clientData1 = clientSheet.getRange(6,1,clientSheetLastRow-5,14).getValues();
      const clientData2 = clientData1.map(row => [...row,clientSheet.getName().toUpperCase()]);

      allDataA.push(...clientData2); 
    
    // const endclient = (Date.now()-startclient)/1000; Logger.log(endclient); totalsecclient = totalsecclient + endclient; 

    }

    // Logger.log("PULLING DATA A SUCCEED");

    // CREATE OBJECT FOR THE ARRAY OF DATA PULLED -----------------------------------------------------------  

    const lookupA = {};

    for (let i = 0; i < allDataA.length; i++) {

      const rowA = allDataA[i];

      const keyA = rowA[0] + "|" + rowA[1] + "|" + rowA[2] + "|" + rowA[6].toUpperCase() + "|" + rowA[14];

      lookupA[keyA] = rowA;

    }

    // Logger.log("CREATING OBJECT SUCCEED");

    // PULL DATA FROM EDITOR FILE ----------------------------------------------------------------------------

    let allDataB = []; let totalseceditor = 0; 

    Logger.log(editors);

    for (let i = 0; i < editors.length; i++) { // const starteditor = Date.now();

      const editorsheet = fileB.getSheetByName(editors[i].toUpperCase()); 
      if (!editorsheet) continue; // Logger.log(editorsheet.getName());

      const editorSheetLastRow = editorsheet.getLastRow(); // Logger.log(editorSheetLastRow);
      if (editorSheetLastRow < 6) continue;

      const editorData1 = editorsheet.getRange(6,1,editorSheetLastRow-5,12).getValues();
      const editorData2 = editorData1.map(row => [...row,editorsheet.getName().toUpperCase()]);

      allDataB.push(...editorData2); 
    
      // const endeditor = (Date.now()-starteditor)/1000; Logger.log(endeditor); totalseceditor = totalseceditor + endeditor; 

    }

    // Logger.log("PULLING DATA B SUCCEED");

    // SYNCING STATUS -----------------------------------------------------------------------------------------

    for (let i = 0; i < allDataB.length; i++) {

      const rowB = allDataB[i];

      const keyB = rowB[0] + "|" + rowB[1] + "|" + rowB[2] + "|" + rowB[12] + "|" + rowB[3];

      const rowA = lookupA[keyB];

      if (rowA) {

        rowA[7] = rowB[8];      

      }

    }

    // Logger.log("SYNCING SUCCEED");

    // BRING BACK VALUES -----------------------------------------------------------------------------------------

    for (let i = 0; i < clients.length; i++) { 
      
      const divideClients = allDataA.filter(row => row[14] === clients[i].toUpperCase());
      const readyInput = divideClients.map(row => row.slice(0,14));

      const inputA = readyInput.map(row => [row[1],row[2]]);
      const inputB = readyInput.map(row => [row[6],row[7],row[8],row[9],row[10]]);
      const inputC = readyInput.map(row => [row[13]]);

      const getClientSheet = fileA.getSheetByName(clients[i].toUpperCase());
      const clientSheetLastRow = getClientSheet.getLastRow();

      if (clientSheetLastRow >= 6) {

        getClientSheet.getRange(6,2,clientSheetLastRow-5,2).clearContent();
        getClientSheet.getRange(6,7,clientSheetLastRow-5,5).clearContent();
        getClientSheet.getRange(6,14,clientSheetLastRow-5,1).clearContent();    

      }

      if (divideClients.length > 0) {
      
        getClientSheet.getRange(6,2,divideClients.length,2).setValues(inputA);
        getClientSheet.getRange(6,7,divideClients.length,5).setValues(inputB);
        getClientSheet.getRange(6,14,divideClients.length,1).setValues(inputC);

      }  
    
    }

    // Logger.log("INPUTTING DATA BACK SUCCEED");

    SpreadsheetApp.getUi().alert("Task status successfully updated!");

  } finally {

    lock.releaseLock();

  }

} // INCOMPLETE - ARCHIVED AND DELETED


// WITH LOCK SERVICE - DONE
function distributeNewTasks() {
  
  const lock = LockService.getScriptLock(); 
  if (!lock.tryLock(0)) {
    alert("Auto Sync In Progress", "Automatic Synchronization is currently running. Please try again later.");
    return;
  }

  try {

    const dFile = databaseFile();

    const allArchivedDataSheet_Database = dFile.getSheetByName("PRODUCTION-TASKS-ARCHIVED");
    const allArchivedDataSheetLastRow_Database = allArchivedDataSheet_Database.getLastRow();
    const allClientArchivedData_Database = allArchivedDataSheet_Database.getRange(7, 1, allArchivedDataSheetLastRow_Database-6, 15).getValues().filter(row => row[0] != "");

    const allDeletedDataSheet_Database = dFile.getSheetByName("PRODUCTION-TASKS-DELETED");
    const allDeletedDataSheetLastRow_Database = allDeletedDataSheet_Database.getLastRow();
    const allClientDeletedData_Database = allDeletedDataSheet_Database.getRange(7, 1, allDeletedDataSheetLastRow_Database-6, 15).getValues().filter(row => row[0] != "");

    const clients = getClients();
    const employees = getEmployees();
    const fileA = productionFile();
    const fileB = employeeFile();

    let allData = [];

    for (let i = 0; i < clients.length; i++) {

      const clientsheet = fileA.getSheetByName(clients[i].toUpperCase());
      if (clientsheet) {
        const lastClientRow = clientsheet.getLastRow();
        if (lastClientRow < 6) continue;

        const clientData1 = clientsheet.getRange(6,1,lastClientRow-5,14).getValues();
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

    } //Logger.log(allData);
  
    let employeeData2 = [];
    let employeeData3 = [];

    for (let i = 0; i < employees.length; i++) {

      const employeesheet = fileB.getSheetByName(employees[i].toUpperCase())

      if (!employeesheet) continue;

      const employeeData1 = allData.filter(row => row[6] === employees[i]).sort((a,b) => a[2] - b[2]);

      employeeData2 = employeeData1.map(row => [row[0],row[1],row[2],row[14]]);
      employeeData3 = employeeData1.map(row => [row[7],row[8],row[12],row[13]]);

      const lastEmployeeData = employeesheet.getLastRow();

      if (lastEmployeeData >= 6) {
        employeesheet.getRange(6,1,lastEmployeeData-5,4).clearContent();
        employeesheet.getRange(6,9,lastEmployeeData-5,4).clearContent();
      }

      if (employeeData2.length > 0 && employeeData3.length > 0) {
        employeesheet.getRange(6,1,employeeData2.length,4).setValues(employeeData2);
        employeesheet.getRange(6,9,employeeData2.length,4).setValues(employeeData3);
      }
    
    }

    SpreadsheetApp.getUi().alert("New tasks are distributed successfully!");

  } finally {

    lock.releaseLock();

  }

} // COMPLETE

function storeData() {

  const pFile = productionFile();
  const dFile = databaseFile();

  const activeClients = getClients("Active");
  const pausedClients = getClients("Paused");
  const allClients = [...activeClients, ...pausedClients];

  const allClientNamesUpper = allClients.map(row => row[0].toUpperCase().trim());

  if (allClientNamesUpper.length < 1) {
    throw new Error("There are no existing clients on the database. Please insert one and try again.");
  }

  let allDashboardData = [];
  for (let i = 0; i < allClientNamesUpper.length; i++) {
    const sheet = pFile.getSheetByName(allClientNamesUpper[i]);
    if (!sheet) continue;

    const sheetLastRow = sheet.getLastRow();
    if (sheetLastRow <= 5) continue;

    const existingData = sheet.getRange(6, 1, sheetLastRow - 5, 14).getValues().filter(row => row[0] !== "");
    const adjustedData = existingData.map(row => [...row, sheet.getName()]);

    allDashboardData.push(...adjustedData);
  } Logger.log("Initial allDashboardData:\n\n" + JSON.stringify(allDashboardData));

  let allDatabaseData = [];
  const sheet_Database = dFile.getSheetByName("PRODUCTION-TASKS");
  const sheetLastRow_Database = sheet_Database.getLastRow();
  if (sheetLastRow_Database > 6) {
    allDatabaseData = sheet_Database.getRange(7, 1, sheetLastRow_Database - 6, 15).getValues().filter(row => row[0] !== "");
  } Logger.log("Initial allDatabaseData:\n\n" + JSON.stringify(allDatabaseData));

  const dataToBeStored = allDashboardData.filter(row => row[7].toUpperCase().trim() === "APPROVED" && row[13].toUpperCase().trim() === "PAID");
  if (dataToBeStored.length > 0) {
    allDatabaseData = [...allDatabaseData, ...dataToBeStored];
  } Logger.log("Data to be stored:\n\n" + JSON.stringify(dataToBeStored)); Logger.log("New allDatabaseData:\n\n" + JSON.stringify(allDatabaseData));

  allDashboardData = allDashboardData.filter(row => row[7].toUpperCase().trim() !== "APPROVED" || row[13].toUpperCase().trim() !== "PAID"); Logger.log("New allDashboardData:\n\n" + JSON.stringify(allDashboardData));
  
  if (allDashboardData.length > 0) {
    for (let i = 0; i < allClientNamesUpper.length; i++) {
      let perClientData = allDashboardData.filter(row => row[14] === allClientNamesUpper[i]);
      if (perClientData.length < 1) continue;
      perClientData = perClientData.sort((a, b) => a[2] - b[2]);

      const perClientSheet = pFile.getSheetByName(allClientNamesUpper[i]);
      if (!perClientSheet) continue;

      const perClientSheetLastRow = perClientSheet.getLastRow();
      if (perClientSheetLastRow > 5) {
        perClientSheet.getRange(6, 2, perClientSheetLastRow - 5, 2).clearContent();
        perClientSheet.getRange(6, 7, perClientSheetLastRow - 5, 5).clearContent();
        perClientSheet.getRange(6, 14, perClientSheetLastRow - 5, 1).clearContent(); 
      }

      perClientSheet.getRange(6, 2, perClientData.length, 2).setValues(perClientData.map(row => [row[1], row[2]]));
      perClientSheet.getRange(6, 7, perClientData.length, 5).setValues(perClientData.map(row => [row[6], row[7], row[8], row[9], row[10]]));
      perClientSheet.getRange(6, 14, perClientData.length, 1).setValues(perClientData.map(row => [row[13]]));
    }
  }

  if (allDatabaseData.length > 0) {
    allDatabaseData = allDatabaseData.sort((a, b) => {
      const brandComparison = String(a[14]).localeCompare(String(b[14]));
      if (brandComparison !== 0) {
        return brandComparison;
      }
      return new Date(a[2]) - new Date(b[-2]);
    });
    if (sheetLastRow_Database > 6) {
      sheet_Database.getRange(7, 1, sheetLastRow_Database - 6, 15).clearContent();
    }

    if (dataToBeStored.length > 0) {
      tableRowAdjustment(dataToBeStored.length, "add", "PRODUCTION-TASKS");
    }
    sheet_Database.getRange(7, 1, allDatabaseData.length, 15).setValues(allDatabaseData);
  }

  return "Data has been successfully stored on the database.";
  
}

function retrieveData(brands, startDate, endDate) {

  if (brands.length < 1) {
    throw new Error("No client have chosen to retrieve data from. Please try again.");
  }

  const pFile = productionFile();
  const dFile = databaseFile();

  const dateStart = new Date(startDate);
  const dateEnd = new Date(endDate); Logger.log("Start Date: " + JSON.stringify(dateStart) + "\nEnd Date: " + JSON.stringify(dateEnd));

  const sheet_Database = dFile.getSheetByName("PRODUCTION-TASKS");
  const sheetLastRow_Database = sheet_Database.getLastRow();
  let allDatabaseData = [];
  if (sheetLastRow_Database > 6) {
    allDatabaseData = sheet_Database.getRange(7, 1, sheetLastRow_Database - 6, 15).getValues().filter(row => row[0] !== "");
  } Logger.log("All Database Data:\n\n" + JSON.stringify(allDatabaseData));

  let clientsInvolved = [];
  if (brands.map(value => value.toUpperCase().trim()).includes("ALL")) {
    const activeClients = getClients("Active");
    const pausedClients = getClients("Paused");
    const allClients = [...activeClients, ...pausedClients];

    const allClientNamesUpper = allClients.map(row => row[0].toUpperCase().trim());

    if (allClientNamesUpper.length < 1) {
      throw new Error("There are no existing clients on the database. Please insert one and try again.");
    }

    clientsInvolved = allClientNamesUpper;
  }
  else {
    clientsInvolved = brands.map(value => value.toUpperCase().trim());
  } Logger.log("Client Involved: " + JSON.stringify(clientsInvolved));

  let remainingDatabaseData = allDatabaseData;
  let numberOfRetrievedData = 0;

  for (let i = 0; i < clientsInvolved.length; i++) {
    const filterDatabaseData = allDatabaseData.filter(row => row[2] >= dateStart && row[2] <= dateEnd && row[14] === clientsInvolved[i]);
    if (filterDatabaseData.length < 1) continue;
    remainingDatabaseData = remainingDatabaseData.filter(row => row[2] < dateStart || row[2] > dateEnd || row[14] !== clientsInvolved[i]);
    numberOfRetrievedData = numberOfRetrievedData + filterDatabaseData.length;

    const sheet_ProdMan = pFile.getSheetByName(clientsInvolved[i]);
    if (!sheet_ProdMan) continue;

    const sheetLastRow_ProdMan = sheet_ProdMan.getLastRow();
    if (sheetLastRow_ProdMan <= 5) continue;

    const currentData = sheet_ProdMan.getRange(6, 1, sheetLastRow_ProdMan - 5, 14).getValues().filter(row => row[0] !== "");
    const combinedData = [...currentData, ...filterDatabaseData];
    const sortedData = combinedData.sort((a, b) => a[2] - b[2]);

    if (sortedData.length > 0) {
      sheet_ProdMan.getRange(6, 2, sheetLastRow_ProdMan - 5, 2).clearContent();
      sheet_ProdMan.getRange(6, 7, sheetLastRow_ProdMan - 5, 5).clearContent();
      sheet_ProdMan.getRange(6, 14, sheetLastRow_ProdMan - 5, 1).clearContent();

      sheet_ProdMan.getRange(6, 2, sortedData.length, 2).setValues(sortedData.map(row => [row[1], row[2]]));
      sheet_ProdMan.getRange(6, 7, sortedData.length, 5).setValues(sortedData.map(row => [row[6], row[7], row[8], row[9], row[10]]));
      sheet_ProdMan.getRange(6, 14, sortedData.length, 1).setValues(sortedData.map(row => [row[13]]));
    } Logger.log("Filtered Data " + (i + 1) + ": " + JSON.stringify(filterDatabaseData) + 
                 "\n\nRemaining Database Data " + (i + 1) + ": " + JSON.stringify(remainingDatabaseData) +
                 "\n\nNumber of Retrieved Data " + (i + 1) + ": " + JSON.stringify(numberOfRetrievedData) + 
                 "\n\nDashboard Data " + (i + 1) + ": " + JSON.stringify(currentData) + 
                 "\n\nCombined Data " + (i + 1) + ": " + JSON.stringify(combinedData));
  }

  if (sheetLastRow_Database > 6) {
    sheet_Database.getRange(7, 1, sheetLastRow_Database - 6, 15).clearContent();
  }

  if (numberOfRetrievedData > 0) {
    tableRowAdjustment(numberOfRetrievedData, "minus", "PRODUCTION-TASKS");
  }

  if (remainingDatabaseData.length > 0) {
    sheet_Database.getRange(7, 1, remainingDatabaseData.length, 15).setValues(remainingDatabaseData);
  }

  return "Chosen data has been successfully rerieved from the database.";

}




