// HELPER FUNCTIONS - DATA ADJUSTMENT ================================================= //

function statusDeleted(name, client_personnel) {
  
  // PULLING ALL THE FILES NEED ----- //
  const mFile = SpreadsheetApp.getActiveSpreadsheet();
  const dFile = databaseFile();

  // VALIDATING THE EXISTENCE OF EXTERNAL FILE ----- //
  if (!dFile) {
    alertDialog("error", "Database file cannot be pulled or missing. Please check the links on your \"Referential Tab\" and provide the proper file link.", "File Configuration Error");
    throw new Error();
  }

  // DECLARATION OF DATA EXISTENCE ----- //
  let dashboardDataExists = false;
  let dashboardDataToDelete = false;
  let dashboardDataSucceed = false;
  let dashboardInputSucceed = false;
  let settingsDataExists = false;
  let settingsDataToDelete = false;
  let settingsDataSucceed = false;
  let settingsInputSucceed = false;

  // ACTION TO TAKE FOR "CLIENT" PARAMETER ----- //
  if (String(client_personnel).toUpperCase().trim() === "CLIENT") {

    // DECLARATION OF SPECIAL DATA EXISTENCE --- //
    let revDashDataToDelete = false;
    let revDaBaDataToDelete = false;

    // PULLING SHEETS NEEDED --- //
    const dashboard = mFile.getSheetByName("CLIENT DASHBOARD");
    const settings = dFile.getSheetByName("CLIENT-SETTINGS");

    // VALIDATING THE EXISTENCE OF SHEET --- //
    if (!dashboard) {
      alertDialog("errorUI", "The \"CLIENT DASHBOARD\" sheet was not found in the Master Dashboard File.\nVerify its name or reset the Master Dashboard File to restore the original setting configuration.\n\WARNING: resetting will permanently delete all archived data.", "File Configuration Error");
      throw new Error();
    }
    if (!settings) {
      alertDialog("errorUI", "The \"CLIENT-SETTINGS\" sheet was not found in the Database File.\nVerify its name or reset the Database File to restore the original setting configuration.\n\WARNING: resetting will permanently delete all archived data.", "Database Configuration Error");
      throw new Error();
    }

    // DECLARATION OF SHEET LAST ROWS --- //
    const dashboardLastRow = dashboard.getLastRow();
    const settingsLastRow = settings.getLastRow();

    // PULLING OF DASHBOARD DATA & VALIDATION OF SUCCESS --- //
    let dashboardData = [];
    try {
      dashboardData = dashboard.getRange(9, 3, dashboardLastRow - 8, 11).getValues().filter(row => row[0] !== "");
      if (dashboardData.length > 0) {
        dashboardDataExists = true;
        const toBeDeleted = dashboardData.filter(row => row[0].toUpperCase().trim() === name.toUpperCase().trim());
        if (toBeDeleted.length > 0) {
          dashboardDataToDelete = true;
        }  
      }
      dashboardDataSucceed = true;
    } catch {
      dashboardData = [];
    }

    // PULLING OF DATABASE DATA & VALIDATION OF SUCCESS --- //
    let settingsData = [];
    let toBeDeleted = [];
    if (settingsLastRow > 6) {
      settingsData = settings.getRange(7, 1, settingsLastRow - 6, 18).getValues().filter(row => row[0] !== "");
      if (settingsData.length > 0) {
        settingsDataExists = true;
        toBeDeleted = settingsData.filter(row => row[0].toUpperCase().trim() === name.toUpperCase().trim());
        if (toBeDeleted.length > 0) {
          settingsDataToDelete = true;
        }        
      }
      settingsDataSucceed = true;
    }

    // VALIDATION OF SUCCESSFUL PULLING --- //
    if (!dashboardDataSucceed && !settingsDataSucceed) {
      alertDialog("errorUI", "There are no existing data on the dashboard and database that can be deleted. Please insert one and try again.", "Data Configuration Error");
      throw new Error();
    } else if (!dashboardDataSucceed && settingsDataSucceed) {
      alertDialog("errorUI", "There are no existing data on the dashboard whilst  there are existing data on the database. Please Reconcile data first and try again.", "Data Configuration Error");
      throw new Error();
    }

    // VALIDATION  OF DATA EXISTENCE --- //
    if (!dashboardDataExists && !settingsDataExists) {
      alertDialog("errorUI", "There are no existing data on the dashboard and database that can be deleted. Please insert one and try again.", "Data Configuration Error");
      throw new Error();
    } else if (!dashboardDataExists && settingsDataExists) {
      alertDialog("errorUI", "There are no existing data on the dashboard whilst there are existing data on the database. Please Reconcile data first and try again.", "Data Configuration Error");
      throw new Error();
    }
    
    // VALIDATION OF DATA TO BE DELETED --- //
    let toBeRecordedHistorically = false;
    if (!dashboardDataToDelete && !settingsDataToDelete) {
      alertDialog("errorUI", "The data to be deleted does not exists on the dashboard and database.", "Data Configuration Error");
      throw new Error();
    } else if ((!dashboardDataToDelete && settingsDataToDelete) || (dashboardDataToDelete && settingsDataToDelete)) {
      toBeRecordedHistorically = true;
    }

    // REMOVAL OF DELETED DATA --- //
    dashboardData = dashboardData.filter(row => row[0].toUpperCase().trim() !== name.toUpperCase().trim());
    settingsData = settingsData.filter(row => row[0].toUpperCase().trim() !== name.toUpperCase().trim());

    // PULLING OF REVISION DATA IN DASHBOARD & VALIDATING EXISTENCE OF DATA TO BE DELETED --- //
    let revDashData = [];
    try {
      revDashData = dashboard.getRange(9, 16, dashboardLastRow - 8, 3).getValues().filter(row => row[0] !== "");
      if (revDashData.length > 0) {
        const toBeDeleted = revDashData.filter(row => row[0].toUpperCase().trim() === name.toUpperCase().trim());
        if (toBeDeleted.length > 0) {
          revDashDataToDelete = true;
        }
      }
    } catch {
      revDashData = [];
    }

    // PULLING OF REVISION DATA IN DATABASE & VALIDATING EXISTENCE OF DATA TO BE DELETED --- //
    if (settingsDataToDelete) {
      const revisionDetails = toBeDeleted.flat().slice(14, 17);
      if (!(revisionDetails.every(value => value === "---"))) {
        revDaBaDataToDelete = true;
      }
    }

    // INPUTTING FILTERED DATA ON DASHBOARD --- //
    if (dashboardDataSucceed) {
      dashboard.getRange(9, 3, dashboardLastRow - 8, 11).clearContent();
      if (dashboardData.length > 0 && dashboardData.every(row => Array.isArray(row) && row.length === 11)) {
        dashboard.getRange(9, 3, dashboardData.length, 11).setValues(dashboardData);
      }
      dashboardInputSucceed = true;
    }

    // INPUTTING FILTERED DATA ON DATABASE --- //
    if (settingsDataSucceed) {
      settings.getRange(7, 1, settingsLastRow - 6, 18).clearContent();
      if (settingsData.length > 0 && settingsData.every(row => Array.isArray(row) && row.length === 18)) {
        settings.getRange(7, 1, settingsData.length, 18).setValues(settingsData);
      }
      settingsInputSucceed =  true;
    }

    // RECORDING CHANGES ON DATABASE --- //
    if (toBeRecordedHistorically) {
      historicalRecords([[name, "Deleted", "Deleted"], [name, "Deleted", "---", "---", "---", "---"], [name, "Deleted", "---", "---", "---", "---"], [name, "Deleted", "---", "---", "---"]], ["client", "client", "personnel", "client"], ["statusHis", "rateHis", "rateHis", "linkHis"]);
    }

    // REVISION DATA: VALIDATION, INPUTTING, AND RECORDING --- //
    if (revDashDataToDelete || revDaBaDataToDelete) {
      revDashData = revDashData.filter(row => row[0].toUpperCase().trim() !== name.toUpperCase().trim());
      if (revDashDataToDelete) {
        dashboard.getRange(9, 16, dashboardLastRow - 8, 3).clearContent();
        if (revDashData.length > 0 && revDashData.every(row => Array.isArray(row) && row.length === 3)) {
          dashboard.getRange(9, 16, revDashData.length, 3).setValues(revDashData);
        }
      }
      if ((revDashDataToDelete && revDaBaDataToDelete) || (!revDashDataToDelete && revDaBaDataToDelete)) {
        historicalRecord([name, "Deleted", "---", "---", "---"], "client", "revisionHis");
      }
    }

    // DELETING TRACKERS --- //
    if (dashboardInputSucceed && settingsInputSucceed) {
      deleting(name, "client");
    }

  }

  // ACTION TO TAKE FOR "PERSONNEL" PARAMETER ----- //
  if (String(client_personnel).toUpperCase().trim() === "PERSONNEL") {

    // DECLARATION OF SPECIAL DATA EXISTENCE --- //
    let regDashDataToDelete = false;
    let regDaBaDataToDelete = false;

    // PULLING SHEETS NEEDED --- //
    const dashboard = mFile.getSheetByName("PERSONNEL DASHBOARD");
    const settings = dFile.getSheetByName("PERSONNEL-SETTINGS");

    // VALIDATING THE EXISTENCE OF SHEET --- //
    if (!dashboard) {
      alertDialog("errorUI", "The \"PERSONNEL DASHBOARD\" sheet was not found in the Master Dashboard File.\nVerify its name or reset the Master Dashboard File to restore the original setting configuration.\n\WARNING: resetting will permanently delete all archived data.", "File Configuration Error");
      throw new Error();
    }
    if (!settings) {
      alertDialog("errorUI", "The \"PERSONNEL-SETTINGS\" sheet was not found in the Database File.\nVerify its name or reset the Database File to restore the original setting configuration.\n\WARNING: resetting will permanently delete all archived data.", "Database Configuration Error");
      throw new Error();
    }

    // DECLARATION OF SHEET LAST ROWS --- //
    const dashboardLastRow = dashboard.getLastRow();
    const settingsLastRow = settings.getLastRow();

    // PULLING OF DASHBOARD DATA & VALIDATION OF SUCCESS --- //
    let dashboardData = [];
    let toBeDeletedOwner = [];
    try {
      dashboardData = dashboard.getRange(9, 3, dashboardLastRow - 8, 9).getValues().filter(row => row[0] !== "");
      if (dashboardData.length > 0) {
        dashboardDataExists = true;
        toBeDeletedOwner = dashboardData.filter(row => row[0].toUpperCase().trim() === name.toUpperCase().trim());
        if (toBeDeletedOwner.length > 0) {
          dashboardDataToDelete = true;
        }  
      }
      dashboardDataSucceed = true;
    } catch {
      dashboardData = [];
    }

    // PULLING OF DATABASE DATA & VALIDATION OF SUCCESS --- //
    let settingsData = [];
    let toBeDeleted = [];
    if (settingsLastRow > 6) {
      settingsData = settings.getRange(7, 1, settingsLastRow - 6, 15).getValues().filter(row => row[0] !== "");
      if (settingsData.length > 0) {
        settingsDataExists = true;
        toBeDeleted = settingsData.filter(row => row[0].toUpperCase().trim() === name.toUpperCase().trim());
        if (toBeDeleted.length > 0) {
          settingsDataToDelete = true;
        }        
      }
      settingsDataSucceed = true;
    }

    // VALIDATION OF SUCCESSFUL PULLING --- //
    if (!dashboardDataSucceed && !settingsDataSucceed) {
      alertDialog("errorUI", "There are no existing data on the dashboard and database that can be deleted. Please insert one and try again.", "Data Configuration Error");
      throw new Error();
    } else if (!dashboardDataSucceed && settingsDataSucceed) {
      alertDialog("errorUI", "There are no existing data on the dashboard whilst  there are existing data on the database. Please Reconcile data first and try again.", "Data Configuration Error");
      throw new Error();
    }

    // VALIDATION  OF DATA EXISTENCE --- //
    if (!dashboardDataExists && !settingsDataExists) {
      alertDialog("errorUI", "There are no existing data on the dashboard and database that can be deleted. Please insert one and try again.", "Data Configuration Error");
      throw new Error();
    } else if (!dashboardDataExists && settingsDataExists) {
      alertDialog("errorUI", "There are no existing data on the dashboard whilst there are existing data on the database. Please Reconcile data first and try again.", "Data Configuration Error");
      throw new Error();
    }
    
    // VALIDATION OF DATA TO BE DELETED --- //
    let toBeRecordedHistorically = false;
    if (!dashboardDataToDelete && !settingsDataToDelete) {
      alertDialog("errorUI", "The data to be deleted does not exists on the dashboard and database.", "Data Configuration Error");
      throw new Error();
    } else if ((!dashboardDataToDelete && settingsDataToDelete) || (dashboardDataToDelete && settingsDataToDelete)) {
      toBeRecordedHistorically = true;
    }

    // REMOVAL OF DELETED DATA --- //
    dashboardData = dashboardData.filter(row => row[0].toUpperCase().trim() !== name.toUpperCase().trim());
    settingsData = settingsData.filter(row => row[0].toUpperCase().trim() !== name.toUpperCase().trim());

    // LOOKING UP IF "OWNER" OR "EMPLOYEE" --- //
    let owner_employee = "";
    if (dashboardDataToDelete) {
      owner_employee = toBeDeletedOwner.flat()[1];
    }
    if (settingsDataToDelete) {
      owner_employee = toBeDeleted.flat()[1];
    }

    // ACTION TO TAKE FOR "OWNER" PARAMETER --- //
    if (String(owner_employee).toUpperCase().trim() === "OWNER") {

      // INPUTTING FILTERED DATA ON DASHBOARD --- //
      if (dashboardDataSucceed) {
        dashboard.getRange(9, 3, dashboardLastRow - 8, 9).clearContent();
        if (dashboardData.length > 0 && dashboardData.every(row => Array.isArray(row) && row.length === 9)) {
          dashboard.getRange(9, 3, dashboardData.length, 9).setValues(dashboardData);
        }
        dashboardInputSucceed = true;
      }

      // INPUTTING FILTERED DATA ON DATABASE --- //
      if (settingsDataSucceed) {
        settings.getRange(7, 1, settingsLastRow - 6, 15).clearContent();
        if (settingsData.length > 0 && settingsData.every(row => Array.isArray(row) && row.length === 15)) {
          settings.getRange(7, 1, settingsData.length, 15).setValues(settingsData);
        }
        settingsInputSucceed = true;
      }

      // RECORDING CHANGES ON DATABASE --- //
      if (toBeRecordedHistorically) {
        historicalRecords([[name, "Deleted", "Deleted"], [name, "Deleted", "---"], [name, "Deleted", "---", "---", "---"], [name, "Deleted", "---", "---"]], "personnel", ["statusHis", "clientAcquisitionHis", "personnelHis", "contactInformationHis"]);
      }

      // DELETING TRACKERS --- //
      if (dashboardInputSucceed && settingsInputSucceed) {
        deleting(name, "personnel");
      }

    } 

    // ACTION TO TAKE FOR "EMPLOYEE" PARAMETER --- //
    if (String(owner_employee).toUpperCase().trim() === "EMPLOYEE") {

      // PULLING OF REGULARS DATA IN DASHBOARD & VALIDATING EXISTENCE OF DATA TO BE DELETED --- //
      let regDashData = [];
      try {
        regDashData = dashboard.getRange(9, 14, dashboardLastRow - 8, 4).getValues().filter(row => row[0] !== "");
        if (regDashData.length > 0) {
          const toBeDeleted = regDashData.filter(row => row[0].toUpperCase().trim() === name.toUpperCase().trim());
          if (toBeDeleted.length > 0) {
            regDashDataToDelete = true;
          }
        }
      } catch {
        regDashData = [];
      }

      // PULLING OF REGULARS DATA IN DATABASE & VALIDATING EXISTENCE OF DATA TO BE DELETED --- //
      if (settingsDataToDelete) {
        const regularsDetails = toBeDeleted.flat().slice(6, 11);
        if (String(regularsDetails[0]).toUpperCase().trim() === "REGULAR" && !(regularsDetails.slice(1).every(value => value === "---"))) {
          regDaBaDataToDelete = true;
        }
      }

      // INPUTTING FILTERED DATA ON DASHBOARD --- //
      if (dashboardDataSucceed) {
        dashboard.getRange(9, 3, dashboardLastRow - 8, 9).clearContent();
        if (dashboardData.length > 0 && dashboardData.every(row => Array.isArray(row) && row.length === 9)) {
          dashboard.getRange(9, 3, dashboardData.length, 9).setValues(dashboardData);
        }
        dashboardInputSucceed = true;
      }

      // INPUTTING FILTERED DATA ON DATABASE --- //
      if (settingsDataSucceed) {
        settings.getRange(7, 1, settingsLastRow - 6, 15).clearContent();
        if (settingsData.length > 0 && settingsData.every(row => Array.isArray(row) && row.length === 15)) {
          settings.getRange(7, 1, settingsData.length, 15).setValues(settingsData);
        }
        settingsInputSucceed = true;
      }

      // RECORDING CHANGES ON DATABASE --- //
      if (toBeRecordedHistorically) {
        historicalRecords([[name, "Deleted", "Deleted"], [name, "Deleted", "---"], [name, "Deleted", "---", "---", "---"], [name, "Deleted", "---", "---"], [name, "Deleted", "---"]], "personnel", ["statusHis", "clientAcquisitionHis", "personnelHis", "contactInformationHis", "employmentHis"]);
      }

      // REGULARS DATA: VALIDATION, INPUTTING, AND RECORDING --- //
      if (regDashDataToDelete || regDaBaDataToDelete) {
        regDashData = regDashData.filter(row => row[0].toUpperCase().trim() !== name.toUpperCase().trim());
        if (regDashDataToDelete) {
          dashboard.getRange(9, 14, dashboardLastRow - 8, 4).clearContent();
          if (regDashData.length > 0 && regDashData.every(row => Array.isArray(row) && row.length === 4)) {
            dashboard.getRange(9, 14, regDashData.length, 4).setValues(regDashData);
          }
        }
        if ((regDashDataToDelete && regDaBaDataToDelete) || (!regDashDataToDelete && regDaBaDataToDelete)) {
          historicalRecord([name, "Deleted", "---", "---", "---", "---"], "personnel", "regularHis");
        }
      }

      // DELETING TRACKER --- //
      if (dashboardInputSucceed && settingsInputSucceed) {
        deleting(name, "personnel");
      }

    }

    if (String(owner_employee).toUpperCase().trim() !== "OWNER" && String(owner_employee).toUpperCase().trim() !== "EMPLOYEE") {
      alertDialog("errorUI", "The data to be deleted has an unrecognized data \"Personnel Type\". Please check on it on the database", "Data Configuration Error");
      throw new Error();
    }

  }

}

// ============================================================================================= //



// HELPER FUNCTIONS - TRACKERS ================================================================= //

function archiving(name, client_personnel) {

  let sourceFile;
  let numberOfColumn = 0;
  let databaseSheetName = "";

  if (client_personnel.toUpperCase().trim() === "CLIENT") {
    sourceFile = productionFile();
    numberOfColumn = 14;
    databaseSheetName = "PRODUCTION-TASKS-ARCHIVED";
  } else if (client_personnel.toUpperCase().trim() === "PERSONNEL") {
    sourceFile = employeeFile();
    numberOfColumn = 12;
    databaseSheetName = "EMPLOYEE-TASKS-ARCHIVED";
  }

  const minimumRowNumber = 12;
  const dFile = databaseFile();

  const cliOrEmpSheet = sourceFile.getSheetByName(name.toUpperCase());
  const cliOrEmpLastRow = cliOrEmpSheet.getLastRow();
  const partialCliOrEmpData = cliOrEmpSheet.getRange(6, 1, cliOrEmpLastRow-5, numberOfColumn).getValues().filter(row => row[0] != "");
  const completeCliOrEmpData = partialCliOrEmpData.map(row => [...row, cliOrEmpSheet.getName().toUpperCase()]);

  const pOrETaskArchivedSheet_Database = dFile.getSheetByName(databaseSheetName);
  if (!pOrETaskArchivedSheet_Database) {
    alert("MASSIVE ERROR!", databaseSheetName + " sheet is missing from the Database File. Please check the Database File if the sheet exists but with a different name of the sheet.\n\nYou may also reset the Database File to it's original settings. But be warned that archived data will be deleted at once.");
    return;
  }

  const cliOrEmpDataLength = completeCliOrEmpData.length;
  const pOrETaskArchivedSheetLastRow_Database = pOrETaskArchivedSheet_Database.getLastRow();
  const pOrETaskArchivedSheetMaxRow_Database = pOrETaskArchivedSheet_Database.getMaxRows();

  if (pOrETaskArchivedSheetMaxRow_Database < minimumRowNumber) {
    pOrETaskArchivedSheet_Database.insertRowsAfter(pOrETaskArchivedSheetMaxRow_Database, minimumRowNumber-pOrETaskArchivedSheetMaxRow_Database);
  }

  if (pOrETaskArchivedSheetMaxRow_Database < (cliOrEmpDataLength + pOrETaskArchivedSheetLastRow_Database)) {
    const additionalRow = (cliOrEmpDataLength + pOrETaskArchivedSheetLastRow_Database) - pOrETaskArchivedSheetMaxRow_Database;
    pOrETaskArchivedSheet_Database.insertRowsAfter(pOrETaskArchivedSheetMaxRow_Database, additionalRow+1);          
  }

  if (cliOrEmpDataLength > 0) {
    pOrETaskArchivedSheet_Database.getRange(pOrETaskArchivedSheetLastRow_Database+1, 1, cliOrEmpDataLength, numberOfColumn+1).setValues(completeCliOrEmpData);
  }  

  sourceFile.deleteSheet(cliOrEmpSheet);

}

function unarchiving(name, client_personnel) {

  // DECLARATION OF VARIABLES ----------------------------------------------------------------------------------

  let sourceFile;
  let numberOfColumn = 0;
  let databaseSheetName = "";
  let templateName = "";

  if (client_personnel.toUpperCase().trim() === "CLIENT") {
    sourceFile = productionFile();
    numberOfColumn = 14;
    databaseSheetName = "PRODUCTION-TASKS-ARCHIVED";
    templateName = "[CLIENT TEMPLATE]";
  } else if (client_personnel.toUpperCase().trim() === "PERSONNEL") {
    sourceFile = employeeFile();
    numberOfColumn = 12;
    databaseSheetName = "EMPLOYEE-TASKS-ARCHIVED";
    templateName = "[EMPLOYEE TEMPLATE]";
  }

  const minimumRowNumber = 12;
  const dFile = databaseFile();

  // ERROR HANDLING --------------------------------------------------------------------------------------------

  const pOrETaskArchivedSheet_Database = dFile.getSheetByName(databaseSheetName);
  if (!pOrETaskArchivedSheet_Database) {
    alert("MASSIVE ERROR!", databaseSheetName + " sheet is missing from the Database File. Please check the Database File if the sheet exists but with a different name of the sheet.\n\nYou may also reset the Database File to it's original settings. But be warned that archived data will be deleted at once.");
    return;
  }

  const pOrETaskArchivedSheetLastRow_Database = pOrETaskArchivedSheet_Database.getLastRow();
  if (pOrETaskArchivedSheetLastRow_Database < 7) {
    alert("Error:", "There are no archived data on the Database File - " + databaseSheetName + " Sheet. Please check on it and try again.");
    return;
  }

  // PULLING DATA FROM DATA BASE -------------------------------------------------------------------------------

  // ALL DATA PULLED -------------------|||
  const cliOrEmpAllArchivedData_Database = pOrETaskArchivedSheet_Database.getRange(7, 1, pOrETaskArchivedSheetLastRow_Database-6, numberOfColumn+1).getValues().filter(row => row[0] != "");
  if (cliOrEmpAllArchivedData_Database.length === 0) {
    alert("Error:", "There are no archived data on the Database File - " + databaseSheetName + " Sheet. Please check on it and try again.");
    return;
  } //Logger.log(cliOrEmpAllArchivedData_Database);

  // FILTERED DATA  ---------------------|||
  const cliOrEmpFilteredData_Database = cliOrEmpAllArchivedData_Database.filter(row => row[numberOfColumn] === name.toUpperCase());
  if (cliOrEmpFilteredData_Database.length === 0) {
    alert("Error:", "There are no archived data of the chosen "  + client_employee + ". Please look into it and try again.");
    return;
  } //Logger.log(cliOrEmpFilteredData_Database);

  // INPUT DATA --------------------------|||
  const readyInputData = cliOrEmpFilteredData_Database.map(row => row.slice(0, numberOfColumn)); //Logger.log(readyInputData);

  // NEW TRACKER CREATION ----------------|||
  const template = sourceFile.getSheetByName(templateName);
  const newSheet = template.copyTo(sourceFile);
  newSheet.showSheet();
  newSheet.setName(name.toUpperCase());
  newSheet.getRange("A1").setValue(name);

  // ADDING ROWS ON NEW TRACKER VALIDATION ------------------|||
  const newSheetMaxRow = newSheet.getMaxRows();
  if(newSheetMaxRow+5 < readyInputData.length+5) {
    newSheet.insertRowsAfter(newSheetMaxRow, (readyInputData.length+5)-(newSheetMaxRow+5));
  }
  
  // INPUTTING DATA ON NEW TRACKER --------------------------|||
  if (client_employee === "Client") {  
    const inputA = readyInputData.map(row => [row[1], row[2]]);
    const inputB = readyInputData.map(row => [row[6], row[7], row[8], row[9], row[10]]);
    const inputC = readyInputData.map(row => [row[13]]);

    newSheet.getRange(6, 2, readyInputData.length, 2).setValues(inputA);
    newSheet.getRange(6, 7, readyInputData.length, 5).setValues(inputB);
    newSheet.getRange(6, 14, readyInputData.length, 1).setValues(inputC);
  } else {
    const toputA = readyInputData.map(row => [row[0], row[1], row[2], row[3]]);
    const toputB = readyInputData.map(row => [row[8], row[9], row[10], row[11]]);

    newSheet.getRange(6, 1, readyInputData.length, 4).setValues(toputA);
    newSheet.getRange(6, 9, readyInputData.length, 4).setValues(toputB);
  }

  // REMAINING DATA ON THE DATABASE --------------------|||
  const remainingData = cliOrEmpAllArchivedData_Database.filter(row => row[numberOfColumn] != name.toUpperCase());
  pOrETaskArchivedSheet_Database.getRange(7, 1, pOrETaskArchivedSheetLastRow_Database-6, numberOfColumn+1).clearContent();
  
  const pOrETaskArchivedSheetMaxRow_Database = pOrETaskArchivedSheet_Database.getMaxRows();

  if (pOrETaskArchivedSheetMaxRow_Database < remainingData.length+6) {
    if (minimumRowNumber-1 < remainingData.length+6) {
      pOrETaskArchivedSheet_Database.insertRowsAfter(pOrETaskArchivedSheetMaxRow_Database, ((remainingData.length+6)-pOrETaskArchivedSheetMaxRow_Database)+1);
    } else {
      pOrETaskArchivedSheet_Database.insertRowsAfter(pOrETaskArchivedSheetMaxRow_Database, minimumRowNumber-pOrETaskArchivedSheetMaxRow_Database);
    }
  } else {
    if (minimumRowNumber-1 < remainingData.length+6) {
      pOrETaskArchivedSheet_Database.deleteRows(remainingData.length+8, pOrETaskArchivedSheetMaxRow_Database-(remainingData.length+7));
    } else {
      if (minimumRowNumber < pOrETaskArchivedSheetMaxRow_Database) {
        pOrETaskArchivedSheet_Database.deleteRows(minimumRowNumber+1, pOrETaskArchivedSheetMaxRow_Database-minimumRowNumber);
      } else if (minimumRowNumber > pOrETaskArchivedSheetMaxRow_Database) {
        pOrETaskArchivedSheet_Database.insertRowsAfter(pOrETaskArchivedSheetMaxRow_Database, minimumRowNumber-pOrETaskArchivedSheetMaxRow_Database);
      }
    }
  }

  if (remainingData.length > 0) {
    pOrETaskArchivedSheet_Database.getRange(7, 1, remainingData.length, numberOfColumn+1).setValues(remainingData);
  }

}

function deleting(name, client_personnel) {

  // DECLARATION OF VARIABLES -----------------------------------------------------------------

  let sourceFile;
  let numberOfColumn = 0;
  let databaseSheetName = "";
  let databaseDeletedSheet = "";

  if (client_personnel.toUpperCase().trim() === "CLIENT") {
    sourceFile = productionFile();
    numberOfColumn = 14;
    databaseSheetName = "PRODUCTION-TASKS-ARCHIVED";
    databaseDeletedSheet = "PRODUCTION-TASKS-DELETED";
  } else if (client_personnel.toUpperCase().trim() === "PERSONNEL") {
    sourceFile = employeeFile();
    numberOfColumn = 12;
    databaseSheetName = "EMPLOYEE-TASKS-ARCHIVED";
    databaseDeletedSheet = "EMPLOYEE-TASKS-DELETED";
  }

  const dFile = databaseFile();
  const pOrETaskArchivedSheet_Database = dFile.getSheetByName(databaseSheetName);
  const pOrETaskArchivedSheetLastRow_Database = pOrETaskArchivedSheet_Database.getLastRow();
  const pOrETaskArchivedSheetMaxRow_Database = pOrETaskArchivedSheet_Database.getMaxRows();
  const minimumRowNumber = 12;

  // VALIDATION OF EXISTENCE -----------------------------------------------------------

  const chosenTrackerSheet_SourceFile = sourceFile.getSheetByName(name.toUpperCase());

  let chosenCliOrEmpArchivedData_Database = [];

  try {
    chosenCliOrEmpArchivedData_Database = pOrETaskArchivedSheet_Database.getRange(7, 1, pOrETaskArchivedSheetLastRow_Database-6, numberOfColumn+1).getValues().filter(row => row[numberOfColumn] === name.toUpperCase());
  } catch {
    chosenCliOrEmpArchivedData_Database = [];
  }

  // VALIDATION OF DELETION DATABASE -----------------------------------------------------

  const chosenEmpOrProTaskSheet_Database = dFile.getSheetByName(databaseDeletedSheet);
  if (!chosenEmpOrProTaskSheet_Database) {
    alert("MASSIVE ERROR!", databaseDeletedSheet + " sheet is missing from the Database File. Please check the Database File if the sheet exists but with a different name of the sheet.\n\nYou may also reset the Database File to it's original settings. But be warned that archived data will be deleted at once.");
    return;
  }
  const chosenEmpOrProTaskSheetLastRow_Database = chosenEmpOrProTaskSheet_Database.getLastRow();
  const chosenEmpOrProTaskSheetMaxRow_Database = chosenEmpOrProTaskSheet_Database.getMaxRows();
  
  // ACTION TAKEN THROUGHT VALIDATION ----------------------------------------------------

  if (chosenTrackerSheet_SourceFile) {
    const chosenTrackerSheetLastRow_SourceFile = chosenTrackerSheet_SourceFile.getLastRow();
    let chosenCliOrEmpPartialData = [];
    try {
      chosenCliOrEmpPartialData = chosenTrackerSheet_SourceFile.getRange(6, 1, chosenTrackerSheetLastRow_SourceFile-5, numberOfColumn).getValues().filter(row => row[0] != "");
    } catch {
      chosenCliOrEmpPartialData = [];
    }

    if (chosenCliOrEmpPartialData.length > 0) {
      const chosenCliOrEmpCompleteData = chosenCliOrEmpPartialData.map(row => [...row, chosenTrackerSheet_SourceFile.getName().toUpperCase()]);

      if (chosenEmpOrProTaskSheetMaxRow_Database < minimumRowNumber) {
        chosenEmpOrProTaskSheet_Database.insertRowsAfter(chosenEmpOrProTaskSheetMaxRow_Database, minimumRowNumber-chosenEmpOrProTaskSheetMaxRow_Database);
      }

      if (chosenEmpOrProTaskSheetMaxRow_Database < (chosenCliOrEmpCompleteData.length + chosenEmpOrProTaskSheetLastRow_Database)) {
        const additionalRow = (chosenCliOrEmpCompleteData.length + chosenEmpOrProTaskSheetLastRow_Database) - chosenEmpOrProTaskSheetMaxRow_Database;
        chosenEmpOrProTaskSheet_Database.insertRowsAfter(chosenEmpOrProTaskSheetMaxRow_Database, additionalRow+1);          
      }

      if (chosenCliOrEmpCompleteData.length > 0) {
        chosenEmpOrProTaskSheet_Database.getRange(chosenEmpOrProTaskSheetLastRow_Database+1, 1, chosenCliOrEmpCompleteData.length, numberOfColumn+1).setValues(chosenCliOrEmpCompleteData);
      }  
    }
    
    sourceFile.deleteSheet(chosenTrackerSheet_SourceFile);
  }

  if (chosenCliOrEmpArchivedData_Database.length > 0) {
    if (chosenEmpOrProTaskSheetMaxRow_Database < minimumRowNumber) {
      chosenEmpOrProTaskSheet_Database.insertRowsAfter(chosenEmpOrProTaskSheetMaxRow_Database, minimumRowNumber-chosenEmpOrProTaskSheetMaxRow_Database);
    }

    if (chosenEmpOrProTaskSheetMaxRow_Database < (chosenCliOrEmpArchivedData_Database.length + chosenEmpOrProTaskSheetLastRow_Database)) {
      const additionalRow = (chosenCliOrEmpArchivedData_Database.length + chosenEmpOrProTaskSheetLastRow_Database) - chosenEmpOrProTaskSheetMaxRow_Database;
      chosenEmpOrProTaskSheet_Database.insertRowsAfter(chosenEmpOrProTaskSheetMaxRow_Database, additionalRow+1);          
    }

    if (chosenCliOrEmpArchivedData_Database.length > 0) {
      chosenEmpOrProTaskSheet_Database.getRange(chosenEmpOrProTaskSheetLastRow_Database+1, 1, chosenCliOrEmpArchivedData_Database.length, numberOfColumn+1).setValues(chosenCliOrEmpArchivedData_Database);
    }

    const remainingData = pOrETaskArchivedSheet_Database.getRange(7, 1, pOrETaskArchivedSheetLastRow_Database-6, numberOfColumn+1).getValues().filter(row => row[numberOfColumn] != name.toUpperCase());

    pOrETaskArchivedSheet_Database.getRange(7, 1, pOrETaskArchivedSheetLastRow_Database-6, numberOfColumn+1).clearContent();

    if (pOrETaskArchivedSheetMaxRow_Database < remainingData.length+6) {
      if (minimumRowNumber-1 < remainingData.length+6) {
        pOrETaskArchivedSheet_Database.insertRowsAfter(pOrETaskArchivedSheetMaxRow_Database, ((remainingData.length+6)-pOrETaskArchivedSheetMaxRow_Database)+1);
      } else {
        pOrETaskArchivedSheet_Database.insertRowsAfter(pOrETaskArchivedSheetMaxRow_Database, minimumRowNumber-pOrETaskArchivedSheetMaxRow_Database);
      }
    } else {
      if (minimumRowNumber-1 < remainingData.length+6) {
        pOrETaskArchivedSheet_Database.deleteRows(remainingData.length+8, pOrETaskArchivedSheetMaxRow_Database-(remainingData.length+7));
      } else {
        if (minimumRowNumber < pOrETaskArchivedSheetMaxRow_Database) {
          pOrETaskArchivedSheet_Database.deleteRows(minimumRowNumber+1, pOrETaskArchivedSheetMaxRow_Database-minimumRowNumber);
        } else if (minimumRowNumber > pOrETaskArchivedSheetMaxRow_Database) {
          pOrETaskArchivedSheet_Database.insertRowsAfter(pOrETaskArchivedSheetMaxRow_Database, minimumRowNumber-pOrETaskArchivedSheetMaxRow_Database);
        }
      }
    }

    if (remainingData.length > 0) {
      pOrETaskArchivedSheet_Database.getRange(7, 1, remainingData.length, numberOfColumn+1).setValues(remainingData);
    }
  }
  
}

function databaseUpdate_ClientOrEmployee(client_personnel) {

  let sourceFile;
  let numberOfColumn = 0;
  let startColumn = 0;
  let databaseSheetName = "";

  if (client_personnel.toUpperCase().trim() === "CLIENT") {
    sourceFile = productionFile();
    numberOfColumn = 14;
    startColumn = 2
    databaseSheetName = "PRODUCTION-TASKS";
  } else if (client_personnel.toUpperCase().trim() === "PERSONNEL") {
    sourceFile = employeeFile();
    numberOfColumn = 12;
    startColumn = 14;
    databaseSheetName = "EMPLOYEE-TASKS"
  }

  const dFile = databaseFile();
  
  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const main = activeFile.getSheetByName("MAIN DASHBOARD");
  const lastRow = main.getLastRow();
  let cliOrEmp = [];

  try {
    cliOrEmp = main.getRange(9, startColumn, lastRow-8, 3).getValues();
  } catch {
    cliOrEmp = [];
  }

  // PULL ALL DATA FROM CLIENT OR EMPLOYEE FILE -------------------------------------------------------------

  const allCliOrEmp = cliOrEmp.map(row => row[0]).filter(String);
  
  if (!(allCliOrEmp.length > 0)) {
    alert("Error:", "There currently no listed " + client_employee + "s available. Please insert " + client_employee + "s first and try again.");
    return;
  }
  
  let allCliOrEmpData = []

  for (let i = 0; i < allCliOrEmp.length; i++) {
    const cliOrEmpSheet = sourceFile.getSheetByName(allCliOrEmp[i].toUpperCase());
    if (!cliOrEmpSheet) continue;

    const cliOrEmpSheetLastRow = cliOrEmpSheet.getLastRow();
    if (cliOrEmpSheetLastRow < 6) continue;

    const partialCliOrEmpData = cliOrEmpSheet.getRange(6, 1, cliOrEmpSheetLastRow-5, numberOfColumn).getValues().filter(row => row[0] != "");
    const completeCliOrEmpData = partialCliOrEmpData.map(row => [...row, cliOrEmpSheet.getName().toUpperCase()]);

    allCliOrEmpData.push(...completeCliOrEmpData);

  }

  const cliOrEmpTasksSheet_Database = dFile.getSheetByName(databaseSheetName);

  if (!cliOrEmpTasksSheet_Database) {
    alert("MASSIVE ERROR!", databaseSheetName + " sheet is missing from the Database File. Please check the Database File if the sheet exists but with a different name of the sheet.\n\nYou may also reset the Database File to it's original settings. But be warned that archived data will be deleted at once.");
    return;
  }

  const cliOrEmpTasksSheetLastRow_Database = cliOrEmpTasksSheet_Database.getLastRow();

  if (cliOrEmpTasksSheetLastRow_Database > 6) {
    cliOrEmpTasksSheet_Database.getRange(7, 1, cliOrEmpTasksSheetLastRow_Database-6, numberOfColumn+1).clearContent();
  }

  const cliOrEmpTasksSheetMaxRows_Database = cliOrEmpTasksSheet_Database.getMaxRows();
  if (allCliOrEmpData.length > (cliOrEmpTasksSheetMaxRows_Database-6)) {
    const additionalRows = allCliOrEmpData.length - (cliOrEmpTasksSheetMaxRows_Database - 6);
    cliOrEmpTasksSheet_Database.insertRowsAfter(7, additionalRows);
  }

  if (allCliOrEmpData.length > 0) {
    cliOrEmpTasksSheet_Database.getRange(7, 1, allCliOrEmpData.length, numberOfColumn+1).setValues(allCliOrEmpData);
  }

}

function inserting(name, client_personnel) {

  let sourceFile;
  let templateName = "";

  if (client_personnel.toUpperCase().trim() === "CLIENT") {
    sourceFile = productionFile();
    templateName = "[CLIENT TEMPLATE]";
  } else if (client_personnel.toUpperCase().trim() === "PERSONNEL") {
    sourceFile = employeeFile();
    templateName = "[EMPLOYEE TEMPLATE]";
  }

  const template = sourceFile.getSheetByName(templateName);
  const newSheet = template.copyTo(sourceFile);
  newSheet.showSheet();
  newSheet.setName(name.toUpperCase());
  newSheet.getRange("A1").setValue(name);

}

// ============================================================================================= //



// HELPER FUNCTIONS - HISTORICAL RECORDS ======================================================= //

function historicalRecord(details, client_personnel, type) {
  
  // NOTE FOR THE PARAMETERS ================================================================ //
  // > details: all details required presented using array
  // > client_employee: use "Client" or "Personnel"
  // > type: use "statusChange" or "rateChange" or "employmentChange" or "revisionChange" or "regularChange"
  // ======================================================================================== //

  // DETAILS INSTRUCTION ==================================================================== //
  // > statusHis: [name, newLifecycle, status]
  // > rateHis: [name, newLifecycle, rate-type, currency, amount-A, amount-B]
  // > employmentHis: [name, newLifecycle, employment-type]
  // > revisionHis: [name, newLifecycle, currency, amaount-A, amount-B]
  // > regularHis: [name, newLifecycle, rate-type, currency, amount-A, amount-B]
  // > clientAcquisitionHis: [name, newLifecycle, status]
  // > personnelHis: [name, newLifecycle, personnelType, department, position]
  // > contactInformationHis: [name, newLifecycle, phoneNumber, emailAddress]
  // > linkHis: [name, newLifecycle, assetLink, briefingLink, deliverableLink]
  // ======================================================================================== //

  const dFile = databaseFile();

  let sheetName_Database = "";
  let columnNumber = 0;
  let numberOfColumn = 0;

  const client_personnelUpper = client_personnel.toUpperCase();

  switch (type) {

    case "statusHis":
          sheetName_Database = "STATUS-HISTORY";
          numberOfColumn = 4;
          if (client_personnelUpper === "CLIENT") {
            columnNumber = 1;
          } else if (client_personnelUpper === "PERSONNEL") {
            columnNumber = 5;
          }
          break;
          
    case "rateHis":
          sheetName_Database = "RATE-HISTORY";
          numberOfColumn = 7;
          if (client_personnelUpper === "CLIENT") {
            columnNumber = 1;
          } else if (client_personnelUpper === "PERSONNEL") {
            columnNumber = 8;
          }
          break;

    case "employmentHis":
          sheetName_Database = "EMPLOYMENT-HISTORY";
          numberOfColumn = 4;
          columnNumber = 1;
          break;

    case "revisionHis":
          sheetName_Database = "REVISION-HISTORY";
          numberOfColumn = 6;
          columnNumber = 1;
          break;

    case "regularHis":
          sheetName_Database = "REGULAR-EMPLOYEES-HISTORY";
          numberOfColumn = 7;
          columnNumber = 1;
          break;

    case "clientAcquisitionHis":
          sheetName_Database = "CLIENT-ACQUISITION-HISTORY";
          numberOfColumn = 4;
          columnNumber = 1;
          break

    case "personnelHis":
          sheetName_Database = "PERSONNEL-HISTORY";
          numberOfColumn = 6;
          columnNumber = 1;
          break;

    case "contactInformationHis":
          sheetName_Database = "CONTACT-INFO-HISTORY";
          numberOfColumn = 5;
          columnNumber = 1;
          break;

    case "linkHis":
          sheetName_Database = "LINK-HISTORY";
          numberOfColumn = 6;
          columnNumber = 1;   
          break;                                    

    default:
          alertDialog("errorUI", "Function Name: historicalRecord()\nParameter Name: type\nParameter Validation: switch-case\nDescription: range parameter option is non-existent.", "Function Validation Error")
          throw new Error();

  } Logger.log(sheetName_Database);

  const pulledSheet_Database = dFile.getSheetByName(sheetName_Database);
  const pulledSheetLastRow_Database = pulledSheet_Database.getLastRow();

  if (!pulledSheet_Database) {
    alertDialog("errorUI", `The "${sheetName_Database}" sheet was not found in the Database File.\nVerify its name or reset the Database File to restore the original setting configuration.\n\WARNING: resetting will permanently delete all archived data.`, "Database Configuration Error");
    throw new Error();
  }

  tableRowAdjustment(1, "add", sheetName_Database);

  let allOfExistingRecord = [];
  let startingRowInput = 0;
  try {
    allOfExistingRecord = pulledSheet_Database.getRange(7, columnNumber, pulledSheetLastRow_Database - 6, numberOfColumn).getValues().filter(row => row.some(value => value !== ""));
  } catch {
    allOfExistingRecord = [];
  } Logger.log(allOfExistingRecord);

  const today = new Date();
  today.setHours(0, 0, 0, 0);
  allOfExistingRecord.push([...details, today]);

  if (pulledSheetLastRow_Database > 6) {
    pulledSheet_Database.getRange(7, columnNumber, pulledSheetLastRow_Database - 6, details.length + 1).clearContent(); 
  }
  pulledSheet_Database.getRange(7, columnNumber, allOfExistingRecord.length, details.length + 1).setValues(allOfExistingRecord);

} // FULLY COMPLETE - PARAMETERS CHANGED, ADJUST THE FUNCTIONS THT USED THIS FUNCTION

function historicalRecords(details, client_personnels, types) {

  // NOTE FOR THE PARAMETERS ================================================================ //
  // > details: all details required presented using array
  // > client_employee: use "Client" or "Employee"
  // > type: use "statusChange" or "rateChange" or "employmentChange" or "revisionChange" or "regularChange"
  // ======================================================================================== //

  // DETAILS INSTRUCTION ==================================================================== //
  // > statusHis: [name, newLifecycle, status]
  // > rateHis: [name, newLifecycle, rate-type, currency, amount-A, amount-B]
  // > employmentHis: [name, newLifecycle, employment-type]
  // > revisionHis: [name, newLifecycle, currency, amaount-A, amount-B]
  // > regularHis: [name, newLifecycle, rate-type, currency, amount-A, amount-B]
  // > clientAcquisitionHis: [name, newLifecycle, status]
  // > personnelHis: [name, newLifecycle, personnelType, department, position]
  // > contactInformationHis: [name, newLifecycle, phoneNumber, emailAddress]
  // > linkHis: [name, newLifecycle, assetLink, briefingLink, deliverableLink]
  // ======================================================================================== //

  // ADDITIONAL NOTE ======================================================================== //
  // Parameter types and details must always be an array.
  // ======================================================================================== //

  if (Array.isArray(details)) {
    if (details.length < 2) {
      alertDialog("errorUI", "Function Name: historicalRecords()\nParameter Name: details\nParameter Validation: if-else\nDescription: range parameter should be at least two.", "Function Validation Error");
      throw new Error();
    }
  } else {
    alertDialog("errorUI", "Function Name: historicalRecords()\nParameter Name: details\nParameter Validation: if-else\nDescription: parameter details should be an array.", "Function Validation Error");
    throw new Error();
  }

  let isClient_PersonnelArray = false;
  if (Array.isArray(client_personnels)) {
    if (client_personnels.length < 2) {
      alertDialog("errorUI", "Function Name: historicalRecords()\nParameter Name: client_personnels\nParameter Validation: if-else\nDescription: range parameter should be at least two.", "Function Validation Error");
      throw new Error();
    }
    isClient_PersonnelArray = true;
  }

  if (Array.isArray(types)) {
    if (types.length < 2) {
      alertDialog("errorUI", "Function Name: historicalRecords()\nParameter Name: types\nParameter Validation: if-else\nDescription: range parameter should be at least two.", "Function Validation Error");
      throw new Error();
    }
  } else {
    alertDialog("errorUI", "Function Name: historicalRecords()\nParameter Name: types\nParameter Validation: if-else\nDescription: parameter types should be an array.", "Function Validation Error");
    throw new Error();
  }

  if (isClient_PersonnelArray === true) {
    if (!(details.length === client_personnels.length && client_personnels.length === types.length)) {
      alertDialog("errorUI", "Function Name: historicalRecords()\nParameter Name: details & client_ppersonnels & types\nParameter Validation: if-else\nDescription: length of parameters are not equal with each other.", "Function Validation Error");
      throw new Error();
    }
  } else {
    if (details.length !== types.length) {
      alertDialog("errorUI", "Function Name: historicalRecords()\nParameter Name: details & types\nParameter Validation: if-else\nDescription: length of parameters are not equal with each other.", "Function Validation Error");
      throw new Error();
    }
  }

  const dFile = databaseFile();

  for (let i = 0; i < types.length; i++) {

    let sheetName_Database = "";
    let columnNumber = 0;
    let numberOfColumn = 0;

    let client_personnelsParameter;
    if (typeof client_personnels === "string") {
      client_personnelsParameter = client_personnels;
    } else {
      client_personnelsParameter = client_personnels[i];
    }

    switch (types[i]) {

      case "statusHis":
            sheetName_Database = "STATUS-HISTORY";
            numberOfColumn = 4;
            if (client_personnelsParameter.toUpperCase() === "CLIENT") {
              columnNumber = 1;
            } else if (client_personnelsParameter.toUpperCase() === "PERSONNEL") {
              columnNumber = 5;
            }
            break;
          
      case "rateHis":
            sheetName_Database = "RATE-HISTORY";
            numberOfColumn = 7;
            if (client_personnelsParameter.toUpperCase() === "CLIENT") {
              columnNumber = 1;
            } else if (client_personnelsParameter.toUpperCase() === "PERSONNEL") {
              columnNumber = 8;
            }
            break;

      case "employmentHis":
            sheetName_Database = "EMPLOYMENT-HISTORY";
            numberOfColumn = 4;
            columnNumber = 1;
            break;

      case "revisionHis":
            sheetName_Database = "REVISION-HISTORY";
            numberOfColumn = 6;
            columnNumber = 1;
            break;

      case "regularHis":
            sheetName_Database = "REGULAR-EMPLOYEES-HISTORY";
            numberOfColumn = 7;
            columnNumber = 1;
            break;

      case "clientAcquisitionHis":
            sheetName_Database = "CLIENT-ACQUISITION-HISTORY";
            numberOfColumn = 4;
            columnNumber = 1;
            break;

      case "personnelHis":
            sheetName_Database = "PERSONNEL-HISTORY";
            numberOfColumn = 6;
            columnNumber = 1;
            break;

      case "contactInformationHis":
            sheetName_Database = "CONTACT-INFO-HISTORY";
            numberOfColumn = 5;
            columnNumber = 1;
            break;

      case "linkHis":
            sheetName_Database = "LINK-HISTORY";
            numberOfColumn = 6;
            columnNumber = 1;   
            break;                                    

      default:
            alertDialog("errorUI", "Function Name: historicalRecords()\nParameter Name: types\nParameter Validation: switch-case\nDescription: range parameter option is non-existent.", "Function Validation Error")
            throw new Error();

    }

    const databaseSheet = dFile.getSheetByName(sheetName_Database);

    if (!databaseSheet) {
      alertDialog("errorUI", `The "${sheetName_Database}" sheet was not found in the Database File.\nVerify its name or reset the Database File to restore the original setting configuration.\n\WARNING: resetting will permanently delete all archived data.`, "Database Configuration Error");
      throw new Error();
    }

    tableRowAdjustment(1, "add", sheetName_Database);

    let inputRowNumber = 0;
    if (databaseSheet.getLastRow() >= 7) {
      const existingData = databaseSheet.getRange(7, columnNumber, databaseSheet.getLastRow() - 6, numberOfColumn).getValues().filter(row => row[0] !== "").length;
      inputRowNumber = existingData + 7;
    } else {
      inputRowNumber = 7;
    }

    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const inputValues = [...details[i], today];

    databaseSheet.getRange(inputRowNumber, columnNumber, 1, numberOfColumn).setValues([inputValues]);

  }

}

function previousHistoricalRecord(name, client_personnel, type, ranges) {

  // NOTE FOR THE PARAMETERS ================================================================ //
  // > name: the name of the client or employee or use "all"
  // > client_employee: use "Client" or "Employee"
  // > type: use "statusChange" or "rateChange" or "employmentChange" or "revisionChange" or "regularChange"
  // > range: use "complete" or "latestRow" or "latestLifecycle" or "latestStatus"
  // ======================================================================================== //

  const dFile = databaseFile();

  let sheetName_Database = "";
  let columnNumber = 0;
  let numberOfColumn = 0;

  switch (type) {

    case "statusHis":
          sheetName_Database = "STATUS-HISTORY";
          numberOfColumn = 4;
          if (client_personnel.toUpperCase() === "CLIENT") {
            columnNumber = 1;
          } else if (client_personnel.toUpperCase() === "PERSONNEL") {
            columnNumber = 5;
          }
          break;
          
    case "rateHis":
          sheetName_Database = "RATE-HISTORY";
          numberOfColumn = 7;
          if (client_personnel.toUpperCase() === "CLIENT") {
            columnNumber = 1;
          } else if (client_personnel.toUpperCase() === "PERSONNEL") {
            columnNumber = 8;
          }
          break;

    case "employmentHis":
          sheetName_Database = "EMPLOYMENT-HISTORY";
          columnNumber = 1;
          numberOfColumn = 4;
          break;

    case "revisionHis":
          sheetName_Database = "REVISION-HISTORY";
          columnNumber = 1;
          numberOfColumn = 6;
          break;

    case "regularHis":
          sheetName_Database = "REGULAR-EMPLOYEES-HISTORY";
          columnNumber = 1;
          numberOfColumn = 7;
          break;   

    case "clientAcquisitionHis":
          sheetName_Database = "CLIENT-ACQUISITION-HISTORY";
          numberOfColumn = 4;
          columnNumber = 1;
          break;

    case "personnelHis":
          sheetName_Database = "PERSONNEL-HISTORY";
          numberOfColumn = 6;
          columnNumber = 1;
          break;

    case "contactInformationHis":
          sheetName_Database = "CONTACT-INFO-HISTORY";
          numberOfColumn = 5;
          columnNumber = 1;   
          break;

    case "linkHis":
          sheetName_Database = "LINK-HISTORY";
          numberOfColumn = 6;
          columnNumber = 1;   
          break;                 

    default:
          alertDialog("errorUI", "Function Name: previousHistoricalRecord()\nParameter Name: type\nParameter Validation: switch-case\nDescription: range parameter option is non-existent", "Function Validation Error");
          throw new Error();

  }

  const whichSheet_Database = dFile.getSheetByName(sheetName_Database);

  if (!whichSheet_Database) {
    alertDialog("errorUI", `The "${sheetName_Database}" sheet was not found in the Database File.\nVerify its name or reset the Database File to restore the original setting configuration.\n\WARNING: resetting will permanently delete all archived data.`, "Database Configuration Error");
    throw new Error();
  }

  const whichSheetLastRow_Database = whichSheet_Database.getLastRow();
  let historicalData = [];
  try {
    historicalData = whichSheet_Database.getRange(7, columnNumber, whichSheetLastRow_Database-6, numberOfColumn).getValues();
  } catch {
    historicalData = [];
  }

  if (historicalData.length > 0) {

    if (name === "all") {
     
      return historicalData;

    } else {

      const filteredData = historicalData.filter(row => row[0].toUpperCase() === name.toUpperCase());

      if (filteredData.length > 0) {

        switch (ranges) {

          case "complete":
            return filteredData;

          case "latestRow":
            const latestRow = filteredData.reduce((latestRow, currentRow) => currentRow[numberOfColumn-1] >= latestRow[numberOfColumn-1] ? currentRow : latestRow);
            return latestRow;

          case "latestLifecycle":
            const latestLifecycle = filteredData.reduce((latestRow, currentRow) => currentRow[numberOfColumn-1] >= latestRow[numberOfColumn-1] ? currentRow : latestRow);
            return latestLifecycle[1];

          case "latestStatus":
            if (type === "revisionHis" || type === "personnelHis" || type === "contactInformationHis" || type === "linkHis") {
              alertDialog("errorUI", "Function Name: previousHistoricalRecord()\nParameter Name: range\nParameter Validation: switch-case\nDescription: range parameter \"latestStatus\" is not applicable", "Function Validation Error");
              return;
            } else {
              const latestStatus = filteredData.reduce((latestRow, currentRow) => currentRow[numberOfColumn-1] >= latestRow[numberOfColumn-1] ? currentRow : latestRow);
              return latestStatus[2];
            }

          default:
            alertDialog("errorUI", "Function Name: previousHistoricalRecord()\nParameter Name: range\nParameter Validation: switch-case\nDescription: range parameter option is non-existent", "Function Validation Error");
            throw new Error();

        }

      } else {

        return filteredData;

      }

    }

  } else {

    return historicalData;

  }

} // FULLY COMPLETE - PARAMETERS CHANGED, ADJUST THE FUNCTIONS THT USED THIS FUNCTION

function previousHistoricalRecords(names, client_personnels, types, ranges) {

  const parameters = [names, client_personnels, types, ranges];
  let numberOfIteration = 1;

  let arrayParameters = [];

  for (let i = 0; i < parameters.length; i++) {
    if (Array.isArray(parameters[i])) {
      arrayParameters.push(parameters[i]);
      numberOfIteration = parameters[i].length;
    } else if (typeof parameters[i] !== "string") {
      alertDialog("errorUI", "Function Name: previousHistoricalRecords()\nDescription: one of the parameters is neither an array or string.", "Function Validation Error");
      throw new Error();
    }
  }

  let allArrayEqual = true;
  for (let i = 0; i < arrayParameters.length - 1; i++) {
    if (arrayParameters[i].length !== arrayParameters[i + 1].length) {
      allArrayEqual = false;
      break;
    }
  }
  if (!allArrayEqual) {
    alertDialog("errorUI", "Function Name: previousHistoricalRecords()\nParameter Name: details & types\nParameter Validation: if-else\nDescription: length of parameters are not equal with each other.", "Function Validation Error");
    throw new Error();
  }

  const dFile = databaseFile();
  let returnValues = [];

  for (let i = 0; i < numberOfIteration; i++) {

    let sheetName_Database = "";
    let columnNumber = 0;
    let numberOfColumn = 0;

    let namesParameter;
    if (typeof names === "string") {
      namesParameter = names;
    } else {
      namesParameter = names[i];
    }

    let client_personnelsParameter;
    if (typeof client_personnels === "string") {
      client_personnelsParameter = client_personnels;
    } else {
      client_personnelsParameter = client_personnels[i];
    }

    let typesParameter;
    if (typeof types === "string") {
      typesParameter = types;
    } else {
      typesParameter = types[i];
    }

    let rangesParameter;
    if (typeof ranges === "string") {
      rangesParameter = ranges;
    } else {
      rangesParameter = ranges[i];
    }

    switch (typesParameter) {

      case "statusHis":
            sheetName_Database = "STATUS-HISTORY";
            numberOfColumn = 4;
            if (client_personnelsParameter.toUpperCase() === "CLIENT") {
              columnNumber = 1;
            } else if (client_personnelsParameter.toUpperCase() === "PERSONNEL") {
              columnNumber = 5;
            }
            break;
          
      case "rateHis":
            sheetName_Database = "RATE-HISTORY";
            numberOfColumn = 7;
            if (client_personnelsParameter.toUpperCase() === "CLIENT") {
              columnNumber = 1;
            } else if (client_personnelsParameter.toUpperCase() === "PERSONNEL") {
              columnNumber = 8;
            }
            break;

      case "employmentHis":
            sheetName_Database = "EMPLOYMENT-HISTORY";
            columnNumber = 1;
            numberOfColumn = 4;
            break;

      case "revisionHis":
            sheetName_Database = "REVISION-HISTORY";
            columnNumber = 1;
            numberOfColumn = 6;
            break;

      case "regularHis":
            sheetName_Database = "REGULAR-EMPLOYEES-HISTORY";
            columnNumber = 1;
            numberOfColumn = 7;
            break;   

      case "clientAcquisitionHis":
            sheetName_Database = "CLIENT-ACQUISITION-HISTORY";
            numberOfColumn = 4;
            columnNumber = 1;
            break;

      case "personnelHis":
            sheetName_Database = "PERSONNEL-HISTORY";
            numberOfColumn = 6;
            columnNumber = 1;
            break;

      case "contactInformationHis":
            sheetName_Database = "CONTACT-INFO-HISTORY";
            numberOfColumn = 5;
            columnNumber = 1;   
            break;

      case "linkHis":
            sheetName_Database = "LINK-HISTORY";
            numberOfColumn = 6;
            columnNumber = 1;   
            break;            

      default:
            alertDialog("errorUI", "Function Name: previousHistoricalRecords()\nParameter Name: type\nParameter Validation: switch-case\nDescription: range parameter option is non-existent", "Function Validation Error");
            throw new Error();

    }

    const whichSheet_Database = dFile.getSheetByName(sheetName_Database);

    if (!whichSheet_Database) {
      alertDialog("errorUI", `The "${sheetName_Database}" sheet was not found in the Database File.\nVerify its name or reset the Database File to restore the original setting configuration.\n\WARNING: resetting will permanently delete all archived data.`, "Database Configuration Error");
      throw new Error();
    }

    const whichSheetLastRow_Database = whichSheet_Database.getLastRow();
    let historicalData = [];
    try {
      historicalData = whichSheet_Database.getRange(7, columnNumber, whichSheetLastRow_Database-6, numberOfColumn).getValues();
    } catch {
      historicalData = [];
    }

    if (historicalData.length > 0) {

      if (namesParameter === "all") {
     
        returnValues.push(historicalData);

      } else {

        const filteredData = historicalData.filter(row => row[0].toUpperCase() === namesParameter.toUpperCase());

        if (filteredData.length > 0) {

          switch (rangesParameter) {

            case "complete":
              returnValues.push(filteredData);
              break;

            case "latestRow":
              const latestRow = filteredData.reduce((latestRow, currentRow) => currentRow[numberOfColumn-1] >= latestRow[numberOfColumn-1] ? currentRow : latestRow);
              returnValues.push(latestRow);
              break;

            case "latestLifecycle":
              const latestLifecycle = filteredData.reduce((latestRow, currentRow) => currentRow[numberOfColumn-1] >= latestRow[numberOfColumn-1] ? currentRow : latestRow);
              returnValues.push(latestLifecycle[1]);
              break;

            case "latestStatus":
              if (typesParameter === "revisionHis" || typesParameter === "personnelHis" || typesParameter === "contactInformationHis" || typesParameter === "linkHis") {
                alertDialog("errorUI", "Function Name: previousHistoricalRecords()\nParameter Name: range\nParameter Validation: switch-case\nDescription: range parameter \"latestStatus\" is not applicable", "Function Validation Error");
                throw new Error();
              } else {
                const latestStatus = filteredData.reduce((latestRow, currentRow) => currentRow[numberOfColumn-1] >= latestRow[numberOfColumn-1] ? currentRow : latestRow);
                returnValues.push(latestStatus[2]);
              }
              break;

            default:
              alertDialog("errorUI", "Function Name: previousHistoricalRecords()\nParameter Name: range\nParameter Validation: switch-case\nDescription: range parameter option is non-existent", "Function Validation Error");
              throw new Error();

          }

        } else {

          returnValues.push(filteredData);

        }

      }

    } else {

      returnValues.push(historicalData);

    }

  }

  return returnValues;

} // FULLY COMPLETE - PARAMETERS CHANGED, ADJUST THE FUNCTIONS THT USED THIS FUNCTION

// ============================================================================================= //



// HELPER FUNCTIONS - SHEET ADJUSTMENTS ======================================================== //

function tableRowAdjustment(detailLength, add_minus, sheetName) {

  const sheet = databaseFile().getSheetByName(sheetName);

  if (!sheet) {
    alertDialog("errorUI", `The "${sheetName}" sheet was not found in the Database File.\nVerify its name or reset the Database File to restore the original setting configuration.\n\WARNING: resetting will permanently delete all archived data.`, "Database Configuration Error");
    return;
  }

  const minimumRow = 46;
  const titleRows = 6;
  const blankRows = 1;

  const currentDataRows = sheet.getLastRow() - titleRows;
  const currentTotalRows = sheet.getMaxRows();

  let requiredDataRows = 0;
  if (add_minus === "add") {
    requiredDataRows = currentDataRows + detailLength;
  } else if (add_minus === "minus") {
    requiredDataRows = currentDataRows - detailLength;
  } else {
    alertDialog("errorUI", "Function Name: tableRowAdjustment()\nParameter Name: add_minus\nParameter Validation: if-else\nDescription: add_minus parameter should not be blank and either \"add\" or \"minus\"", "Function Validation Error");
    return;
  }
  const requiredTotalRows = Math.max(minimumRow, titleRows + requiredDataRows + blankRows);

  if (requiredTotalRows > currentTotalRows) {
    sheet.insertRowsAfter(currentTotalRows, requiredTotalRows - currentTotalRows);
  } else if (requiredTotalRows < currentTotalRows) {
    sheet.deleteRows(requiredTotalRows + 1, currentTotalRows - requiredTotalRows);
  }

  if (add_minus === "add") {
    if (currentDataRows > 0) {
      return currentDataRows + titleRows + 1;
    } else {
      return 7;
    }
  }

} // FULLY COMPLETE

// ============================================================================================= //



// HELPER FUNCTIONS - HTML DIALOGS ============================================================= //

function dialogOpener(fileName, title, width, height) {

  const html = HtmlService.createHtmlOutputFromFile(fileName).setWidth(width).setHeight(height);
  SpreadsheetApp.getUi().showModalDialog(html, title);

}

// ============================================================================================= //




