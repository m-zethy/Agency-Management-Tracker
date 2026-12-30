function changeDetailsClients() {
  const html = HtmlService.createHtmlOutputFromFile("ChangeClientDetails");
  SpreadsheetApp.getUi().showModalDialog(html.setHeight(350).setWidth(500), "Changing Client Details");
}
function changingClientDetails(name, status, assetLink, briefingLink, deliverableLink) {

  let changesMade = [false, false];

  // PULLING FILES ----- //
  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const dFile = databaseFile();

  // PULLING SHEETS ----- //
  const cDashboard = activeFile.getSheetByName("CLIENT DASHBOARD");
  const cSettings = dFile.getSheetByName("CLIENT-SETTINGS");

  // VALIDATING EXISTENSE OF SHEETS ----- //
  if (!cDashboard || !cSettings) {
    if (!cDashboard && cSettings) {
      throw new Error(
      'The "CLIENT DASHBOARD" sheet is missing from your Master Dashboard file. ' +
      'Please use the Refresh option to restore the file\'s settings. ' +
      'If the issue persists, you may use Reset; however, this may overwrite or modify existing changes.');
    } else if (cDashboard && !cSettings) {
      throw new Error(
      'The "CLIENT-SEETINGS" sheet is missing from your Database file. ' +
      'Please use the Refresh option to restore the file\'s settings. ' +
      'If the issue persists, you may use Reset; however, this may overwrite or modify existing changes.');
    } else {
      throw new Error(
      'The "CLIENT DASHBOARD" sheet and "CLIENT-SETTINGS" sheet is missing from your Master Dashboard and Database file. ' +
      'Please use the Refresh option to restore the file\'s settings. ' +
      'If the issue persists, you may use Reset; however, this may overwrite or modify existing changes.');
    }
  }  

  // VALIDATING IF ANY CLIENTS EXISTS ----- //
  const clients = getClients().map(row => row[0]);
  if (clients.length < 1) {
    throw new Error("There are no listed Clients. Please insert a Client and try again.");
  }

  // VALIDATING EXISTENCE OF SPECIFIC CLIENT ----- //
  let clientNumber = -1;  
  for (let i = 0; i < clients.length; i++) {
    if (clients[i].toUpperCase() != name.toUpperCase()) continue;
    clientNumber = i+1;
    break;
  }
  if (clientNumber === -1) {
    throw new Error("Client chosen doesn't exists on the Client list. Please try again.");
  }

  // ACTION TO TAKE IF STATUS EXISTS ----- //
  if (status) {

    // PULLING EXISTING DATA --- //
    const preStaDasUpper = String(cDashboard.getRange(clientNumber + 8, 4).getValue()).toUpperCase().trim();
    const previousData = previousHistoricalRecord(name, "Client", "statusHis", "latestRow");
    const previousStatusDatabase = previousData[2];
    const previousLifecycleUpper = String(previousData[1]).toUpperCase().trim();

    // UPPERCASE DATA --- //
    const preStaDatUpper = String(previousStatusDatabase).toUpperCase().trim();
    const newStaUpper = String(status).toUpperCase().trim();

    // VALIDATING FOR DIFFERENCES --- //
    if (preStaDasUpper !== preStaDatUpper) {
      cDashboard.getRange(clientNumber + 8, 4).setValue(previousStatusDatabase);
      SpreadsheetApp.flush();
    }

    // VALIDATING FOR DUPLICATION --- //
    if (preStaDatUpper === newStaUpper) {
      throw new Error("The updated status is the same as the current status. Please try again.");
    }

    // DELETION ACTION --- //
    if (newStaUpper === "DELETED") {
      statusDeleted(name, "client");
      return "Client status was updated to \"Deleted\" successfully. Trackers have been removed and details have been recorded.";
    }

    // FORMING NEW LIFECYCLE --- //
    let newLifecycle = "";
    if (!previousLifecycleUpper) {
      throw new Error("This Client has no record from the database. Please use Insert New Client to create a new client.");
    } else if (previousLifecycleUpper === "ACTIVATED" || previousLifecycleUpper === "ADJUSTED" || previousLifecycleUpper === "REACTIVATED") {
      if (newStaUpper === "DELETED") {
        newLifecycle = "Deleted";
      } else {
        newLifecycle = "Adjusted";
      }
    } else if (previousLifecycleUpper === "DELETED") {
      throw new Error("This particular Client has been deleted. There are no existing data to be recovered. Insert a new tracker to activate this particular Client.");
    }

    // FORMING NEW STATUS --- //
    if (newStaUpper === "ACTIVE") {
      if (preStaDatUpper === "ARCHIVED") {
        unarchiving(name, "Client");
      } else if (preStaDatUpper === "DELETED") {
        throw new Error("This particular Client has been deleted. There are no existing data to be recovered. Insert a new tracker to activate this particular Client.");
      }
    } else if (newStaUpper === "ARCHIVED") {
      if (preStaDatUpper === "ACTIVE") {
        archiving(name, "Client");
      } else if (preStaDatUpper === "DELETED") {
        throw new Error("This particular Client has been deleted. There are no existing data to be archived.");
      } else if (preStaDatUpper === "PAUSED") {
        archiving(name, "Client");
      }
    } else if (newStaUpper === "DELETED") {
      deleting(name, "Client");
    } else if (newStaUpper === "PAUSED") {
      if (preStaDatUpper === "ARCHIVED") {
        unarchiving(name, "Client");
      } else if (preStaDatUpper === "DELETED") {
        throw new Error("This particular Client has been deleted. There are no existing data to be recovered. Insert a new tracker to activate this particular Client.");
      }
    }

    // INPUTTING NEW CHANGE --- //
    cDashboard.getRange(clientNumber + 8, 4).setValue(status);
    cSettings.getRange(clientNumber + 6, 2).setValue(status);
    historicalRecord([name, newLifecycle, status], "client", "statusHis");

    changesMade[0] = true;

  }

  // ACTION TO TAKE IF LINKS EXISTS ----- //
  if (assetLink || briefingLink || deliverableLink) {

    // PULLING EXISTING DATA --- //
    const previousLinksDashboard = cDashboard.getRange(clientNumber + 8, 11, 1, 3).getValues().flat();
    const preAssLinkDashboard = previousLinksDashboard[0];
    const preBriLinkDashboard = previousLinksDashboard[1];
    const preDelLinkDashboard = previousLinksDashboard[2];
    // ------------------------------ //
    const previousLinksDatabase = previousHistoricalRecord(name, "Client", "linkHis", "latestRow");
    const preAssLinkDatabase = previousLinksDatabase[2];
    const preBriLinkDatabase = previousLinksDatabase[3];
    const preDelLinkDatabase = previousLinksDatabase[4];
    // ------------------------------ //
    const previousLifecycleUpper = String(previousLinksDatabase[1]).toUpperCase().trim();

    // VALIDATING FOR DIFFERENCES --- //
    if (preAssLinkDashboard !== preAssLinkDatabase || preBriLinkDashboard !== preBriLinkDatabase || preDelLinkDashboard !== preDelLinkDatabase) {
      cDashboard.getRange(clientNumber + 8, 11, 1, 3).clearContent();
      cDashboard.getRange(clientNumber + 8, 11, 1, 3).setValues([[preAssLinkDatabase, preBriLinkDatabase, preDelLinkDatabase]]);
      SpreadsheetApp.flush();
    }

    // VALIDATING FOR PARAMETER EXISTENCE & DUPLICATION --- //
    let thereIsDuplication = false;
    if (assetLink) {
      if (assetLink === preAssLinkDatabase) {
        thereIsDuplication = true;
      }
    } else {
      assetLink = preAssLinkDatabase;
    }
    if (briefingLink) {
      if (briefingLink === preBriLinkDatabase) {
        thereIsDuplication = true;
      }
    } else {
      briefingLink = preBriLinkDatabase;
    }
    if (deliverableLink) {
      if (deliverableLink === preDelLinkDatabase) {
        thereIsDuplication = true;
      }
    } else {
      deliverableLink = preDelLinkDatabase;
    }
    if (thereIsDuplication === true) {
      throw new Error("The updated links is/are the same as the current links. Please try again.");
    }

    // FORMING NEW LIFECYCLE --- //
    let newLifecycle = "";
    if (!previousLifecycleUpper) {
      throw new Error("This Client has no record from the database. Please use Insert New Client to create a new client.");
    } else if (previousLifecycleUpper === "ACTIVATED" || previousLifecycleUpper === "ADJUSTED" || previousLifecycleUpper === "REACTIVATED") {
      newLifecycle = "Adjusted";
    } else if (previousLifecycleUpper === "DELETED") {
      throw new Error("This particular Client has been deleted. There are no existing data to be recovered. Insert a new tracker to activate this particular Client.");
    }

    // INPUTTING NEW CHANGE --- //
    cDashboard.getRange(clientNumber + 8, 11, 1, 3).clearContent();
    cDashboard.getRange(clientNumber + 8, 11, 1, 3).setValues([[assetLink, briefingLink, deliverableLink]]);
    cSettings.getRange(clientNumber + 6, 12, 1, 3).clearContent();
    cSettings.getRange(clientNumber + 6, 12, 1, 3).setValues([[assetLink, briefingLink, deliverableLink]]);
    historicalRecord([name, newLifecycle, assetLink, briefingLink, deliverableLink], "client", "linkHis");

    changesMade[1] = true;

  }

  if (changesMade[0] && changesMade[1]) {
    return "Client status was changed to " + status + " successfully. And Client links was updated successfully.";
  } else if (changesMade[0] && !changesMade[1]) {
    return "Client status was changed to " + status + " successfully.";
  } else if (!changesMade[0] && changesMade[1]) {
    return "Client links was updated successfully.";
  }

}


function changeDetailsPersonnels(mode) {
  // Parameter Options ========================= //
  // > "owner"
  // > "employee"
  // =========================================== //

  const html = HtmlService.createTemplateFromFile("ChangePersonnelDetails");
  html.mode = mode;
  if (mode.toUpperCase() === "OWNER") {
    SpreadsheetApp.getUi().showModalDialog(html.evaluate().setHeight(350).setWidth(500), "Changing Owner Details");
  }  else if (mode.toUpperCase() === "EMPLOYEE") {
    SpreadsheetApp.getUi().showModalDialog(html.evaluate().setHeight(350).setWidth(500), "Changing Employee Details");
  }
}
function changeOwnerDetails() {
  changeDetailsPersonnels("owner");
}
function changeEmployeeDetails() {
  changeDetailsPersonnels("employee");
}
function changingPersonnelDetails(name, personnelType, department, position, clientAcquisition, phoneNumber, emailAddress, status, employment, rateType, currency, amount) {

  // CONVERSION PARAMETERS TO ARRAY ----- //
  let parameters = {status: "", personnelDetails: [], clientAcquisition: "", contactInformation: [], employment: "", rateDetails: []};
  if (status) parameters.status = status;
  if (personnelType || department || position) {
    if (personnelType) {
      parameters.personnelDetails.push(personnelType);
    } else {
      parameters.personnelDetails.push("");
    }
    if (department) {
      parameters.personnelDetails.push(department);
    } else {
      parameters.personnelDetails.push("");
    }
    if (position) {
      parameters.personnelDetails.push(position);
    } else {
      parameters.personnelDetails.push("");
    }
  }
  if (clientAcquisition) parameters.clientAcquisition = clientAcquisition;
  if (phoneNumber || emailAddress) {
    if (phoneNumber) {
      parameters.contactInformation.push(phoneNumber);
    } else {
      parameters.contactInformation.push("");
    }
    if (emailAddress) {
      parameters.contactInformation.push(emailAddress);
    } else {
      parameters.contactInformation.push("");
    }
  }
  if (employment) parameters.employment = employment;
  if (rateType || currency || amount) {
    if (rateType) {
      parameters.rateDetails.push(rateType);
    } else {
      parameters.rateDetails.push("");
    }
    if (currency) {
      parameters.rateDetails.push(currency);
    } else {
      parameters.rateDetails.push("");
    }
    if (amount) {
      parameters.rateDetails.push(amount);
    } else {
      parameters.rateDetails.push("");
    }
  } Logger.log("Part 1: Parameter Conversion"); Logger.log("Part 1.1:\n\n" + JSON.stringify(parameters, null, 2));

  // DECLARATION OF CURRENCIES TO USE ----- //
  const pCurrency = String(getPrimaryCurrency()).toUpperCase().trim();
  const sCurrency = String(getSecondaryCurrency()).toUpperCase().trim();

  // PULLING FILES ----- //
  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const dFile = databaseFile();

  // PULLING SHEETS ----- //
  const pDashboard = activeFile.getSheetByName("PERSONNEL DASHBOARD");
  const pSettings = dFile.getSheetByName("PERSONNEL-SETTINGS"); Logger.log("Part 2: Initial Declaration");

  // VALIDATING EXISTENSE OF SHEETS ----- //
  if (!pDashboard || !pSettings) {
    if (!pDashboard && pSettings) {
      throw new Error(
      'The "PERSONNEL DASHBOARD" sheet is missing from your Master Dashboard file. ' +
      'Please use the Refresh option to restore the file\'s settings. ' +
      'If the issue persists, you may use Reset; however, this may overwrite or modify existing changes.');
    } else if (pDashboard && !pSettings) {
      throw new Error(
      'The "PERSONNEL-SEETINGS" sheet is missing from your Database file. ' +
      'Please use the Refresh option to restore the file\'s settings. ' +
      'If the issue persists, you may use Reset; however, this may overwrite or modify existing changes.');
    } else {
      throw new Error(
      'The "PERSONNEL DASHBOARD" sheet and "PERSONNEL-SETTINGS" sheet is missing from your Master Dashboard and Database file. ' +
      'Please use the Refresh option to restore the file\'s settings. ' +
      'If the issue persists, you may use Reset; however, this may overwrite or modify existing changes.');
    }
  } 

  // VALIDATING IF ANY PERSONNEL EXISTS ----- //
  const personnels = getPersonnels().map(row => row[0]);
  if (personnels.length < 1) {
    throw new Error("There are no listed Personnel. Please insert a Personnel and try again.");
  } Logger.log("Part 3: Existence Validation");

  // VALIDATING EXISTENCE OF SPECIFIC CLIENT ----- //
  let personnelNumber = -1;  
  for (let i = 0; i < personnels.length; i++) {
    if (personnels[i].toUpperCase().trim() !== String(name).toUpperCase().trim()) continue;
    personnelNumber = i+1;
    break;
  }
  if (personnelNumber === -1) {
    throw new Error("The Personnel chosen doesn't exists on the Personnel list. Please try again.");
  } Logger.log("Part 4: Specific Existence Validation"); Logger.log("Part 4.1: Personnel Number: " + personnelNumber);

  // DECLARING SHEETS LAST ROW ----- //
  const pDashboardLastRow = pDashboard.getLastRow();
  const pSettingsLastRow = pSettings.getLastRow();

  // PULLING DATA FROM SHEETS ----- //
  let dashboardData = [];
  try {
    dashboardData = pDashboard.getRange(9, 3, pDashboardLastRow - 8, 9).getValues().filter(row => row[0] !== "");
  } catch {
    dashboardData = [];
  }
  let settingsData = [];
  try {
    settingsData = pSettings.getRange(7, 1, pSettingsLastRow - 6, 15).getValues().filter(row => row[0] !== "");
  } catch {
    settingsData = [];
  }

  // VALIDATION OF DATA ----- //
  if (dashboardData.length !== settingsData.length) {
    throw new Error("The number of data from the dashboar and database are difference. Please use Reconcile to properly update the system.");
  } 

  // PULLING REGULARS DATA FROM SHEETS IF NECESSARY ----- //
  let existingRegulars = [];
  if (employment.toUpperCase().trim() === "REGULAR" && (rateType && currency && amount)) {
    try {
      existingRegulars = pDashboard.getRange(9, 14, pDashboardLastRow - 8, 4).getValues().filter(row => row[0] !== "");
    } catch {
      existingRegulars = [];
    }
  } Logger.log("Part 5: Pulling Data & Validation"); Logger.log("Part 5.1: Dashboard Data:\n\n" + dashboardData); Logger.log("Part 5.2: Database Data:\n\n" + settingsData);

  // DECLARATION OF STATUSES FROM EVERY PROPERTIES ----- //
  let propertiesInfo = [];
  let type_parameters = [];

  // ACTIONS TO TAKE FOR EVERY PROPERTIES ----- //
  for (const key in parameters) {
    
    // NECESSARY VARIABLE DECLARATION --- //
    let dashboardColumnNumber = 0;
    let databaseColumnNumber = 0;
    let numberofColumnToUse = 0;
    let type_parameter = "";

    // ASSIGNAGE OF NECESSARY VARIABLES --- //
    if (String(key).trim() === "status") {
      dashboardColumnNumber = 6;
      databaseColumnNumber = 6;
      numberofColumnToUse = 1;
      type_parameter = "statusHis";
      type_parameters.push("statusHis");
    } else if (String(key).trim() === "personnelDetails") {
      dashboardColumnNumber = 2;
      databaseColumnNumber = 2;
      numberofColumnToUse = 3;
      type_parameter = "personnelHis";
      type_parameters.push("personnelHis");
    } else if (String(key).trim() === "clientAcquisition") {
      dashboardColumnNumber = 5;
      databaseColumnNumber = 5;
      numberofColumnToUse = 1;
      type_parameter = "clientAcquisitionHis";
      type_parameters.push("clientAcquisitionHis");
    } else if (String(key).trim() === "contactInformation") {
      dashboardColumnNumber = 8;
      databaseColumnNumber = 14;
      numberofColumnToUse = 2;
      type_parameter = "contactInformationHis";
      type_parameters.push("contactInformationHis");
    } else if (String(key).trim() === "employment") {
      dashboardColumnNumber = 7;
      databaseColumnNumber = 7;
      numberofColumnToUse = 1;
      type_parameter = "employmentHis";
      type_parameters.push("employmentHis");
    } else if (String(key).trim() === "rateDetails") {
      dashboardColumnNumber = 1;
      databaseColumnNumber = 8;
      numberofColumnToUse = 4;
      type_parameter = "regularHis";
      type_parameters.push("regularHis");
    } else {
      throw new Error("There are no details were selected. Please try again.");
    } Logger.log("Part 6: Parameter Declaration");

    // CHECK IF PROPERTY IS STRING AND IF NOT BLANK --- //
    if (typeof parameters[key] === "string") {
      Logger.log("Part 7 (String): Chosen Path");
      // VALIDATING IF THERE IS AN EXISTNG VALUE --- //
      if (!parameters[key]) {
        propertiesInfo.push("blankError");
        continue;
      } Logger.log("Part 7.1 (String): Parameter Existence Validation");
      const newDetailUpper = parameters[key].toUpperCase().trim();

      // PULLING DETAILS FROM DATA DASHBOARD --- //
      let dashboardRowIndex = -1;
      for (let i = 0; i < dashboardData.length; i++) {
        const row = dashboardData[i];
        if (row[0].toUpperCase().trim() === name.toUpperCase().trim()) {
          dashboardRowIndex = i;
        }
      }
      let preDetailsDashData = dashboardData[dashboardRowIndex][dashboardColumnNumber - 1];
      const preDetailsDashDataUpper = preDetailsDashData.toUpperCase().trim();

      // PULLING DETAILS FROM DATA DASHBOARD --- //
      let settingsRowIndex = -1;
      for (let i = 0; i < settingsData.length; i++) {
        const row = settingsData[i];
        if (row[0].toUpperCase().trim() === name.toUpperCase().trim()) {
          settingsRowIndex = i;
        }
      }
      let preDetailsDaBaData = settingsData[settingsRowIndex][databaseColumnNumber - 1];
      let preDetailsDaBaDataUpper = preDetailsDaBaData.toUpperCase().trim(); Logger.log("Part 7.2 (String): Pulling Data");

      // PULLING DETAILS FROM HISTORY --- //
      const preHisRecDetails = previousHistoricalRecord(name, "Personnel", type_parameter, "latestRow");
      const preHisRecDetail = preHisRecDetails[2]; /*-----*/ const preHisRecDetailUpper = preHisRecDetail.toUpperCase().trim();
      const preHisRecLifecycle = preHisRecDetails[1]; Logger.log("Part 7.3 (String): Pulling Historical Data"); Logger.log(preHisRecDetails);

      // VALIDATING FOR DIFFERENCES --- //
      if (preHisRecDetailUpper !== preDetailsDaBaDataUpper) {
        settingsData[settingsRowIndex][databaseColumnNumber - 1] = preHisRecDetail;
        preDetailsDaBaData = preHisRecDetail;
      } 
      preDetailsDaBaDataUpper = preDetailsDaBaData.toUpperCase().trim();
      if (preDetailsDaBaDataUpper !== preDetailsDashDataUpper) {
        dashboardData[dashboardRowIndex][dashboardColumnNumber - 1] = preDetailsDaBaData;
        preDetailsDashData = preDetailsDaBaData;
      } Logger.log(dashboardData); Logger.log(settingsData);

      // VALIDATING FOR DUPLICATION --- //
      if (preDetailsDaBaDataUpper === newDetailUpper) {
        propertiesInfo.push("duplicationError");
        continue;
      } Logger.log("Part 7.4 (String): Data Validations");

      // ACTION TO TAKE FOR STATUS PROPERTY --- //
      if (String(key).trim() === "status") {
        
        // IMMEDIATE DELETION FOR STATUS CHANGE --- //
        if (newDetailUpper === "DELETED") {
          statusDeleted(name, "personnel");
          return "Personnel status was updated to \"Deleted\" successfully. Trackers have been removed and details have been recorded.";
        }

        // FORMING NEW STATUS ACTIONS --- //
        if (newDetailUpper === "ACTIVE") {
          if (preDetailsDaBaDataUpper === "ARCHIVED") {
            unarchiving(name, "Personnel");
          } else if (preDetailsDaBaDataUpper === "DELETED") {
            propertiesInfo.push("status:alreadyDeletedError");
            continue;
          }
        } else if (newDetailUpper === "ARCHIVED") {
          if (preDetailsDaBaDataUpper === "ACTIVE") {
            archiving(name, "Personnel");
          } else if (preDetailsDaBaDataUpper === "DELETED") {
            propertiesInfo.push("status:alreadyDeletedError");
            continue;
          } else if (preDetailsDaBaDataUpper === "PAUSED") {
            archiving(name, "Personnel");
          }
        } else if (newDetailUpper === "PAUSED") {
          if (preDetailsDaBaDataUpper === "ARCHIVED") {
            unarchiving(name, "Personnel");
          } else if (preDetailsDaBaDataUpper === "DELETED") {
            propertiesInfo.push("status:alreadyDeletedError");
            continue;
          }
        }
      }

      // FORMING NEW LIFECYCLE --- //
      let newLifecycle = "";
      const previousLifecycleUpper = preHisRecLifecycle.toUpperCase().trim();
      if (!preHisRecLifecycle) {
        propertiesInfo.push("historicalRecordError");
        continue;
      } else if (previousLifecycleUpper === "ACTIVATED" || previousLifecycleUpper === "ADJUSTED" || previousLifecycleUpper === "REACTIVATED") {
        newLifecycle = "Adjusted";
      } else if (previousLifecycleUpper === "DELETED") {
        propertiesInfo.push("alreadyDeletedError");
        continue;
      } Logger.log("Part 7.5 (String): New Life Cycle");

      dashboardData[dashboardRowIndex][dashboardColumnNumber - 1] = parameters[key]; Logger.log("Part 7.6 (String): Change In Dashboard");
      settingsData[settingsRowIndex][databaseColumnNumber - 1] = parameters[key]; Logger.log("Part 7.7 (String): Change In Database");
      propertiesInfo.push([name, newLifecycle, parameters[key]]); Logger.log("Part 7.8 (String): Inclcuded In Historical Recording"); Logger.log(propertiesInfo);
      Logger.log("Part 7.9 (String): Finished Properties");
    }

    // CHECK IF PROPERTY IS ARRAY AND IF EMPTY --- //
    if (Array.isArray(parameters[key])) { Logger.log("Part 7 (Array): Chosen Path");
      //if (parameters[key].every(value => value === "")) continue;

      // VALIDATING IF THERE IS AN EXISTNG VALUE --- //
      if (parameters[key].length < 1) {
        propertiesInfo.push("blankError");
        continue;
      }

      Logger.log("Part 7.1 (Array): Parameter Existence Validation");

      // GETTING ROW INDEX FROM DASHBOARD --- //
      let dashboardRowIndex = -1;
      for (let i = 0; i < dashboardData.length; i++) {
        const row = dashboardData[i];
        if (row[0].toUpperCase().trim() === name.toUpperCase().trim()) {
          dashboardRowIndex = i;
        }
      }

      // GETTING ROW INDEX FROM DATABASE --- //
      let settingsRowIndex = -1;
      for (let i = 0; i < settingsData.length; i++) {
        const row = settingsData[i];
        if (row[0].toUpperCase().trim() === name.toUpperCase().trim()) {
          settingsRowIndex = i;
        }
      }

      // GETTING ROW INDEX FROM REVISION (DASHBOARD) --- //
      let regularsRowIndex = -1;
      if (employment.toUpperCase().trim() === "REGULAR" && (rateType && currency && amount)) {
        for (let i = 0; i < existingRegulars.length; i++) {
          const row = existingRegulars[i];
          if (row[0].toUpperCase().trim() === name.toUpperCase().trim()) {
            regularsRowIndex = i;
          }
        }
      } Logger.log("Part 7.2 (Array): Pulling Data");

      // PULLING DETAILS FROM HISTORY --- //
      const preHisRecDetails = previousHistoricalRecord(name, "Personnel", type_parameter, "latestRow");
      const preHisRecLifecycle = preHisRecDetails[1];

      // FORMING NEW LIFECYCLE --- //
      let newLifecycle = "";
      const previousLifecycleUpper = preHisRecLifecycle.toUpperCase().trim();
      if (!preHisRecLifecycle) {
        propertiesInfo.push("historicalRecordError");
        continue;
      } else if (previousLifecycleUpper === "ACTIVATED" || previousLifecycleUpper === "ADJUSTED" || previousLifecycleUpper === "REACTIVATED") {
        newLifecycle = "Adjusted";
      } else if (previousLifecycleUpper === "DELETED") {
        propertiesInfo.push("alreadyDeletedError");
        continue;
      } Logger.log("Part 7.3 (Array): New Life Cycle");

      let regularDetailsChangedSuccessfully = false;
      if (employment.toUpperCase().trim() === "REGULAR" && (rateType && currency && amount)) {
        
        let dashboardRegularsDetails = [];
        let settingsRegularsDetails = [];

        // LOOPING FOR REGULAR RATE DETAILS --- //
        for (let i = 0; i < 4; i++) {

          // PULLING DETAILS FROM DATA ON DASHBOARD & DATABASE --- //
          const preDetailsRegDData = existingRegulars[regularsRowIndex][dashboardColumnNumber - 1 + i];
          const preDetailsRegSData = settingsData[settingsRowIndex][databaseColumnNumber - 1 + i];
          dashboardRegularsDetails.push(preDetailsRegDData);
          settingsRegularsDetails.push(preDetailsRegSData); 
        }

        if (preHisRecDetails[2].toUpperCase().trim() !== settingsRegularsDetails[0].toUpperCase().trim() || 
            preHisRecDetails[3].toUpperCase().trim() !== settingsRegularsDetails[1].toUpperCase().trim()) {
          settingsRegularsDetails[0] = preHisRecDetails[2];
          settingsRegularsDetails[1] = preHisRecDetails[3];     
        }

        if (preHisRecDetails[3].toUpperCase().trim() === pCurrency) {
          if (preHisRecDetails[4] !== settingsRegularsDetails[2]) {
            settingsRegularsDetails[2] = preHisRecDetails[4];
            settingsRegularsDetails[3] = preHisRecDetails[5];
          }

          if (settingsRegularsDetails[0].toUpperCase().trim() !== dashboardRegularsDetails[1].toUpperCase().trim() ||
              settingsRegularsDetails[2] !== dashboardRegularsDetails[2]) {
            dashboardRegularsDetails[1] = settingsRegularsDetails[0];
            dashboardRegularsDetails[2] = settingsRegularsDetails[2];
            dashboardRegularsDetails[3] = settingsRegularsDetails[3];  
          }

          if (currency.toUpperCase().trim() === pCurrency) {
            if (settingsRegularsDetails[0].toUpperCase().trim() === rateType.toUpperCase().trim() &&
                settingsRegularsDetails[2] === amount) {
              propertiesInfo.push("regular:duplicationError");
            } else {
              existingRegulars[regularsRowIndex][1] = rateType;
              existingRegulars[regularsRowIndex][2] = amount;
              existingRegulars[regularsRowIndex][3] = `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*P${regularsRowIndex + 9}`;
              regularDetailsChangedSuccessfully = true;
            }
          } else if (currency.toUpperCase().trim() === sCurrency) {
            existingRegulars[regularsRowIndex][1] = rateType;
            existingRegulars[regularsRowIndex][2] = `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*Q${regularsRowIndex + 9}`;
            existingRegulars[regularsRowIndex][3] = amount;
            regularDetailsChangedSuccessfully = true;
          }
        } else if (preHisRecDetails[3].toUpperCase().trim() === sCurrency) {
          if (preHisRecDetails[5] !== settingsRegularsDetails[3]) {
            settingsRegularsDetails[3] = preHisRecDetails[5];
            settingsRegularsDetails[2] = preHisRecDetails[4];
          }

          if (settingsRegularsDetails[0].toUpperCase().trim() !== dashboardRegularsDetails[1].toUpperCase().trim() ||
              settingsRegularsDetails[3] !== dashboardRegularsDetails[3]) {
            dashboardRegularsDetails[1] = settingsRegularsDetails[0];
            dashboardRegularsDetails[3] = settingsRegularsDetails[3];
            dashboardRegularsDetails[2] = settingsRegularsDetails[2];  
          }

          if (currency.toUpperCase().trim() === pCurrency) {
            existingRegulars[regularsRowIndex][1] = rateType;
            existingRegulars[regularsRowIndex][2] = amount;
            existingRegulars[regularsRowIndex][3] = `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*P${regularsRowIndex + 9}`;
            regularDetailsChangedSuccessfully = true;
          } else if (currency.toUpperCase().trim() === sCurrency) {
            if (settingsRegularsDetails[0].toUpperCase().trim() === rateType.toUpperCase().trim() &&
                settingsRegularsDetails[3] === amount) {
              propertiesInfo.push("regular:duplicationError"); 
            } else {
              existingRegulars[regularsRowIndex][1] = rateType;
              existingRegulars[regularsRowIndex][2] = `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*Q${regularsRowIndex + 9}`;
              existingRegulars[regularsRowIndex][3] = amount;
              regularDetailsChangedSuccessfully = true;
            }
          }
        }

      } else {

        // PULLING ARRAY OF ADDITIONAL INFORMATION TO BE RECORDED --- //
        let additionalInfo = [];

        // PULLING NEW DATA TO GET CHANGED --- //
        const newDetails = parameters[key]; Logger.log(newDetails);

        // LOOPING FOR EVERY VALUE INSIDE AN ARRAY --- //
        for (let i = 0; i < numberofColumnToUse; i++) {
          
          // PULLING DETAILS FROM DATA ON DASHBOARD --- //
          let preDetailsDashData = dashboardData[dashboardRowIndex][dashboardColumnNumber - 1 + i]; Logger.log(preDetailsDashData);
          const preDetailsDashDataUpper = String(preDetailsDashData).toUpperCase().trim();

          // PULLING DETAILS FROM DATA ON DATABASE --- //
          let preDetailsDaBaData = settingsData[settingsRowIndex][databaseColumnNumber - 1 + i];
          let preDetailsDaBaDataUpper = String(preDetailsDaBaData).toUpperCase().trim();

          const preHisRecDetail = preHisRecDetails[2 + i]; /*-----*/ const preHisRecDetailUpper = preHisRecDetail.toUpperCase().trim();

          // VALIDATING FOR DIFFERENCES --- //
          if (preHisRecDetailUpper !== preDetailsDaBaDataUpper) {
            settingsData[settingsRowIndex][databaseColumnNumber - 1 + i] = preHisRecDetail;
            preDetailsDaBaData = preHisRecDetail;
          }
          preDetailsDaBaDataUpper = preDetailsDaBaData.toUpperCase().trim();
          if (preDetailsDaBaDataUpper !== preDetailsDashDataUpper) {
            dashboardData[dashboardRowIndex][dashboardColumnNumber - 1 + i] = preDetailsDaBaData;
            preDetailsDashData = preDetailsDaBaData;
          }

          if (parameters[key][i] && parameters[key][i] !== "") {
            dashboardData[dashboardRowIndex][dashboardColumnNumber - 1 + i] = parameters[key][i];
            settingsData[settingsRowIndex][databaseColumnNumber - 1 + i] = parameters[key][i];
          }

          if (parameters[key][i]) {
            additionalInfo.push(parameters[key][i]);
          } else {
            additionalInfo.push(preHisRecDetail);
          }          

        }Logger.log("Part 7.4 (Array): Additional Info\n\n" + additionalInfo);

        propertiesInfo.push([name, newLifecycle, ...additionalInfo]);

      } 

      if (emailAddress) {
        settingsData[settingsRowIndex][12] = emailAddress;
      }

      let bothAmounts = [];
      if (regularDetailsChangedSuccessfully) {
        pDashboard.getRange(9, 14, pDashboardLastRow - 8, 4).clearContent();
        pDashboard.getRange(9, 14, pDashboardLastRow - 8, 4).setValues(existingRegulars);
        SpreadsheetApp.flush();
        bothAmounts = pDashboard.getRange(regularsRowIndex + 8, 16, 1, 2).getValues().flat();
        propertiesInfo.push([name, newLifecycle, rateType, currency, ...bothAmounts]);
      }

    } 

  }

  let inputSuccess = false;
  try {
    pDashboard.getRange(9, 3, pDashboardLastRow - 8, 9).clearContent();
    pDashboard.getRange(9, 3, dashboardData.length, 9).setValues(dashboardData);

    pSettings.getRange(7, 1, pSettingsLastRow - 6, 15).clearContent();
    pSettings.getRange(7, 1, settingsData.length, 15).setValues(settingsData);

    inputSuccess = true; Logger.log("Input Success");
  } catch {
    inputSuccess = false; Logger.log("Input Fail");
  } Logger.log("Part 8: Properties Info\n\n" + JSON.stringify(propertiesInfo, null, 2));

  let thereIsSuccess = false;
  let thereIsAnError = false;
  let errorList  = [];
  if (inputSuccess) {
    for (let i = 0; i < Object.keys(parameters).length; i++) {
      if (typeof propertiesInfo[i] === "string") {
        if (propertiesInfo[i].includes("Error")) {
          errorList.push([String(Object.keys(parameters)[i]).trim(), propertiesInfo[i]]);
          thereIsAnError = true;
        }
      } else if (Array.isArray(propertiesInfo[i])) {
        Logger.log(propertiesInfo[i]);
        Logger.log(type_parameters[i])
        historicalRecord(propertiesInfo[i], "personnel", type_parameters[i]);
        thereIsSuccess = true;
      }
    }
  } Logger.log("Part 8.1: Vlidation of Error & Success");

  let sentence = "";
  if (thereIsAnError) {
    for (let i = 0; i < errorList.length; i++) {
      if (errorList.length == 1) {
        sentence = errorList[i];
      } else if (errorList.length == 2) {
        if (i == 0) {
          sentence = sentence + errorList[i];
        } else if (i == 1) {
          sentence = sentence + " and " + errorList[i];
        }
      } else if (errorList.length > 2) {
        if (i == 0) {
          sentence = sentence + errorList[i];
        } else if (i == errorList.length - 1) {
          sentence = sentence  + ", and " + errorList[i];
        } else {
          sentence = sentence + ", " + errorList[i];
        }
      }
    }
  } Logger.log("Part 9: Message Creation");

  if (thereIsSuccess && thereIsAnError) {
    return "Some details have been successfully changed. But some are unsuccessful including details on: " +  sentence;
  } else if (thereIsSuccess && !thereIsAnError) {
    return "Details on the Personnel has been changed successfully.";
  } else if (!thereIsSuccess && thereIsAnError) {
    throw new Error("All changes are unsuccessful. Please use Reconcile to properly handle the data involved and try again.");
  } Logger.log("Finished Process");

}
function changingEmployeeDetails(name, personnelType, department, position, clientAcquisition, phoneNumber, emailAddress, status, employment, rateType, currency, amount) {
  
  // PULLING FILES ----- //
  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const dFile = databaseFile();

  // PULLING SHEETS ----- //
  const pDashboard = activeFile.getSheetByName("PERSONNEL DASHBOARD");
  const pSettings = dFile.getSheetByName("PERSONNEL-SETTINGS");

  // VALIDATING EXISTENSE OF SHEETS ----- //
  if (!pDashboard || !pSettings) {
    if (!pDashboard && pSettings) {
      throw new Error(
      'The "PERSONNEL DASHBOARD" sheet is missing from your Master Dashboard file. ' +
      'Please use the Refresh option to restore the file\'s settings. ' +
      'If the issue persists, you may use Reset; however, this may overwrite or modify existing changes.');
    } else if (pDashboard && !pSettings) {
      throw new Error(
      'The "PERSONNEL-SEETINGS" sheet is missing from your Database file. ' +
      'Please use the Refresh option to restore the file\'s settings. ' +
      'If the issue persists, you may use Reset; however, this may overwrite or modify existing changes.');
    } else {
      throw new Error(
      'The "PERSONNEL DASHBOARD" sheet and "PERSONNEL-SETTINGS" sheet is missing from your Master Dashboard and Database file. ' +
      'Please use the Refresh option to restore the file\'s settings. ' +
      'If the issue persists, you may use Reset; however, this may overwrite or modify existing changes.');
    }
  }

  // VALIDATING IF ANY CLIENTS EXISTS ----- //
  const clients = getClients().map(row => row[0]);
  if (clients.length < 1) {
    throw new Error("There are no listed Clients. Please insert a Client and try again.");
  }

  // VALIDATING EXISTENCE OF SPECIFIC CLIENT ----- //
  let clientNumber = -1;  
  for (let i = 0; i < clients.length; i++) {
    if (clients[i].toUpperCase() != name.toUpperCase()) continue;
    clientNumber = i+1;
    break;
  }
  if (clientNumber === -1) {
    throw new Error("Client chosen doesn't exists on the Client list. Please try again.");
  }

  const clientss = getClients().map(row => row[0]);

  if (employees.length > 0) {

    let employeeNumber = -1;  
    for (let i = 0; i < employees.length; i++) {
      if (employees[i].toUpperCase() != name.toUpperCase()) continue;
      employeeNumber = i+1;
      break;
    }

    if (employeeNumber === -1) {
      alert("Error:", "Employee chosen doesn't exists on the Employee List. Please try again.");
      return;
    }

    const previousStatus = main.getRange(employeeNumber+8, 15).getValue();
    if (previousStatus.toUpperCase() === newStatus.toUpperCase()) {
      alert("Error:", "The updated status is the same as the current status. Please try again.");
      return;
    }

    if (newStatus === "Active") {
      if (previousStatus === "Archived") {
        unarchiving(name, "Employee");
      } else if (previousStatus === "Deleted") {
        alert("Error:", "This particular Employee has been deleted. There are no existing data to be recovered. Insert a new tracker to activate this particular Employee.");
        return;
      }
    } else if (newStatus === "Archived") {
      if (previousStatus === "Active") {
        archiving(name, "Employee");
      } else if (previousStatus === "Deleted") {
        alert("Error:", "This particular Employee has been deleted. There are no existing data to be archived.");
        return;
      } else if (previousStatus === "Paused") {
        archiving(name, "Employee");
      }
    } else if (newStatus === "Deleted") {
      deleting(name, "Employee");
    } else if (newStatus === "Paused") {
      if (previousStatus === "Archived") {
        unarchiving(name, "Employee");
      } else if (previousStatus === "Deleted") {
        alert("Error:", "This particular Employee has been deleted. There are no existing data to be recovered. Insert a new tracker to activate this particular Employee.");
        return;
      }
    }

    main.getRange(employeeNumber+8, 15).setValue(newStatus);
    historicalRecord([name, newStatus], "Employee", "statusChange");
    alert("Update:", "Employee status was changed to " + newStatus + " successfully.");

  } else {
    alert("Error:", "There are no listed Employees. Please insert an Employee and try again.");
  }
}
