// UPDATE ========================================================================= //
// > Everything is already completed and optimized.
// > No changes must be made unless the structure and architecture as affected.
// ================================================================================ //


function insertNewClients() {
  const html = HtmlService.createHtmlOutputFromFile("InsertClient");
  SpreadsheetApp.getUi().showModalDialog(html.setHeight(350).setWidth(500), "Inserting New Client");
}
function createNewClient(name, closer, status, cRateType, cCurrency, cAmount, eRateType, eCurrency, eAmount, assetLink, briefingLink, deliverableLink, rCurrency, rAmount) {

  // ============================================================
  // BASIC STATE
  // ============================================================

  const hasRevision = Boolean(rCurrency || rAmount);
  const nameUpper = String(name).toUpperCase().trim();

  const revisionHistoryTypes = hasRevision
    ? ["statusHis", "rateHis", "rateHis", "linkHis", "revisionHis"]
    : ["statusHis", "rateHis", "rateHis", "linkHis"];

  const revisionHistoryPersonnel = hasRevision
    ? ["client", "client", "personnel", "client", "client"]
    : ["client", "client", "personnel", "client"];


  // ============================================================
  // PREVIOUS LIFECYCLES
  // ============================================================

  const previousLifecycles = previousHistoricalRecords(
    name,
    revisionHistoryPersonnel,
    revisionHistoryTypes,
    "latestLifecycle"
  );

  if (previousLifecycles.length !== revisionHistoryTypes.length) {
    throw new Error(
      "The number of previous lifecycle records returned does not match the number of requested history types. " +
      "Please verify the historical database configuration."
    );
  }


  // ============================================================
  // DETERMINE NEW LIFECYCLES
  // ============================================================

  const newLifecycle = [];

  for (let i = 0; i < previousLifecycles.length; i++) {

    const previousLifecycle = previousLifecycles[i];

    if (previousLifecycle.length < 1) {

      newLifecycle.push("Activated");

    } else if (previousLifecycle.toUpperCase() === "DELETED") {

      newLifecycle.push("Reactivated");

    } else {

      throw new Error(
        "This client is already active in the database. Please verify the client list or use the Refresh function to update the displayed records. " +
        "If the issue persists, you may use Reset; however, please be aware that this may overwrite or modify existing changes."
      );

    }
  }


  // ============================================================
  // CHECK WHETHER CLIENT ALREADY EXISTS
  // ============================================================

  const clients = getClients("", "", "", "YES");

  const clientAlreadyExists = clients.some(row =>
    String(row[0]).toUpperCase() === nameUpper
  );

  if (clientAlreadyExists) {
    throw new Error(
      "Client " + name + " already exists in the list. No changes were made."
    );
  }


  // ============================================================
  // CURRENCIES
  // ============================================================

  const pCurrency = getPrimaryCurrency();
  const sCurrency = getSecondaryCurrency();

  const pCurrencyUpper = String(pCurrency).toUpperCase();
  const sCurrencyUpper = String(sCurrency).toUpperCase();
  const cCurrencyUpper = String(cCurrency).toUpperCase();
  const eCurrencyUpper = String(eCurrency).toUpperCase();

  if (cCurrencyUpper !== pCurrencyUpper && cCurrencyUpper !== sCurrencyUpper) {
    throw new Error(
      `Invalid client currency "${cCurrency}". The currency must be either "${pCurrency}" or "${sCurrency}".`
    );
  }

  if (eCurrencyUpper !== pCurrencyUpper && eCurrencyUpper !== sCurrencyUpper) {
    throw new Error(
      `Invalid employee currency "${eCurrency}". The currency must be either "${pCurrency}" or "${sCurrency}".`
    );
  }

  if (hasRevision) {

    const rCurrencyUpper = String(rCurrency).toUpperCase();

    if (rCurrencyUpper !== pCurrencyUpper && rCurrencyUpper !== sCurrencyUpper) {
      throw new Error(
        `Invalid revision currency "${rCurrency}". The currency must be either "${pCurrency}" or "${sCurrency}".`
      );
    }
  }


  // ============================================================
  // NORMALIZE OPTIONAL LINKS
  // ============================================================

  if (!assetLink) {
    assetLink = "---";
  }

  if (!briefingLink) {
    briefingLink = "---";
  }

  if (!deliverableLink) {
    deliverableLink = "---";
  }


  // ============================================================
  // MASTER DASHBOARD
  // ============================================================

  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const cDashboard = activeFile.getSheetByName("CLIENT DASHBOARD");

  if (!cDashboard) {
    throw new Error(
      'The "CLIENT DASHBOARD" sheet is missing from your Master Dashboard file. ' +
      'Please use the Refresh option to restore the file\'s settings. ' +
      'If the issue persists, you may use Reset; however, this may overwrite or modify existing changes.'
    );
  }

  const cDashboardLastRow = cDashboard.getLastRow();

  let existingClient_cDashboard = [];

  try {

    const existingClient = cDashboard.getRange(
      9,
      3,
      cDashboardLastRow - 8,
      11
    );

    const values = existingClient.getValues();
    const formulas = existingClient.getFormulas();

    const correctValues = [];
    const correctFormulas = [];

    for (let i = 0; i < values.length; i++) {

      const rowV = values[i];
      const rowF = formulas[i];

      if (rowV[0] !== "" || rowV.slice(1).every(value => value !== "")) {
        correctValues.push(rowV);
        correctFormulas.push(rowF);
      }
    }

    existingClient_cDashboard = correctValues.map((row, i) => {

      return row.map((value, j) => {

        if (correctFormulas[i][j] !== "" && j === 3) {

          return `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*G${i + 9}`;

        } else if (correctFormulas[i][j] !== "" && j === 4) {

          return `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*F${i + 9}`;

        } else if (correctFormulas[i][j] !== "" && j === 6) {

          return `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*J${i + 9}`;

        } else if (correctFormulas[i][j] !== "" && j === 7) {

          return `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*I${i + 9}`;

        }

        return value;
      });

    });

  } catch (error) {

    existingClient_cDashboard = [];

  }


  // ============================================================
  // CLIENT DASHBOARD INPUT
  // ============================================================

  const newClientRow = existingClient_cDashboard.length + 9;

  let inputValuesDashboard = [];

  if (cCurrencyUpper === pCurrencyUpper) {

    if (eCurrencyUpper === pCurrencyUpper) {

      inputValuesDashboard = [
        cRateType,
        cAmount,
        `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*F${newClientRow}`,
        eRateType,
        eAmount,
        `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*I${newClientRow}`
      ];

    } else {

      inputValuesDashboard = [
        cRateType,
        cAmount,
        `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*F${newClientRow}`,
        eRateType,
        `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*J${newClientRow}`,
        eAmount
      ];

    }

  } else {

    if (eCurrencyUpper === pCurrencyUpper) {

      inputValuesDashboard = [
        cRateType,
        `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*G${newClientRow}`,
        cAmount,
        eRateType,
        eAmount,
        `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*I${newClientRow}`
      ];

    } else {

      inputValuesDashboard = [
        cRateType,
        `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*G${newClientRow}`,
        cAmount,
        eRateType,
        `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*J${newClientRow}`,
        eAmount
      ];

    }
  }

  if (inputValuesDashboard.length !== 6) {
    throw new Error(
      "Unable to construct the client dashboard data. Please verify the selected currencies."
    );
  }

  existingClient_cDashboard.push([
    name,
    status,
    ...inputValuesDashboard,
    assetLink,
    briefingLink,
    deliverableLink
  ]);


  // ============================================================
  // REWRITE CLIENT DASHBOARD
  // ============================================================

  try {

    cDashboard
      .getRange(9, 3, cDashboardLastRow - 8, 11)
      .clearContent();

  } catch (error) {

    cDashboard
      .getRange(9, 3, 5, 11)
      .clearContent();

  }

  cDashboard
    .getRange(9, 3, existingClient_cDashboard.length, 11)
    .setValues(existingClient_cDashboard);


  // ============================================================
  // REVISION DASHBOARD
  // ============================================================

  let existingRevision_cDashboard = [];

  if (hasRevision) {

    try {

      const existingRevision = cDashboard.getRange(
        9,
        16,
        cDashboardLastRow - 8,
        3
      );

      const values = existingRevision.getValues();
      const formulas = existingRevision.getFormulas();

      const correctValues = [];
      const correctFormulas = [];

      for (let i = 0; i < values.length; i++) {

        const rowV = values[i];
        const rowF = formulas[i];

        if (rowV[0] !== "" || rowV.slice(1).every(value => value !== "")) {
          correctValues.push(rowV);
          correctFormulas.push(rowF);
        }
      }

      existingRevision_cDashboard = correctValues.map((row, i) => {

        return row.map((value, j) => {

          if (correctFormulas[i][j] !== "" && j === 1) {

            return `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*R${i + 9}`;

          } else if (correctFormulas[i][j] !== "" && j === 2) {

            return `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*Q${i + 9}`;

          }

          return value;

        });

      });

    } catch (error) {

      existingRevision_cDashboard = [];

    }


    const revisionRow = existingRevision_cDashboard.length + 9;

    let inputValuesRevisionDashboard = [];

    const rCurrencyUpper = String(rCurrency).toUpperCase();

    if (rCurrencyUpper === pCurrencyUpper) {

      inputValuesRevisionDashboard = [
        name,
        rAmount,
        `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*Q${revisionRow}`
      ];

    } else {

      inputValuesRevisionDashboard = [
        name,
        `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*R${revisionRow}`,
        rAmount
      ];

    }

    existingRevision_cDashboard.push(inputValuesRevisionDashboard);


    try {

      cDashboard
        .getRange(9, 16, cDashboardLastRow - 8, 3)
        .clearContent();

    } catch (error) {

      cDashboard
        .getRange(9, 16, 5, 3)
        .clearContent();

    }

    cDashboard
      .getRange(9, 16, existingRevision_cDashboard.length, 3)
      .setValues(existingRevision_cDashboard);
  }


  // ============================================================
  // FORCE FORMULA UPDATE
  // ============================================================

  SpreadsheetApp.flush();


  // ============================================================
  // GET NEWLY CALCULATED AMOUNTS
  // ============================================================

  let fourAmounts = [];
  let bothAmounts = [];

  try {

    const dashboardData = cDashboard
      .getRange(9, 6, cDashboardLastRow - 8, 13)
      .getValues();

    const clientAmountRows = dashboardData.filter(row =>
      row[0] !== "" ||
      row[1] !== "" ||
      row[3] !== "" ||
      row[4] !== ""
    );

    if (clientAmountRows.length < 1) {
      throw new Error("Unable to locate the newly created client amounts.");
    }

    const latestClientAmounts = clientAmountRows[clientAmountRows.length - 1];

    fourAmounts = [
      latestClientAmounts[0],
      latestClientAmounts[1],
      latestClientAmounts[3],
      latestClientAmounts[4]
    ];

    if (hasRevision) {

      const revisionRows = dashboardData.filter(row =>
        row[11] !== "" ||
        row[12] !== ""
      );

      if (revisionRows.length < 1) {
        throw new Error("Unable to locate the newly created revision amounts.");
      }

      const latestRevisionAmounts = revisionRows[revisionRows.length - 1];

      bothAmounts = [
        latestRevisionAmounts[11],
        latestRevisionAmounts[12]
      ];

    } else {

      rCurrency = "---";
      bothAmounts = ["---", "---"];

    }

  } catch (error) {

    fourAmounts = ["---", "---", "---", "---"];

    rCurrency = "---";
    bothAmounts = ["---", "---"];

  }


  // ============================================================
  // DATABASE - CLIENT SETTINGS
  // ============================================================

  const dFile = databaseFile();
  const cSettings = dFile.getSheetByName("CLIENT-SETTINGS");

  if (!cSettings) {
    throw new Error(
      'The "CLIENT-SETTINGS" sheet is missing from your Database file. ' +
      'Please use the Refresh option to restore the file\'s settings. ' +
      'If the issue persists, you may use Reset; however, this may overwrite or modify existing changes.'
    );
  }

  const cSettingsLastRow = cSettings.getLastRow();

  let existingClient_cSettings = [];

  try {

    existingClient_cSettings = cSettings
      .getRange(7, 1, cSettingsLastRow - 6, 18)
      .getValues()
      .filter(row =>
        row[0] !== "" ||
        row.slice(1).every(value => value !== "")
      );

  } catch (error) {

    existingClient_cSettings = [];

  }


  existingClient_cSettings.push([
    name,
    status,
    closer,
    cRateType,
    cCurrency,
    fourAmounts[0],
    fourAmounts[1],
    eRateType,
    eCurrency,
    fourAmounts[2],
    fourAmounts[3],
    assetLink,
    briefingLink,
    deliverableLink,
    rCurrency,
    ...bothAmounts,
    nameUpper
  ]);


  try {

    cSettings
      .getRange(7, 1, cSettingsLastRow - 6, 18)
      .clearContent();

  } catch (error) {

    cSettings
      .getRange(7, 1, 5, 18)
      .clearContent();

  }

  cSettings
    .getRange(7, 1, existingClient_cSettings.length, 18)
    .setValues(existingClient_cSettings);


  // ============================================================
  // CREATE / UPDATE CLIENT TRACKER
  // ============================================================

  const pFile = productionFile();
  const clientSheet = pFile.getSheetByName(nameUpper);

  if (!clientSheet) {

    const template = pFile.getSheetByName("[CLIENT TEMPLATE]");

    if (!template) {
      throw new Error(
        'The "[CLIENT TEMPLATE]" sheet is missing from the Production File. ' +
        'The client tracker could not be created.'
      );
    }

    const newTracker = template.copyTo(pFile);

    newTracker.showSheet();
    newTracker.setName(nameUpper);
    newTracker.getRange("A1").setValue(name);

  } else {

    clientSheet
      .getRange("A1")
      .setValue(name);

  }


  // ============================================================
  // HISTORICAL RECORD
  // ============================================================

  let inputDetails;
  let inputClient_Personnel;
  let inputTypes;

  if (hasRevision) {

    inputDetails = [
      [name, newLifecycle[0], status],
      [name, newLifecycle[1], cRateType, cCurrency, fourAmounts[0], fourAmounts[1]],
      [name, newLifecycle[2], eRateType, eCurrency, fourAmounts[2], fourAmounts[3]],
      [name, newLifecycle[3], assetLink, briefingLink, deliverableLink],
      [name, newLifecycle[4], rCurrency, ...bothAmounts]
    ];

    inputClient_Personnel = [
      "client",
      "client",
      "personnel",
      "client",
      "client"
    ];

    inputTypes = [
      "statusHis",
      "rateHis",
      "rateHis",
      "linkHis",
      "revisionHis"
    ];

  } else {

    inputDetails = [
      [name, newLifecycle[0], status],
      [name, newLifecycle[1], cRateType, cCurrency, fourAmounts[0], fourAmounts[1]],
      [name, newLifecycle[2], eRateType, eCurrency, fourAmounts[2], fourAmounts[3]],
      [name, newLifecycle[3], assetLink, briefingLink, deliverableLink]
    ];

    inputClient_Personnel = [
      "client",
      "client",
      "personnel",
      "client"
    ];

    inputTypes = [
      "statusHis",
      "rateHis",
      "rateHis",
      "linkHis"
    ];
  }


  historicalRecords(
    inputDetails,
    inputClient_Personnel,
    inputTypes
  );


  return "Client successfully created. A corresponding tracker has been generated and is ready for use.";
}
/*function createNewClient(name, closer, status, cRateType, cCurrency, cAmount, eRateType, eCurrency, eAmount, assetLink, briefingLink, deliverableLink, rCurrency, rAmount) {

  let previousLifecycles = [];
  if (rCurrency || rAmount) {
    previousLifecycles = previousHistoricalRecords(name, ["client", "client", "personnel", "client", "client"], ["statusHis", "rateHis", "rateHis", "linkHis", "revisionHis"], "latestLifecycle");
  } else {
    previousLifecycles = previousHistoricalRecords(name, ["client", "client", "personnel", "client"], ["statusHis", "rateHis", "rateHis", "linkHis"], "latestLifecycle")
  }

  let newLifecycle = [];
  for (let i = 0; i < previousLifecycles.length; i++) {
    if (previousLifecycles[i].length < 1) {
      newLifecycle.push("Activated");
    } else if (previousLifecycles[i].toUpperCase() === "DELETED") {
      newLifecycle.push("Reactivated");
    } else {
      throw new Error("This client is already active in the database. Please verify the client list or use the Refresh function to update the displayed records. If the issue persists, you may use Reset; however, please be aware that this may overwrite or modify existing changes.");
    }
  }
  
  const clients = getClients("", "", "", "YES");
  const clientNames = clients.map(row => row[0]);

  if (clientNames.map(row => row.toUpperCase()).includes(name.toUpperCase())) {
    throw new Error("Client " + name + " already exists in the list. No changes were made.");
  } 

  const pCurrency = getPrimaryCurrency();
  const sCurrency = getSecondaryCurrency();

  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const cDashboard = activeFile.getSheetByName("CLIENT DASHBOARD");

  if (!cDashboard) {
    throw new Error("The \"CLIENT DASHBOARD\" sheet is missing from your Master Dashboard file. Please use the Refresh option to restore the file's settings. If the issue persists, you may use Reset; however, please be aware that this may overwrite or modify existing changes.");
  }

  const cDashboardLastRow = cDashboard.getLastRow();
  let existingClient_cDashboard = [];
  try {
    const existingClient = cDashboard.getRange(9, 3, cDashboardLastRow - 8, 11);
    let values = existingClient.getValues();
    let formulas = existingClient.getFormulas();

    if (values.length > 0) {
      let correctValues = [];
      let correctFormulas = [];

      for (let i = 0; i < values.length; i++) {
        const rowV = values[i];
        const rowF = formulas[i];
        if (rowV[0] !== "" || rowV.slice(1).every(value => value !== "")) {
          correctValues.push(rowV);
          correctFormulas.push(rowF);
        }
      }

      values = correctValues;
      formulas = correctFormulas;
    }

    existingClient_cDashboard = values.map((row, i) => row.map((value, j) => {

      if (formulas[i][j] !== "" && j === 3) {
        return `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*G${i + 9}`;
      } else if (formulas[i][j] !== "" && j === 4) {
        return `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*F${i + 9}`;
      } else if (formulas[i][j] !== "" && j === 6) {
        return `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*J${i + 9}`;
      } else if (formulas[i][j] !== "" && j === 7) {
        return `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*I${i + 9}`;
      } else {
        return value;
      }

    }));
  } catch {
    existingClient_cDashboard = [];
  }  

  if (!assetLink) {
    assetLink = "---";
  }

  if (!briefingLink) {
    briefingLink = "---";
  }

  if (!deliverableLink) {
    deliverableLink = "---";
  }

  let inputValuesDashboard = [];
  if (cCurrency.toUpperCase() === String(pCurrency).toUpperCase()) {
    if (eCurrency.toUpperCase() === String(pCurrency).toUpperCase()) {
      inputValuesDashboard = [cRateType, cAmount, `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*F${existingClient_cDashboard.length + 9}`, eRateType, eAmount, `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*I${existingClient_cDashboard.length + 9}`];
    } else if (eCurrency.toUpperCase() === String(sCurrency).toUpperCase()) {
      inputValuesDashboard = [cRateType, cAmount, `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*F${existingClient_cDashboard.length + 9}`, eRateType, `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*J${existingClient_cDashboard.length + 9}`, eAmount];
    }
  } else if (cCurrency.toUpperCase() === String(sCurrency).toUpperCase()) {
    if (eCurrency.toUpperCase() === String(pCurrency).toUpperCase()) {
      inputValuesDashboard = [cRateType,`=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*G${existingClient_cDashboard.length + 9}`, cAmount, eRateType, eAmount, `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*I${existingClient_cDashboard.length + 9}`];
    } else if (eCurrency.toUpperCase() === String(sCurrency).toUpperCase()) {
      inputValuesDashboard = [cRateType,`=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*G${existingClient_cDashboard.length + 9}`, cAmount, eRateType, `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*J${existingClient_cDashboard.length + 9}`, eAmount];
    }
  }

  existingClient_cDashboard.push([name, status, ...inputValuesDashboard, assetLink, briefingLink, deliverableLink]);
  try {
    cDashboard.getRange(9, 3, cDashboardLastRow - 8, 11).clearContent();
  } catch {
    cDashboard.getRange(9, 3, 5, 11).clearContent();
  }
  cDashboard.getRange(9, 3, existingClient_cDashboard.length, 11).setValues(existingClient_cDashboard);

  let existingRevision_cDashboard = [];
  if (rCurrency || rAmount) {
    try {
      const existingRevision = cDashboard.getRange(9, 16, cDashboardLastRow - 8, 3);
      let values = existingRevision.getValues();
      let formulas = existingRevision.getFormulas();

      if (values.length > 0) {
        let correctValues = [];
        let correctFormulas = [];

        for (let i = 0; i < values.length; i++) {
          const rowV = values[i];
          const rowF = formulas[i];
          if (rowV[0] !== "" || rowV.slice(1).every(value => value !== "")) {
            correctValues.push(rowV);
            correctFormulas.push(rowF);
          }
        }

        values = correctValues;
        formulas = correctFormulas;
      }

      existingRevision_cDashboard = values.map((row, i) => row.map((value, j) => {

        if (formulas[i][j] !== "" && j === 1) {
          return `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*R${i + 9}`;
        } else if (formulas[i][j] !== "" && j === 2) {
          return `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*Q${i + 9}`;
        } else {
          return value;
        }

      }));
    } catch {
      existingRevision_cDashboard = [];
    }

    let inputValuesRevisionDashboard = [];
    if (rCurrency.toUpperCase() === String(pCurrency).toUpperCase()) {
      inputValuesRevisionDashboard = [name, rAmount, `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*Q${existingRevision_cDashboard.length + 9}`];
    } else if (rCurrency.toUpperCase() === String(sCurrency).toUpperCase()) {
      inputValuesRevisionDashboard = [name, `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*R${existingRevision_cDashboard.length + 9}`, rAmount];
    }

    existingRevision_cDashboard.push(inputValuesRevisionDashboard);
    try {
      cDashboard.getRange(9, 16, cDashboardLastRow - 8, 3).clearContent();
    } catch {
      cDashboard.getRange(9, 16, 5, 3).clearContent();
    }
    cDashboard.getRange(9, 16, existingRevision_cDashboard.length, 3).setValues(existingRevision_cDashboard);
  }

  SpreadsheetApp.flush();
  let fourAmounts = [];
  let bothAmounts = [];

  if (rCurrency || rAmount) {
    try {
      const amounts = cDashboard.getRange(9, 6, cDashboardLastRow - 8, 5).getValues().filter(row => row[0] !== "" || row[1] !== "" || row[3] !== "" || row[4] !== "").slice(existingClient_cDashboard.length - 1).flat();
      fourAmounts = [amounts[0], amounts[1], amounts[3], amounts[4]];
      bothAmounts = cDashboard.getRange(9, 17, cDashboardLastRow - 8, 2).getValues().filter(row => row[0] !== "" || row[1] !== "").slice(existingRevision_cDashboard.length - 1).flat();
    } catch {
      fourAmounts = ["---", "---", "---", "---"];
      bothAmounts = ["---", "---"];
    }
  } else {
    try {
      const amounts = cDashboard.getRange(9, 6, cDashboardLastRow - 8, 5).getValues().filter(row => row[0] !== "" || row[1] !== "" || row[3] !== "" || row[4] !== "").slice(existingClient_cDashboard.length - 1).flat();
      fourAmounts = [amounts[0], amounts[1], amounts[3], amounts[4]];
      rCurrency = "---";
      bothAmounts = ["---", "---"];
    } catch {
      fourAmounts = ["---", "---", "---", "---"];
      rCurrency = "---";
      bothAmounts = ["---", "---"];
    }
  }

  const dFile = databaseFile();
  const cSettings  = dFile.getSheetByName("CLIENT-SETTINGS");

  if (!cSettings) {
    throw new Error("The \"PERSONNEL-SETTINGS\" sheet is missing from your Database file. Please use the Refresh option to restore the file's settings. If the issue persists, you may use Reset; however, please be aware that this may overwrite or modify existing changes.");
  }

  const cSettingsLastRow = cSettings.getLastRow();
  let existingClient_cSettings = [];
  try {
    existingClient_cSettings = cSettings.getRange(7, 1, cSettingsLastRow - 6, 18).getValues().filter(row => row[0] !== "" || row.slice(1).every(value => value !== ""));
  } catch {
    existingClient_cSettings = [];
  }

  existingClient_cSettings.push([name, status, closer, cRateType, cCurrency, fourAmounts[0], fourAmounts[1], eRateType, eCurrency, fourAmounts[2], fourAmounts[3], assetLink, briefingLink, deliverableLink, rCurrency, ...bothAmounts, name.toUpperCase()]);  

  try {
    cSettings.getRange(7, 1, cSettingsLastRow - 6, 18).clearContent();
  } catch {
    cSettings.getRange(7, 1, 5, 18).clearContent();
  }

  cSettings.getRange(7, 1, existingClient_cSettings.length, 18).setValues(existingClient_cSettings);

  const pFile = productionFile();
  const clientSheet = pFile.getSheetByName(name.toUpperCase());
  if (!clientSheet) {
    const template = pFile.getSheetByName("[CLIENT TEMPLATE]");
    const newTracker = template.copyTo(pFile);
    newTracker.showSheet();
    newTracker.setName(name.toUpperCase());
    newTracker.getRange("A1").setValue(name);
  } else {
    clientSheet.getRange("A1").setValue(name);
  } 

  let inputDetails;
  let inputClient_Personnel;
  let inputTypes;
  if (rCurrency !== "---" && rAmount !== "---") {
    inputDetails = [[name, newLifecycle[0], status], [name, newLifecycle[1], cRateType, cCurrency, fourAmounts[0], fourAmounts[1]], [name, newLifecycle[2], eRateType, eCurrency, fourAmounts[2], fourAmounts[3]], [name, newLifecycle[3], assetLink, briefingLink, deliverableLink], [name, newLifecycle[4], rCurrency, ...bothAmounts]];
    inputClient_Personnel = ["client", "client", "personnel", "client", "client"];
    inputTypes = ["statusHis", "rateHis", "rateHis", "linkHis", "revisionHis"];
  } else {
    inputDetails = [[name, newLifecycle[0], status], [name, newLifecycle[1], cRateType, cCurrency, fourAmounts[0], fourAmounts[1]], [name, newLifecycle[2], eRateType, eCurrency, fourAmounts[2], fourAmounts[3]], [name, newLifecycle[3], assetLink, briefingLink, deliverableLink]];
    inputClient_Personnel = ["client", "client", "personnel", "client"];
    inputTypes = ["statusHis", "rateHis", "rateHis", "linkHis"];
  }

  historicalRecords(inputDetails, inputClient_Personnel, inputTypes);

  return "Client successfully created. A corresponding tracker has been generated and is ready for use.";

}*/


function preInsertNewPersonnels(personnelType) {
  const html = HtmlService.createTemplateFromFile("InsertPersonnel");
  html.mode = personnelType;
  
  if (personnelType.toUpperCase() === "PERSONNEL") {
    SpreadsheetApp.getUi().showModalDialog(html.evaluate().setHeight(350).setWidth(500), "Inserting New Personnel");
  } else if (personnelType.toUpperCase() === "OWNER") {
    SpreadsheetApp.getUi().showModalDialog(html.evaluate().setHeight(350).setWidth(500), "Inserting New Owner");
  } else if (personnelType.toUpperCase() === "EMPLOYEE") {
    SpreadsheetApp.getUi().showModalDialog(html.evaluate().setHeight(350).setWidth(500), "Inserting New Employee");
  }
}
function createNewPersonnel(name, personnelType, department, position, closerQuestion, status, phoneNumber, emailAddress, employmentType, rateType, finalCurrency, amount) {

  // Normalize values used repeatedly.
  const personnelTypeUpper = String(personnelType).toUpperCase();
  const employmentTypeUpper = String(employmentType).toUpperCase();

  // Determine the personnel workflow once.
  const isOwner = personnelTypeUpper === "OWNER";
  const isEmployee = personnelTypeUpper === "EMPLOYEE";
  const isRegularEmployee = isEmployee && employmentTypeUpper === "REGULAR";

  let previousLifecycles = [];

  if (isOwner) {

    previousLifecycles = previousHistoricalRecords(
      name,
      "personnel",
      ["statusHis", "personnelHis", "clientAcquisitionHis", "contactInformationHis"],
      "latestLifecycle"
    );

  } else if (isEmployee) {

    if (isRegularEmployee) {

      previousLifecycles = previousHistoricalRecords(
        name,
        "personnel",
        ["statusHis", "personnelHis", "clientAcquisitionHis", "contactInformationHis", "employmentHis", "regularHis"],
        "latestLifecycle"
      );

    } else {

      previousLifecycles = previousHistoricalRecords(
        name,
        "personnel",
        ["statusHis", "personnelHis", "clientAcquisitionHis", "contactInformationHis", "employmentHis"],
        "latestLifecycle"
      );

    }

  } else {

    throw new Error("The personnel type is invalid. Please use OWNER or EMPLOYEE.");

  }


  // Validate that the number of previous lifecycles matches the selected workflow.
  const expectedLifecycleCount = isOwner ? 4 : (isRegularEmployee ? 6 : 5);

  if (!Array.isArray(previousLifecycles) || previousLifecycles.length !== expectedLifecycleCount) {

    throw new Error("The previous lifecycle data does not match the expected personnel history structure. No changes were made.");

  }


  let newLifecycle = [];

  for (let i = 0; i < previousLifecycles.length; i++) {

    if (previousLifecycles[i].length < 1) {

      newLifecycle.push("Activated");

    } else if (previousLifecycles[i].toUpperCase() === "DELETED") {

      newLifecycle.push("Reactivated");

    } else {

      throw new Error("This personnel is already active in the database. Please verify the personnel list or use the Refresh function to update the displayed records. If the issue persists, you may use Reset; however, please be aware that this may overwrite or modify existing changes.");

    }

  }


  const personnels = getPersonnels(personnelType);
  const personnelNames = personnels.map(row => row[0]);

  // some() avoids creating another array just to perform the duplicate check.
  if (personnelNames.some(row => String(row).toUpperCase() === String(name).toUpperCase())) {

    throw new Error("This " + personnelType.toLowerCase() + " already exists in the list. No changes were made.");

  }


  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const pDashboard = activeFile.getSheetByName("PERSONNEL DASHBOARD");

  if (!pDashboard) {

    throw new Error("The \"PERSONNEL DASHBOARD\" sheet is missing from your Master Dashboard file. Please use the Refresh option to restore the file's settings. If the issue persists, you may use Reset; however, please be aware that this may overwrite or modify existing changes.");

  }


  const pDashboardLastRow = pDashboard.getLastRow();

  let existingPersonnel_pDashboard = [];

  try {

    existingPersonnel_pDashboard = pDashboard
      .getRange(9, 3, pDashboardLastRow - 8, 9)
      .getValues()
      .filter(row => row[0] !== "" || row.slice(1).every(value => value !== ""));

  } catch {

    existingPersonnel_pDashboard = [];

  }


  const dFile = databaseFile();
  const pSettings = dFile.getSheetByName("PERSONNEL-SETTINGS");
  const gSettings = dFile.getSheetByName("GENERAL-SETTINGS");

  if (!pSettings) {

    throw new Error("The \"PERSONNEL-SETTINGS\" sheet is missing from your Database file. Please use the Refresh option to restore the file's settings. If the issue persists, you may use Reset; however, please be aware that this may overwrite or modify existing changes.");

  }

  if (!gSettings) {

    throw new Error("The \"GENERAL-SETTINGS\" sheet is missing from your Database file. Please use the Refresh option to restore the file's settings. If the issue persists, you may use Reset; however, please be aware that this may overwrite or modify existing changes.");

  }


  const pSettingsLastRow = pSettings.getLastRow();

  let existingPersonnel_pSettings = [];

  try {

    existingPersonnel_pSettings = pSettings
      .getRange(7, 1, pSettingsLastRow - 6, 15)
      .getValues()
      .filter(row => row[0] !== "" || row.slice(1).every(value => value !== ""));

  } catch {

    existingPersonnel_pSettings = [];

  }


  if (!position) {

    position = "---";

  }


  if (!closerQuestion) {

    closerQuestion = "No";

  } else {

    closerQuestion = "Yes";

  }


  if (!employmentType) {

    employmentType = "---";

  }


  // OWNER
  if (isOwner) {

    existingPersonnel_pDashboard.push([
      name,
      personnelType,
      department,
      position,
      closerQuestion,
      status,
      employmentType,
      phoneNumber,
      emailAddress
    ]);

    existingPersonnel_pSettings.push([
      name,
      personnelType,
      department,
      position,
      closerQuestion,
      status,
      employmentType,
      "---",
      "---",
      "---",
      "---",
      "---",
      "---",
      phoneNumber,
      emailAddress
    ]);


    try {

      pDashboard.getRange(9, 3, pDashboardLastRow - 8, 9).clearContent();
      pSettings.getRange(7, 1, pSettingsLastRow - 6, 15).clearContent();

    } catch {

      pDashboard.getRange(9, 3, 5, 9).clearContent();
      pSettings.getRange(7, 1, 5, 15).clearContent();

    }


    pDashboard
      .getRange(9, 3, existingPersonnel_pDashboard.length, 9)
      .setValues(existingPersonnel_pDashboard);

    pSettings
      .getRange(7, 1, existingPersonnel_pSettings.length, 15)
      .setValues(existingPersonnel_pSettings);

  }


  // NON-REGULAR EMPLOYEE
  if (isEmployee && !isRegularEmployee) {

    if (!rateType) {

      rateType = "---";

    }

    if (!finalCurrency) {

      finalCurrency = "---";

    }

    if (!amount) {

      amount = "---";

    }


    existingPersonnel_pDashboard.push([
      name,
      personnelType,
      department,
      position,
      closerQuestion,
      status,
      employmentType,
      phoneNumber,
      emailAddress
    ]);

    existingPersonnel_pSettings.push([
      name,
      personnelType,
      department,
      position,
      closerQuestion,
      status,
      employmentType,
      "---",
      "---",
      "---",
      "---",
      name.toUpperCase(),
      emailAddress,
      phoneNumber,
      emailAddress
    ]);


    try {

      pDashboard.getRange(9, 3, pDashboardLastRow - 8, 9).clearContent();
      pSettings.getRange(7, 1, pSettingsLastRow - 6, 15).clearContent();

    } catch {

      pDashboard.getRange(9, 3, 5, 9).clearContent();
      pSettings.getRange(7, 1, 5, 15).clearContent();

    }


    pDashboard
      .getRange(9, 3, existingPersonnel_pDashboard.length, 9)
      .setValues(existingPersonnel_pDashboard);

    pSettings
      .getRange(7, 1, existingPersonnel_pSettings.length, 15)
      .setValues(existingPersonnel_pSettings);

  }


  let bothAmounts = [];


  // REGULAR EMPLOYEE
  if (isRegularEmployee) {

    if (!rateType) {

      rateType = "---";

    }

    if (!finalCurrency) {

      finalCurrency = "---";

    }

    if (!amount) {

      amount = "---";

    }


    const pCurrency = String(getPrimaryCurrency()).toUpperCase();
    const sCurrency = String(getSecondaryCurrency()).toUpperCase();
    const finalCurrencyUpper = String(finalCurrency).toUpperCase();


    if (finalCurrencyUpper !== pCurrency && finalCurrencyUpper !== sCurrency) {

      throw new Error("The employee's currency is invalid. It must match either the primary currency or the secondary currency configured in the system.");

    }


    let existingRegular_pDashboard = [];

    try {

      const existingRegular = pDashboard.getRange(
        9,
        14,
        pDashboardLastRow - 8,
        4
      );

      let values = existingRegular.getValues();
      let formulas = existingRegular.getFormulas();


      if (values.length > 0) {

        let correctValues = [];
        let correctFormulas = [];


        for (let i = 0; i < values.length; i++) {

          const rowV = values[i];
          const rowF = formulas[i];

          if (rowV[0] !== "" || rowV.slice(1).every(value => value !== "")) {

            correctValues.push(rowV);
            correctFormulas.push(rowF);

          }

        }


        values = correctValues;
        formulas = correctFormulas;

      }


      existingRegular_pDashboard = values.map((row, i) =>
        row.map((value, j) => {

          if (formulas[i][j] !== "" && j === 2) {

            return `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*Q${i + 9}`;

          } else if (formulas[i][j] !== "" && j === 3) {

            return `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*P${i + 9}`;

          } else {

            return value;

          }

        })
      );


    } catch {

      existingRegular_pDashboard = [];

    }


    let regularsInput = [];


    if (finalCurrencyUpper === pCurrency) {

      regularsInput = [
        name,
        rateType,
        amount,
        `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*P${existingRegular_pDashboard.length + 9}`
      ];

    } else if (finalCurrencyUpper === sCurrency) {

      regularsInput = [
        name,
        rateType,
        `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*Q${existingRegular_pDashboard.length + 9}`,
        amount
      ];

    }


    existingPersonnel_pDashboard.push([
      name,
      personnelType,
      department,
      position,
      closerQuestion,
      status,
      employmentType,
      phoneNumber,
      emailAddress
    ]);

    existingRegular_pDashboard.push(regularsInput);


    try {

      pDashboard.getRange(9, 3, pDashboardLastRow - 8, 9).clearContent();
      pDashboard.getRange(9, 14, pDashboardLastRow - 8, 4).clearContent();

    } catch {

      pDashboard.getRange(9, 3, 5, 9).clearContent();
      pDashboard.getRange(9, 14, 5, 4).clearContent();

    }


    pDashboard
      .getRange(9, 3, existingPersonnel_pDashboard.length, 9)
      .setValues(existingPersonnel_pDashboard);

    pDashboard
      .getRange(9, 14, existingRegular_pDashboard.length, 4)
      .setValues(existingRegular_pDashboard);


    SpreadsheetApp.flush();


    try {

      bothAmounts = pDashboard
        .getRange(9, 16, pDashboardLastRow - 8, 2)
        .getValues()
        .filter(row => row[0] !== "" || row[1] !== "")
        .slice(existingRegular_pDashboard.length - 1)
        .flat();

    } catch {

      bothAmounts = [];

    }


    existingPersonnel_pSettings.push([
      name,
      personnelType,
      department,
      position,
      closerQuestion,
      status,
      employmentType,
      rateType,
      finalCurrency,
      ...bothAmounts,
      name.toUpperCase(),
      emailAddress,
      phoneNumber,
      emailAddress
    ]);


    try {

      pSettings.getRange(7, 1, pSettingsLastRow - 6, 15).clearContent();

    } catch {

      pSettings.getRange(7, 1, 5, 15).clearContent();

    }


    pSettings
      .getRange(7, 1, existingPersonnel_pSettings.length, 15)
      .setValues(existingPersonnel_pSettings);

  }

  const gSettingsLastRow = gSettings.getLastRow();
  const existingPositions = getPositions();
  let existingOtherPositions = [];
  try {
    existingOtherPositions = gSettings.getRange(16, 1, gSettingsLastRow - 15, 1).getValues().filter(row => row[0] !== "");
    gSettings.getRange(16, 1, gSettingsLastRow - 15, 1).clearContent();
  } catch {
    existingOtherPositions = [];
    gSettings.getRange(16, 1, 5, 1).clearContent();
  }
  if (!(existingPositions.map(row => row.toUpperCase().trim()).includes(position.toUpperCase().trim()))) {
    existingOtherPositions.push([position]);
  }
  if (existingOtherPositions.length > 0) {
    gSettings.getRange(16, 1, existingOtherPositions.length, 1).setValues(existingOtherPositions);
  }

  // Create an employee tracker only for probationary and contractual employees.
  const needsEmployeeTracker =
    isEmployee &&
    (employmentTypeUpper === "PROBATIONARY" || employmentTypeUpper === "CONTRACTUAL");


  if (needsEmployeeTracker) {

    const eFile = employeeFile();
    const employeeSheet = eFile.getSheetByName(name.toUpperCase());


    if (!employeeSheet) {

      const template = eFile.getSheetByName("[EMPLOYEE TEMPLATE]");

      if (!template) {

        throw new Error("The \"[EMPLOYEE TEMPLATE]\" sheet is missing from your Employee file. Please restore the template before creating an employee.");

      }


      const newTracker = template.copyTo(eFile);

      newTracker.showSheet();
      newTracker.setName(name.toUpperCase());
      newTracker.getRange("A1").setValue(name);


    } else {

      employeeSheet.getRange("A1").setValue(name);

    }

  }


  let inputDetails;
  let inputTypes;


  if (isOwner) {

    inputDetails = [
      [name, newLifecycle[0], status],
      [name, newLifecycle[1], personnelType, department, position],
      [name, newLifecycle[2], closerQuestion],
      [name, newLifecycle[3], phoneNumber, emailAddress]
    ];

    inputTypes = [
      "statusHis",
      "personnelHis",
      "clientAcquisitionHis",
      "contactInformationHis"
    ];


  } else if (isRegularEmployee) {

    inputDetails = [
      [name, newLifecycle[0], status],
      [name, newLifecycle[1], personnelType, department, position],
      [name, newLifecycle[2], closerQuestion],
      [name, newLifecycle[3], phoneNumber, emailAddress],
      [name, newLifecycle[4], employmentType],
      [name, newLifecycle[5], rateType, finalCurrency, ...bothAmounts]
    ];

    inputTypes = [
      "statusHis",
      "personnelHis",
      "clientAcquisitionHis",
      "contactInformationHis",
      "employmentHis",
      "regularHis"
    ];


  } else {

    inputDetails = [
      [name, newLifecycle[0], status],
      [name, newLifecycle[1], personnelType, department, position],
      [name, newLifecycle[2], closerQuestion],
      [name, newLifecycle[3], phoneNumber, emailAddress],
      [name, newLifecycle[4], employmentType]
    ];

    inputTypes = [
      "statusHis",
      "personnelHis",
      "clientAcquisitionHis",
      "contactInformationHis",
      "employmentHis"
    ];

  }

  historicalRecords(inputDetails, "personnel", inputTypes);

  if (personnelTypeUpper === "OWNER") {
    return "Owner personnel successfully created. You may see further details under Personnel Dashboard.";
  } else if (personnelTypeUpper === "EMPLOYEE") {
    if (employmentTypeUpper === "REGULAR") {
      return "Regular employee personnel successfully created. You may see further details under Personnel Dashboard.";
    } else if (employmentTypeUpper === "TRAINEE") {
      return "Trainee (employee) personnel successfully created. You may see further details under Personnel Dashboard.";
    } else if (employmentTypeUpper === "CONTRACTUAL" || employmentTypeUpper === "PROBATIONARY") {
      return "Employee personnel successfully created. A corresponding tracker has been generated and is ready for use.";
    }
  }

}
/*function createNewPersonnel(name, personnelType, department, position, closerQuestion, status, phoneNumber, emailAddress, employmentType, rateType, finalCurrency, amount) {

  let previousLifecycles = [];
  if (personnelType.toUpperCase() === "OWNER") {
    previousLifecycles = previousHistoricalRecords(name, "personnel", ["statusHis", "personnelHis", "clientAcquisitionHis", "contactInformationHis"], "latestLifecycle");
  } else if (personnelType.toUpperCase() === "EMPLOYEE") {
    if (employmentType.toUpperCase() === "REGULAR") {
      previousLifecycles = previousHistoricalRecords(name, "personnel", ["statusHis", "personnelHis", "clientAcquisitionHis", "contactInformationHis", "employmentHis", "regularHis"], "latestLifecycle");
    }
      previousLifecycles = previousHistoricalRecords(name, "personnel", ["statusHis", "personnelHis", "clientAcquisitionHis", "contactInformationHis", "employmentHis"], "latestLifecycle");
  }

  let newLifecycle = [];
  for (let i = 0; i < previousLifecycles.length; i++) {
    if (previousLifecycles[i].length < 1) {
      newLifecycle.push("Activated");
    } else if (previousLifecycles[i].toUpperCase() === "DELETED") {
      newLifecycle.push("Reactivated");
    } else {
      throw new Error("This personnel is already active in the database. Please verify the personnel list or use the Refresh function to update the displayed records. If the issue persists, you may use Reset; however, please be aware that this may overwrite or modify existing changes.");
    }
  }

  const personnels = getPersonnels(personnelType);
  const personnelNames = personnels.map(row => row[0]);

  if (personnelNames.map(row => row.toUpperCase()).includes(name.toUpperCase())) {
    throw new Error("This " + personnelType.toLowerCase() + " already exists in the list. No changes were made.");
  } 

  const activeFile = SpreadsheetApp.getActiveSpreadsheet();
  const pDashboard = activeFile.getSheetByName("PERSONNEL DASHBOARD");

  if (!pDashboard) {
    throw new Error("The \"PERSONNEL DASHBOARD\" sheet is missing from your Master Dashboard file. Please use the Refresh option to restore the file's settings. If the issue persists, you may use Reset; however, please be aware that this may overwrite or modify existing changes.");
  }

  const pDashboardLastRow = pDashboard.getLastRow();
  let existingPersonnel_pDashboard = [];
  try {
    existingPersonnel_pDashboard = pDashboard.getRange(9, 3, pDashboardLastRow - 8, 9).getValues().filter(row => row[0] !== ""  || row.slice(1).every(value => value !== ""));
  } catch {
    existingPersonnel_pDashboard = [];
  } 

  const dFile = databaseFile();
  const pSettings  = dFile.getSheetByName("PERSONNEL-SETTINGS");

  if (!pSettings) {
    throw new Error("The \"PERSONNEL-SETTINGS\" sheet is missing from your Database file. Please use the Refresh option to restore the file's settings. If the issue persists, you may use Reset; however, please be aware that this may overwrite or modify existing changes.");
  }

  const pSettingsLastRow = pSettings.getLastRow();
  let existingPersonnel_pSettings = [];
  try {
    existingPersonnel_pSettings = pSettings.getRange(7, 1, pSettingsLastRow - 6, 15).getValues().filter(row => row[0] !== "" || row.slice(1).every(value => value !== ""));
  } catch {
    existingPersonnel_pSettings = [];
  } 

  if (!position) {
    position = "---";
  }

  if (!closerQuestion) {
    closerQuestion = "No";
  } else {
    closerQuestion = "Yes";
  }

  if (!employmentType) {
    employmentType = "---"
  } 

  if (personnelType.toUpperCase() === "OWNER") {
    existingPersonnel_pDashboard.push([name, personnelType, department, position, closerQuestion, status, employmentType, phoneNumber, emailAddress]);
    existingPersonnel_pSettings.push([name, personnelType, department, position, closerQuestion, status, employmentType, "---", "---", "---", "---", "---", "---", phoneNumber, emailAddress]);

    try {
      pDashboard.getRange(9, 3, pDashboardLastRow - 8, 9).clearContent();
      pSettings.getRange(7, 1, pSettingsLastRow - 6, 15).clearContent();
    } catch {
      pDashboard.getRange(9, 3, 5, 9).clearContent();
      pSettings.getRange(7, 1, 5, 15).clearContent();
    }

    pDashboard.getRange(9, 3, existingPersonnel_pDashboard.length, 9).setValues(existingPersonnel_pDashboard);
    pSettings.getRange(7, 1, existingPersonnel_pSettings.length, 15).setValues(existingPersonnel_pSettings);
  } 

  if (!rateType) {
    rateType = "---";
  }

  if (!finalCurrency) {
    finalCurrency = "---";
  }

  if (!amount) {
    amount = "---";
  } 

  if (personnelType.toUpperCase() === "EMPLOYEE" && employmentType.toUpperCase() !== "REGULAR") {
    existingPersonnel_pDashboard.push([name, personnelType, department, position, closerQuestion, status, employmentType, phoneNumber, emailAddress]);
    existingPersonnel_pSettings.push([name, personnelType, department, position, closerQuestion, status, employmentType, "---", "---", "---", "---", name.toUpperCase(), emailAddress, phoneNumber, emailAddress]);

    try {
      pDashboard.getRange(9, 3, pDashboardLastRow - 8, 9).clearContent();
      pSettings.getRange(7, 1, pSettingsLastRow - 6, 15).clearContent();
    } catch {
      pDashboard.getRange(9, 3, 5, 9).clearContent();
      pSettings.getRange(7, 1, 5, 15).clearContent();
    } 

    pDashboard.getRange(9, 3, existingPersonnel_pDashboard.length, 9).setValues(existingPersonnel_pDashboard);
    pSettings.getRange(7, 1, existingPersonnel_pSettings.length, 15).setValues(existingPersonnel_pSettings);
  } 

  let bothAmounts = [];
  if (personnelType.toUpperCase() === "EMPLOYEE" && employmentType.toUpperCase() === "REGULAR") {
    const pCurrency = getPrimaryCurrency();
    const sCurrency =  getSecondaryCurrency();

    let existingRegular_pDashboard = [];
    try {
      const existingRegular = pDashboard.getRange(9, 14, pDashboardLastRow - 8, 4);
      let values = existingRegular.getValues();
      let formulas = existingRegular.getFormulas();

      if (values.length > 0) {
        let correctValues = [];
        let correctFormulas = [];

        for (let i = 0; i < values.length; i++) {
          const rowV = values[i];
          const rowF = formulas[i];
          if (rowV[0] !== "" || rowV.slice(1).every(value => value !== "")) {
            correctValues.push(rowV);
            correctFormulas.push(rowF);
          }
        }

        values = correctValues;
        formulas = correctFormulas;
      }

      existingRegular_pDashboard = values.map((row, i) => row.map((value, j) => {

        if (formulas[i][j] !== "" && j === 2) {
          return `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*Q${i + 9}`;
        } else if (formulas[i][j] !== "" && j === 3) {
          return `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*P${i + 9}`;
        } else {
          return value;
        }

      }));
    } catch {
      existingRegular_pDashboard = [];
    } 

    let regularsInput = [];
    if (finalCurrency.toUpperCase() === pCurrency.toUpperCase()) {
      regularsInput = [name, rateType, amount, `=GOOGLEFINANCE("CURRENCY:${pCurrency}${sCurrency}")*P${existingRegular_pDashboard.length + 9}`];
    } else if (finalCurrency.toUpperCase() === sCurrency.toUpperCase()) {
      regularsInput = [name, rateType, `=GOOGLEFINANCE("CURRENCY:${sCurrency}${pCurrency}")*Q${existingRegular_pDashboard.length + 9}`, amount];
    } 

    existingPersonnel_pDashboard.push([name, personnelType, department, position, closerQuestion, status, employmentType, phoneNumber, emailAddress]);
    existingRegular_pDashboard.push(regularsInput);
    
    try {
      pDashboard.getRange(9, 3, pDashboardLastRow - 8, 9).clearContent();
      pDashboard.getRange(9, 14, pDashboardLastRow - 8, 4).clearContent();
    } catch {
      pDashboard.getRange(9, 3, 5, 9).clearContent();
      pDashboard.getRange(9, 14, 5, 4).clearContent();
    }
    
    pDashboard.getRange(9, 3, existingPersonnel_pDashboard.length, 9).setValues(existingPersonnel_pDashboard);
    pDashboard.getRange(9, 14, existingRegular_pDashboard.length, 4).setValues(existingRegular_pDashboard);
    
    SpreadsheetApp.flush();
    try {
      bothAmounts = pDashboard.getRange(9, 16, pDashboardLastRow - 8, 2).getValues().filter(row => row[0] !== "" || row[1] !== "").slice(existingRegular_pDashboard.length - 1).flat();
    } catch {
      bothAmounts = [];
    }

    existingPersonnel_pSettings.push([name, personnelType, department, position, closerQuestion, status, employmentType, rateType, finalCurrency, ...bothAmounts, name.toUpperCase(), emailAddress, phoneNumber, emailAddress]);

    try {
      pSettings.getRange(7, 1, pSettingsLastRow - 6, 15).clearContent();
    } catch {
      pSettings.getRange(7, 1, 5, 15).clearContent();
    }

    pSettings.getRange(7, 1, existingPersonnel_pSettings.length, 15).setValues(existingPersonnel_pSettings);
  } 

  if (personnelType.toUpperCase() === "EMPLOYEE" && (employmentType.toUpperCase() === "PROBATIONARY" || employmentType.toUpperCase() === "CONTRACTUAL")) {
    const eFile = employeeFile();

    const employeeSheet = eFile.getSheetByName(name.toUpperCase());
    if (!employeeSheet) {
      const template = eFile.getSheetByName("[EMPLOYEE TEMPLATE]");
      const newTracker = template.copyTo(eFile);
      newTracker.showSheet();
      newTracker.setName(name.toUpperCase());
      newTracker.getRange("A1").setValue(name);
    } else {
      employeeSheet.getRange("A1").setValue(name);
    } 
  }

  let inputDetails;
  let inputTypes;
  if (personnelType.toUpperCase() === "OWNER") {
    inputDetails = [[name, newLifecycle[0], status], [name, newLifecycle[1], personnelType, department, position], [name, newLifecycle[2], closerQuestion], [name, newLifecycle[3], phoneNumber, emailAddress]];
    inputTypes = ["statusHis", "personnelHis", "clientAcquisitionHis", "contactInformationHis"];
  } else if (personnelType.toUpperCase() === "EMPLOYEE") {
    if (employmentType.toUpperCase() === "REGULAR") {
      inputDetails = [[name, newLifecycle[0], status], [name, newLifecycle[1], personnelType, department, position], [name, newLifecycle[2], closerQuestion], [name, newLifecycle[3], phoneNumber, emailAddress], [name, newLifecycle[4], employmentType], [name, newLifecycle[5], rateType, finalCurrency, ...bothAmounts]];
      inputTypes = ["statusHis", "personnelHis", "clientAcquisitionHis", "contactInformationHis", "employmentHis", "regularHis"];
    }
    inputDetails = [[name, newLifecycle[0], status], [name, newLifecycle[1], personnelType, department, position], [name, newLifecycle[2], closerQuestion], [name, newLifecycle[3], phoneNumber, emailAddress], [name, newLifecycle[4], employmentType]];
    inputTypes = ["statusHis", "personnelHis", "clientAcquisitionHis", "contactInformationHis", "employmentHis"];
  }

  historicalRecords(inputDetails, "personnel", inputTypes);

}*/


function insertNewPersonnels() {
  preInsertNewPersonnels("personnel");
}
function insertNewOwners() {
  preInsertNewPersonnels("owner");
}
function insertNewEmployees() {
  preInsertNewPersonnels("employee");
}


