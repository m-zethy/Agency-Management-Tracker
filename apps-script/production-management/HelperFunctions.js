// HELPER FUNCTIONS - SHEET ADJUSTMENTS ======================================================== //

function tableRowAdjustment(detailLength, add_minus, sheetName) {

  const sheet = databaseFile().getSheetByName(sheetName);

  if (!sheet) {
    alertDialog("errorUI", `The "${sheetName}" sheet was not found in the Database File.\nVerify its name or reset the Database File to restore the original setting configuration.\n\WARNING: resetting will permanently delete all archived data.`, "Database Configuration Error");
    throw new Error();
  }

  const minimumRow = 12;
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
    throw new Error;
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