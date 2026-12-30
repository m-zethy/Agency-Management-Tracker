// UNIVERSAL FUNCTIONS AND VARIABLES ================================================================================================

function productionFile() {
  const refLinkProdMan = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F8").getValue().split("/");
  const refIDProdMan = refLinkProdMan[5];
  return SpreadsheetApp.openById(refIDProdMan);
}

function employeeFile() {
  const refLinkEmpTra = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("REFERENTIAL TAB").getRange("F11").getValue().split("/");
  const refIDEmpTra = refLinkEmpTra[5];
  return SpreadsheetApp.openById(refIDEmpTra);
}


// MAIN FUNCTIONS - ON EDIT ===========================================================================================


function statusChange(e) {

  const eFile = e.range.getSheet();
  const columnOfChange = e.range.getColumn();
  if (columnOfChange !== 9) return;
  const rowOfChange = e.range.getRow();
  if (rowOfChange < 6) return;

  const employeeE = eFile.getRange(1, 1).getValue();
  const statusE = eFile.getRange(rowOfChange, columnOfChange).getValue();
  const clientE = eFile.getRange(rowOfChange, columnOfChange - 5).getValue();
  const taskNameE = eFile.getRange(rowOfChange, columnOfChange - 7).getValue();
  const numberE = eFile.getRange(rowOfChange, columnOfChange - 8).getValue();

  const pFile = productionFile();
  const clientSheet = pFile.getSheetByName(clientE);

  const lastRow = clientSheet.getLastRow();

  const employeeP = clientSheet.getRange(6,7,lastRow-5,1).getValues();
  const taskNameP = clientSheet.getRange(6,2,lastRow-5,1).getValues();
  const numberP = clientSheet.getRange(6,1,lastRow-5,1).getValues();

  let findingRow = -1;

  for (let i = 0; i < taskNameP.length; i++) {
    if (taskNameP[i][0] === taskNameE && employeeP[i][0] === employeeE && numberP[i][0] === numberE) {
      findingRow = i + 6;
      break;
    }
  }

  if (findingRow > 0) {
    clientSheet.getRange(findingRow,8).setValue(statusE);
  }

}