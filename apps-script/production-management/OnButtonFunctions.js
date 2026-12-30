// WITH LOCK SERVICE - DONE
function divisionOfTasks() {

  const lock = LockService.getScriptLock();
  if(!lock.tryLock(0)) {
    alert("Auto Sync In Progress", "Automatic Synchronization is currently running. Please try again later.");
    return;
  }

  try {

    const clients = getClients().map(row => row[0].toUpperCase().trim());
    const pFile = productionFile();

    const inputSheet = pFile.getSheetByName("INPUT TASK");
    const lastRowInputSheet = inputSheet.getLastRow();

    if (lastRowInputSheet < 6) {
      throw new Error("There are no tasks inputted on the table. Please insert and try again.");
    }

    const inputtedTasks = inputSheet.getRange(6, 2, lastRowInputSheet - 5, 10).getValues();
    const inputtedTasksWithName = inputtedTasks.map(row => [...row, row[0].toUpperCase()]);

    // Logger.log(inputtedTasksWithName);

    const existingClientsOnTaskA = inputtedTasks.map(row => row[0]);
    const existingClientsOnTaskB = [...new Set(existingClientsOnTaskA)];
    const existingClientsOnTaskC = existingClientsOnTaskB.map(row => row.toUpperCase().trim());
  
    for (let i = 0; i < existingClientsOnTaskB.length; i++) {

      if (clients.includes(existingClientsOnTaskC[i])) {
        const filteredTasks = inputtedTasksWithName.filter(row => row[10] === existingClientsOnTaskC[i]);
        const readyTasks = filteredTasks.map(row => row.slice(0, 10));

        if (readyTasks.length === 0) continue;

        const clientSheet = pFile.getSheetByName(existingClientsOnTaskC[i]);      
        const lastRow = clientSheet.getLastRow();

        //let rowNumber = 0;

        try {
          const exists = clientSheet.getRange(6, 1, lastRow-5, 1).getValues().flat().filter(String);
        
          clientSheet.getRange(exists.length+6, 2, readyTasks.length, 2).setValues(readyTasks.map(row => [row[1], row[2]]));
          clientSheet.getRange(exists.length+6, 7, readyTasks.length, 5).setValues(readyTasks.map(row => [row[6], "Ready To Edit", "", row[7], row[8]]));
          clientSheet.getRange(exists.length+6, 14, readyTasks.length, 1).setValues(readyTasks.map(row => [row[9]]));
        } catch {
          clientSheet.getRange(6, 2, readyTasks.length, 2).setValues(readyTasks.map(row => [row[1], row[2]]));
          clientSheet.getRange(6, 7, readyTasks.length, 5).setValues(readyTasks.map(row => [row[6], "Ready To Edit", "", row[7], row[8]]));
          clientSheet.getRange(6, 14, readyTasks.length, 1).setValues(readyTasks.map(row => [row[9]]));
        }

      }

    }

    inputSheet.getRange(6, 2, lastRowInputSheet - 5, 10).clearContent();

    return "Inputted tasks have been successsfully allocated to their corresponding trackers.";

  } finally {

    lock.releaseLock();

  }

} // COMPLETE
