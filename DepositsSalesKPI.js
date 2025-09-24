function updateDepositsKPI(e) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  
  // Get both sheets
  const inventorySheet = spreadsheet.getSheetByName("Inventory");
  const salesSheet = spreadsheet.getSheetByName("Sales");
  if (!inventorySheet || !salesSheet) {
    Logger.log("Missing sheet: Inventory = " + !!inventorySheet + ", Sales = " + !!salesSheet);
    return;
  }

  // Check if edit occurred in the Inventory sheet
  const editedSheet = e.source.getActiveSheet();
  if (editedSheet.getName() !== "Inventory") {
    Logger.log("Edit occurred in a different sheet: " + editedSheet.getName());
    return;
  }

  // Get the edited row
  const editedRange = e.range;
  const editedRow = editedRange.getRow();
  const startRow = 2;
  const endRow = 1000;

  if (editedRow < startRow || editedRow > endRow) {
    Logger.log("Edit outside range: Row " + editedRow);
    return;
  }

  const salesmanCol = 23; // Column W (Salesman Sold) in Inventory
  const stageCol = 26;    // Column Z (hidden stage tracker) in Inventory
  const greenColor = "#00ff00";

  // KPI locations in SALES sheet
  const kpiLocations = {
    michael: "F13",  // F13:G15 merged for Michael
    jake: "K13",     // K13:L15 merged for Jake (Reynolds)
    scott: "P13",    // P13:Q15 merged for scott
    totals: "A13"    // A13:B15 merged for Sales Totals
  };

  // Get data for the edited row from Inventory sheet
  const rowData = inventorySheet.getRange(editedRow, 1, 1, stageCol).getValues()[0];
  const rowBackgrounds = inventorySheet.getRange(editedRow, 1, 1, stageCol).getBackgrounds()[0];
  
  const salesman = rowData[salesmanCol - 1].toString().trim();
  const lastStage = rowData[stageCol - 1].toString().trim();
  const rowColor = rowBackgrounds[0]; // Column A background in Inventory

  Logger.log(`Row ${editedRow}: Salesman = '${salesman}', Row Color = '${rowColor}', Last Stage = '${lastStage}'`);

  // Map salesman to their key
  let salesmanKey;
if (salesman === "Michael" || salesman === "Mike") salesmanKey = "michael";
else if (salesman === "Reynolds") salesmanKey = "jake";
else if (salesman === "Scott") salesmanKey = "scott";
else {
  Logger.log(`Row ${editedRow}: Salesman '${salesman}' not recognized.`);
  return;
}

  // Check conditions for Deposits
  if (
    rowColor === greenColor &&        // Green background in Column A (Inventory)
    salesman &&                       // Salesman Sold is filled
    lastStage !== "deposited"         // Not already counted
  ) {
    Logger.log(`Row ${editedRow}: Conditions met for ${salesmanKey}. Incrementing Deposits.`);

    // Increment the Deposits KPI in SALES sheet
    const depositsCell = salesSheet.getRange(kpiLocations[salesmanKey]);
    const currentDeposits = Number(depositsCell.getValue()) || 0;
    Logger.log(`Row ${editedRow}: Before increment - ${salesmanKey} Deposits = ${currentDeposits}`);
    depositsCell.setValue(currentDeposits + 1);
    SpreadsheetApp.flush();
    const newDeposits = Number(depositsCell.getValue());
    Logger.log(`Row ${editedRow}: After increment - ${salesmanKey} Deposits = ${newDeposits}`);

    // Mark as deposited in Column Z (Inventory sheet)
    inventorySheet.getRange(editedRow, stageCol).setValue("deposited");
    SpreadsheetApp.flush();
    Logger.log(`Row ${editedRow}: Marked as deposited in Z${editedRow}`);

    // Update Sales Totals for Deposits in SALES sheet
    const salesmen = ["michael", "jake", "scott"];
    let totalDeposits = 0;
    for (const salesman of salesmen) {
      const value = Number(salesSheet.getRange(kpiLocations[salesman]).getValue()) || 0;
      totalDeposits += value;
      Logger.log(`Salesman ${salesman}: Deposits = ${value}`);
    }
    const totalsCell = salesSheet.getRange(kpiLocations.totals);
    totalsCell.setValue(totalDeposits);
    SpreadsheetApp.flush();
    Logger.log(`Row ${editedRow}: Total Deposits set to ${totalDeposits}. Final value in ${kpiLocations.totals} = ${totalsCell.getValue()}`);
  } else {
    Logger.log(`Row ${editedRow}: Conditions not met. Color: ${rowColor === greenColor}, Salesman: ${!!salesman}, Stage: ${lastStage !== "deposited"}`);
  }
}

// Function to set up the installable trigger (run this once)
function setupDepositsTrigger() {
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === "updateDepositsKPI") {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  ScriptApp.newTrigger("updateDepositsKPI")
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit()
    .create();
}