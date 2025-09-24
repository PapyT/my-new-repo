function updatePendingCount() {
  // Open the Inventory sheet and KPI sheet
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inventorySheet = ss.getSheetByName("Inventory");
  const kpiSheet = ss.getSheetByName("KPI");

  // Get the data range for Column A (excluding header if any)
  const lastRow = inventorySheet.getLastRow();
  const columnARange = inventorySheet.getRange(2, 1, lastRow - 1); // Starting from row 2, assuming row 1 is a header
  const backgrounds = columnARange.getBackgrounds();

  // Count the number of rows in Column A that have a green background
  let greenRowCount = 0;

  for (let i = 0; i < backgrounds.length; i++) {
    if (backgrounds[i][0].toLowerCase() === '#00ff00') {
      greenRowCount++;
    }
  }

  // Update the 'Pending' field in the KPI sheet (cells D5:F7)
  kpiSheet.getRange('D5:F7').setValue(greenRowCount);
}

// Installable trigger to update on change
function createOnEditTrigger() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ScriptApp.newTrigger('updatePendingCount')
    .forSpreadsheet(ss)
    .onEdit()
    .create();
}
