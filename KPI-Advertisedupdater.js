function updateAdvertisedCount() {
  // Open the "Inventory" sheet and KPI sheet
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inventorySheet = ss.getSheetByName("Inventory");
  const kpiSheet = ss.getSheetByName("KPI");

  // Get the range of Column A in the "Inventory" sheet
  const lastRow = inventorySheet.getLastRow();
  const columnAValues = inventorySheet.getRange(1, 1, lastRow);
  const backgrounds = columnAValues.getBackgrounds();

  // Initialize a counter for Yellow or Green background rows
  let advertisedCount = 0;

  // Iterate through Column A
  for (let i = 0; i < backgrounds.length; i++) {
    const cellBackground = backgrounds[i][0].toLowerCase();

    // Check if the background color is Yellow or Green
    if (cellBackground === '#ffff00' || cellBackground === '#00ff00') {
      advertisedCount++;
    }
  }

  // Update the 'Advertised' field in the KPI sheet (cells H17:I19)
  kpiSheet.getRange('H17:I19').setValue(advertisedCount);
}

