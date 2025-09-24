function updateAvgTotalCost() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inventorySheet = ss.getSheetByName("Inventory");
  const kpiSheet = ss.getSheetByName("KPI");

  // Get all values from Column H in the Inventory sheet
  const columnHValues = inventorySheet.getRange(1, 8, inventorySheet.getLastRow(), 1).getValues();

  // Filter out non-numeric or empty values
  const numericValues = columnHValues
    .flat() // Flatten the 2D array into 1D
    .filter(value => !isNaN(value) && value !== "");

  // Calculate the average
  const avgTotalCost = numericValues.length
    ? numericValues.reduce((sum, value) => sum + value, 0) / numericValues.length
    : 0;

  // Format the average to 2 decimal places and add a $ symbol
  const avgFormatted = `$${avgTotalCost.toFixed(2)}`;

  // Write the result to D21:E23 in the KPI sheet
  kpiSheet.getRange("D21:E23").setValue(avgFormatted);
}


