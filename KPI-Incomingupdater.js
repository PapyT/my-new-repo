function updateIncomingCount() {
  // Open the "Inventory" sheet and KPI sheet
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inventorySheet = ss.getSheetByName("Inventory");
  const kpiSheet = ss.getSheetByName("KPI");

  // Get the range of Column L in the "Inventory" sheet
  const lastRow = inventorySheet.getLastRow();
  const columnLValues = inventorySheet.getRange(1, 12, lastRow).getValues();

  // Initialize a counter for "Shipping In"
  let incomingCount = 0;

  // Iterate through Column L
  for (let i = 0; i < columnLValues.length; i++) {
    const cellValue = columnLValues[i][0];
    
    // Count occurrences of "Shipping In"
    if (typeof cellValue === 'string' && cellValue.trim().toLowerCase() === 'shipping in') {
      incomingCount++;
    }
  }

  // Update the 'Incoming' field in the KPI sheet (cells F9:G11)
  kpiSheet.getRange('F9:G11').setValue(incomingCount);
}
		