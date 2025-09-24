function updateAvgDaysInService() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inventorySheet = ss.getSheetByName("Inventory");
  const kpiSheet = ss.getSheetByName("KPI");

  // Get data from the relevant columns
  const lastRow = inventorySheet.getLastRow();
  const columnLValues = inventorySheet.getRange(1, 12, lastRow, 1).getValues(); // Column L
  const columnUValues = inventorySheet.getRange(1, 21, lastRow, 1).getValues(); // Column U
  const columnUBackgrounds = inventorySheet.getRange(1, 21, lastRow, 1).getBackgrounds(); // Column U backgrounds

  // Initialize an array to store valid values
  const validValues = [];

  // Iterate through each row
  for (let i = 0; i < lastRow; i++) {
    const status = columnLValues[i][0];
    const value = columnUValues[i][0];
    const bgColor = columnUBackgrounds[i][0].toLowerCase();

    // Skip rows where Column L is "Shipping In"
    if (status === "Shipping In") continue;

    // Include rows where Column U's background is white or red and value is numeric
    if ((bgColor === "#ffffff" || bgColor === "#ff0000") && !isNaN(value) && value !== "") {
      validValues.push(Number(value));
    }
  }

  // Calculate the average
  const avgDaysInService = validValues.length
    ? Math.round(validValues.reduce((sum, num) => sum + num, 0) / validValues.length)
    : 0;

  // Write the result to F21:G23 in the KPI sheet
  kpiSheet.getRange("F21:G23").setValue(avgDaysInService);
}


