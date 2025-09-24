function updateAvgDaysAdvertised() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inventorySheet = ss.getSheetByName("Inventory");
  const kpiSheet = ss.getSheetByName("KPI");

  // Get data from Column U
  const lastRow = inventorySheet.getLastRow();
  const columnUValues = inventorySheet.getRange(1, 21, lastRow, 1).getValues(); // Column U values
  const columnUBackgrounds = inventorySheet.getRange(1, 21, lastRow, 1).getBackgrounds(); // Column U backgrounds

  // Initialize an array to store valid values
  const validValues = [];

  // Define acceptable background colors
  const validColors = ["#00ff00", "#ffff00", "#ff00ff"]; // Green, Yellow, Magenta (adjust as needed)

  // Iterate through each row
  for (let i = 0; i < lastRow; i++) {
    const value = columnUValues[i][0];
    const bgColor = columnUBackgrounds[i][0].toLowerCase();

    // Include rows where Column U's background is Green, Yellow, or Magenta and value is numeric
    if (validColors.includes(bgColor) && !isNaN(value) && value !== "") {
      validValues.push(Number(value));
    }
  }

  // Calculate the average
  const avgDaysAdvertised = validValues.length
    ? Math.round(validValues.reduce((sum, num) => sum + num, 0) / validValues.length)
    : 0;

  // Write the result to H21:I23 in the KPI sheet
  kpiSheet.getRange("H21:I23").setValue(avgDaysAdvertised);
}

