function updateNewPurchaseCount() {
  // Open the "Leads" sheet and KPI sheet
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const leadsSheet = ss.getSheetByName("Leads");
  const kpiSheet = ss.getSheetByName("KPI");

  // Get the current month and year
  const currentDate = new Date();
  const currentMonth = currentDate.getMonth(); // 0 = January, 1 = February, etc.
  const currentYear = currentDate.getFullYear();

  // Get the range of Column A in the "Leads" sheet
  const lastRow = leadsSheet.getLastRow();
  const columnAValues = leadsSheet.getRange(1, 1, lastRow).getValues();
  const columnABackgrounds = leadsSheet.getRange(1, 1, lastRow).getBackgrounds();

  // Initialize a flag to find the current month and a counter for Cyan rows
  let counting = false;
  let cyanRowCount = 0;

  // Iterate through Column A
  for (let i = 0; i < columnAValues.length; i++) {
    const cellValue = columnAValues[i][0];
    const cellBackground = columnABackgrounds[i][0];

    // Check if the cell value is a date
    if (Object.prototype.toString.call(cellValue) === '[object Date]' && !isNaN(cellValue)) {
      // Get the month and year from the cell value
      const cellMonth = cellValue.getMonth();
      const cellYear = cellValue.getFullYear();

      // If we find the current month, set the counting flag to true
      if (cellMonth === currentMonth && cellYear === currentYear) {
        counting = true;
        continue;
      }

      // If we encounter a different month and we were counting, stop
      if (counting && (cellMonth !== currentMonth || cellYear !== currentYear)) {
        break;
      }
    }

    // If we are in the correct month section, count cells with Cyan background color
    if (counting && cellBackground.toLowerCase() === '#00ffff') {
      cyanRowCount++;
    }
  }

  // Update the 'New Purchase' field in the KPI sheet (cells D9:E11)
  kpiSheet.getRange('D9:E11').setValue(cyanRowCount);
}
