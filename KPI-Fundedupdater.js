function updateFundedCount() {
  // Open the Spreadsheet
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const currentDate = new Date();
  const currentYear = currentDate.getFullYear();
  const currentMonth = currentDate.getMonth(); // 0 = January, 1 = February, etc.

  // Dynamically reference the correct sheet
  const soldSheet = ss.getSheetByName(`SOLD ${currentYear}`);
  const kpiSheet = ss.getSheetByName("KPI");

  // Ensure the sheet exists
  if (!soldSheet) {
    Logger.log(`Sheet SOLD ${currentYear} does not exist.`);
    return;
  }

  // Get data from Column A and its background colors
  const lastRow = soldSheet.getLastRow();
  const columnARange = soldSheet.getRange(1, 1, lastRow);
  const columnAValues = columnARange.getValues();
  const columnABackgrounds = columnARange.getBackgrounds();

  let counting = false;
  let fundedCount = 0;

  // Iterate through Column A
  for (let i = 0; i < columnAValues.length; i++) {
    const cellValue = columnAValues[i][0];
    const cellBackground = columnABackgrounds[i][0];

    // Skip rows with Dark Gray 2 background (#999999)
    if (cellBackground === "#999999") {
      Logger.log(`Skipping row ${i + 1} due to Dark Gray 2 background.`);
      continue;
    }

    // Check if the cell value is a valid date
    if (Object.prototype.toString.call(cellValue) === '[object Date]' && !isNaN(cellValue)) {
      const cellMonth = cellValue.getMonth();
      const cellYear = cellValue.getFullYear();

      // Start counting for the current month and year
      if (cellMonth === currentMonth && cellYear === currentYear) {
        counting = true;
        continue;
      }

      // Stop counting when reaching the next section
      if (counting && (cellMonth !== currentMonth || cellYear !== currentYear)) {
        break;
      }
    }

    // Count all numbers in the valid section
    if (counting && typeof cellValue === 'number') {
      Logger.log(`Adding ${cellValue} to fundedCount at Row ${i + 1}`);
      fundedCount += cellValue;
    }
  }

  // Update the 'Funded' field in the KPI sheet (cells G5:I7)
  kpiSheet.getRange('G5:I7').setValue(fundedCount);

  Logger.log(`Final Funded Count: ${fundedCount}`);
}







