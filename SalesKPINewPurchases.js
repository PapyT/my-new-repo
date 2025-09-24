function updateNewPurchasesFromInventory() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const kpiSheet = spreadsheet.getSheetByName("KPI");
  const salesSheet = spreadsheet.getSheetByName("Sales");
  const leadsSheet = spreadsheet.getSheetByName("Leads");

  if (!kpiSheet || !salesSheet || !leadsSheet) {
    Logger.log("Missing sheets: KPI = " + !!kpiSheet + ", Sales = " + !!salesSheet + ", Leads = " + !!leadsSheet);
    return;
  }

  // Get current date
  const today = new Date();
  const currentMonthIndex = today.getMonth(); // 0-based (0=Jan, 1=Feb, 2=Mar, 3=Apr, etc.)
  Logger.log(`Today: ${today}, Current Month Index: ${currentMonthIndex} (Month ${currentMonthIndex + 1})`);

  // Get value from KPI sheet cell D9
  const kpiValue = kpiSheet.getRange("D9").getValue();
  salesSheet.getRange("C13").setValue(kpiValue);
  
  // Initialize sales counts
  let salesCounts = {
    michael: 0,
    reynolds: 0,
    scott: 0
  };

  // Get all data from Leads sheet
  const lastRow = leadsSheet.getLastRow();
  Logger.log(`Total rows in Leads sheet: ${lastRow}`);
  
  if (lastRow > 0) {
    const dataRange = leadsSheet.getRange(1, 1, lastRow, 22); // Up to column V (22nd column)
    const data = dataRange.getValues();
    const backgroundColors = dataRange.getBackgrounds();

    let monthCounter = -1; // Start before January
    let inCurrentMonth = false;

    // Process each row in Leads sheet
    for (let i = 0; i < data.length; i++) {
      const rowBackground = backgroundColors[i][0];
      Logger.log(`Row ${i + 1}: Background = ${rowBackground}, Value A = ${data[i][0]}, T = ${data[i][19]}, U = ${data[i][20]}, V = ${data[i][21]}`);

      // Check for dark blue row (#073763)
      if (rowBackground === "#073763") {
        monthCounter++;
        Logger.log(`Row ${i + 1}: Dark blue found, monthCounter = ${monthCounter}`);

        // If we were in the current month, stop when we hit the next dark blue
        if (inCurrentMonth) {
          Logger.log(`Row ${i + 1}: End of current month section`);
          break;
        }

        // Check if this is the start of the current month
        if (monthCounter === currentMonthIndex) {
          inCurrentMonth = true;
          Logger.log(`Row ${i + 1}: Start of current month (month ${monthCounter + 1})`);
        }
        continue;
      }

      // Count sales if we're in the current month
      if (inCurrentMonth) {
        Logger.log(`Row ${i + 1}: In current month, checking sales...`);
        
        const michaelValue = data[i][19];
        const reynoldsValue = data[i][20];
        const scottValue = data[i][21];

        if (michaelValue === 1 || michaelValue === "1") {
          salesCounts.michael++;
          Logger.log(`Row ${i + 1}: Michael count increased to ${salesCounts.michael}`);
        }
        if (reynoldsValue === 1 || reynoldsValue === "1") {
          salesCounts.reynolds++;
          Logger.log(`Row ${i + 1}: Reynolds count increased to ${salesCounts.reynolds}`);
        }
        if (scottValue === 1 || scottValue === "1") {
          salesCounts.scott++;
          Logger.log(`Row ${i + 1}: Scott count increased to ${salesCounts.scott}`);
        }
      }
    }
  }

  // Update Sales sheet
  salesSheet.getRange("H13").setValue(salesCounts.michael);
  salesSheet.getRange("M13").setValue(salesCounts.reynolds);
  salesSheet.getRange("R13").setValue(salesCounts.scott);

  // Final logging
  Logger.log(`Final counts - Michael: ${salesCounts.michael}, Reynolds: ${salesCounts.reynolds}, Scott: ${salesCounts.scott}`);
  Logger.log(`Updated Sales!C13 with value ${kpiValue} from KPI!D9`);
}