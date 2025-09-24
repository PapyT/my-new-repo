function updateDaysInInventory() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Inventory");

  const lastRow = sheet.getLastRow();
  const today = new Date();
  
  // Set today's time to midnight for accurate day difference calculation
  today.setHours(0, 0, 0, 0);

  const dateColumn = sheet.getRange(2, 20, lastRow - 1, 1).getValues(); // Column T (starting row 2)
  const daysInInventoryColumn = sheet.getRange(2, 21, lastRow - 1, 1); // Column U

  for (let i = 0; i < dateColumn.length; i++) {
    const referenceDate = dateColumn[i][0]; // Date in Column T
    
    // Skip empty cells or invalid dates in Column T
    if (!referenceDate || Object.prototype.toString.call(referenceDate) !== '[object Date]') {
      continue;
    }

    // Set the reference date to midnight
    referenceDate.setHours(0, 0, 0, 0);

    // Calculate days since reference date
    const timeDifference = today.getTime() - referenceDate.getTime();
    const daysSince = Math.floor(timeDifference / (1000 * 60 * 60 * 24));

    // Update Column U (Days in Inventory)
    daysInInventoryColumn.getCell(i + 1, 1).setValue(daysSince);
  }
}
