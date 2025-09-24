function dailyPickedUpUpdate() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Sales");
  if (!sheet) {
    Logger.log("Sheet 'Sales' not found.");
    return;
  }

  Logger.log("Daily update started.");

  for (let row = 32; row <= 350; row++) { // Updated range to 32-350
    const dateCell = sheet.getRange(row, 1); // Column A (merged A:B)
    const dateValue = dateCell.getValue();

    // Only process rows with a valid date
    if (Object.prototype.toString.call(dateValue) === "[object Date]") {
      Logger.log(`Row ${row}: Found date ${dateValue}`);
      updatePickedUpDaysAndFormatting(sheet, row, dateValue);
    } else {
      Logger.log(`Row ${row}: No valid date in Column A.`);
    }
  }

  Logger.log("Daily update completed.");
}

function updatePickedUpDaysAndFormatting(sheet, row, referenceDate) {
  const daysCell = sheet.getRange(row, 3); // Column C (merged C:D)

  const today = new Date();
  
  // Set both dates to midnight to ignore the time part
  const referenceDateOnly = new Date(referenceDate.getFullYear(), referenceDate.getMonth(), referenceDate.getDate());
  const todayOnly = new Date(today.getFullYear(), today.getMonth(), today.getDate());
  
  // Calculate the difference in days
  const timeDifference = todayOnly.getTime() - referenceDateOnly.getTime();
  const daysSince = Math.floor(timeDifference / (1000 * 60 * 60 * 24));

  Logger.log(`Row ${row}: Calculated days since = ${daysSince}`);

  // Set days since in Column C
  daysCell.setValue(daysSince);

  // Apply formatting based on days
  if (daysSince >= 7) {
    daysCell.setBackground("red");
    Logger.log(`Row ${row}: Background set to red.`);
  } else if (daysSince <= 6) {
    daysCell.setBackground("yellow");
    Logger.log(`Row ${row}: Background set to yellow.`);
  } else {
    daysCell.setBackground("white");
    Logger.log(`Row ${row}: Background set to white.`);
  }
}

