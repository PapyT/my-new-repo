function updateCosts() {
  const mainSheetId = "1k6h4-AGUE5nghckW9FFZKEXvKzQjKMh03S_u0Pnm984"; // Main Sheet ID
  const quickbooksSheetId = "1znFbbdkKQh0SmmO_u7JgJzfZRn9gIj2i9iBiQHLE9MI"; // QuickBooks Balance Sheet ID
  const mainSheetName = "Inventory"; // Main Sheet name
  const quickbooksSheetName = "QuickBooks Balance Sheet"; // QuickBooks Sheet name

  // Open the sheets
  const mainSheet = SpreadsheetApp.openById(mainSheetId).getSheetByName(mainSheetName);
  const quickbooksSheet = SpreadsheetApp.openById(quickbooksSheetId).getSheetByName(quickbooksSheetName);

  // Get data from both sheets
  const mainData = mainSheet.getRange(2, 2, mainSheet.getLastRow() - 1, 9).getValues(); // Columns B to J
  const quickbooksData = quickbooksSheet.getRange(2, 1, quickbooksSheet.getLastRow() - 1, 2).getValues(); // Columns A and B

  // Create a map of extracted stock numbers to costs from the QuickBooks sheet
  const quickbooksMap = new Map();
  quickbooksData.forEach((row, index) => {
    const fullName = row[0]; // Full name in Column A
    const cost = row[1]; // Cost in Column B

    Logger.log(`Row ${index + 2}: Full name: ${fullName}, Cost: ${cost}`);

    // Extract the stock number (including letters and numbers)
    const stockNumberMatch = fullName.match(/#([a-zA-Z0-9]+)$/);
    if (stockNumberMatch) {
      const stockNumber = String(stockNumberMatch[1]).trim().toLowerCase(); // Normalize to lowercase
      Logger.log(`Extracted stock number: ${stockNumber}`);
      quickbooksMap.set(stockNumber, cost);
    } else {
      Logger.log(`Stock number could not be extracted from: ${fullName}`);
    }
  });

  Logger.log("QuickBooks Map: " + JSON.stringify(Array.from(quickbooksMap.entries())));

  // Update costs in the main sheet if Column J contains "DP"
  mainData.forEach((row, index) => {
    const stockNumber = String(row[0]).trim().toLowerCase(); // Normalize to lowercase
    const columnJValue = row[8]; // Value in Column J (index 8)

    Logger.log(`Checking stock number: ${stockNumber}, Column J: ${columnJValue}`);
    
    if (columnJValue === "DP") {
      Logger.log(`Column J is "DP" for stock number: ${stockNumber}`);
      if (quickbooksMap.has(stockNumber)) {
        let cost = quickbooksMap.get(stockNumber);
        Logger.log(`QuickBooks Map has stock number: ${stockNumber}, cost: ${cost}`);

        // If the cost is negative, set it to zero
        if (cost < 0) {
          Logger.log(`Cost is negative (${cost}), setting it to zero.`);
          cost = 0;
        }

        // Update the main sheet with the cost
        mainSheet.getRange(index + 2, 8).setValue(cost); // Update Column H
      } else {
        Logger.log(`QuickBooks Map does not have stock number: ${stockNumber}`);
      }
    } else {
      Logger.log(`Skipping row ${index + 2} because Column J is not "DP"`);
    }
  });
}
