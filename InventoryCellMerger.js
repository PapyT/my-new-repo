function unmergeAndShiftData() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = spreadsheet.getSheetByName("Inventory"); // Get the Inventory sheet specifically
  
  // Check if the sheet exists
  if (!sheet) {
    Logger.log("Inventory sheet not found");
    return;
  }

  var range = sheet.getDataRange(); // Get all data in the sheet
  var values = range.getValues();
  var backgrounds = range.getBackgrounds(); // Get background colors
  var numRows = range.getNumRows();

  // Loop through each row
  for (var row = 0; row < numRows; row++) {
    // Check if column A (index 0) has cyan background
    if (backgrounds[row][0] === "#00ffff" || backgrounds[row][0] === "cyan") {
      // Check if column C (index 2) is merged
      var cellC = sheet.getRange(row + 1, 3); // Column C
      var mergedRanges = cellC.getMergedRanges();
      var isMerged = false;

      // Check if column C is part of a merged range
      for (var i = 0; i < mergedRanges.length; i++) {
        var mergedRange = mergedRanges[i];
        if (mergedRange.getColumn() === 3 && mergedRange.getRow() <= row + 1 && 
            mergedRange.getLastRow() >= row + 1) {
          isMerged = true;
          break;
        }
      }

      // Only proceed if column C is merged
      if (isMerged) {
        // Unmerge column C
        for (var i = 0; i < mergedRanges.length; i++) {
          var mergedRange = mergedRanges[i];
          if (mergedRange.getColumn() === 3 && mergedRange.getRow() <= row + 1 && 
              mergedRange.getLastRow() >= row + 1) {
            var topCellValue = mergedRange.getCell(1, 1).getValue();
            mergedRange.breakApart(); // Unmerge the cells
            cellC.setValue(topCellValue); // Restore the value in column C
            break;
          }
        }

        // Shift data from E, F, G (indices 4, 5, 6) to D, E, F (indices 3, 4, 5)
        var valueE = values[row][4]; // Column E
        var valueF = values[row][5]; // Column F
        var valueG = values[row][6]; // Column G

        // Move values to the left by one column
        sheet.getRange(row + 1, 4).setValue(valueE); // Move E to D
        sheet.getRange(row + 1, 5).setValue(valueF); // Move F to E
        sheet.getRange(row + 1, 6).setValue(valueG); // Move G to F

        // Format the value in column F (index 5) to dollars
        sheet.getRange(row + 1, 6).setNumberFormat("$#,##0.00");

        // Set background color of only the specific cell in column D (index 3) to cyan
        // This is the cell where the value from E was moved
        if (valueE !== "") { // Only set color if there was data in E
          sheet.getRange(row + 1, 4).setBackground("cyan");
        }

        // Set background color of the associated cell in column G (index 6) to white
        sheet.getRange(row + 1, 7).setBackground("white");

        // Clear original G content (optional, if you want to empty it)
        sheet.getRange(row + 1, 7).clearContent();
      }
    }
  }
}