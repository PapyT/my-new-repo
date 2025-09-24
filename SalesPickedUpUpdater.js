function handlePickedUpEdit() {
  const sheetName = "Sales"; // Adjust to match your sheet name
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getActiveSheet();
  const range = spreadsheet.getActiveRange();

  // Check if we are in the correct sheet
  if (sheet.getName() !== sheetName) return;

  // Define the target rows and columns
  const row = range.getRow();
  const col = range.getColumn();

  // Target rows and columns for "Picked up" or "Waiting on transport" (Columns H, I, J, K = 8, 9, 10, 11)
  if (row >= 32 && row <= 350 && col >= 8 && col <= 11) {
    const cellValue = range.getValue();
    const dateCell = sheet.getRange(row, 1); // Column A (merged with B)
    const daysCell = sheet.getRange(row, 3); // Column C (merged with D)

    if (cellValue === "Picked up") {
      const today = new Date();

      // Set today's date in Column A if empty
      if (!dateCell.getValue()) {
        dateCell.setValue(today);
      }

      // Calculate days since the original date in Column A
      const originalDate = new Date(dateCell.getValue());
      const daysSince = Math.floor((today - originalDate) / (1000 * 60 * 60 * 24));
      daysCell.setValue(daysSince).setBackground("#FFFF00"); // Highlight the updated cell
    } else if (cellValue === "Waiting on transport") {
      // Clear contents and remove formatting in Columns A and C
      dateCell.clearContent().setBackground(null); // Clear content and reset background for A (merged with B)
      daysCell.clearContent().setBackground(null); // Clear content and reset background for C (merged with D)

      // Clear background color for the entire row
      const lastColumn = sheet.getLastColumn();
      sheet.getRange(row, 1, 1, lastColumn).setBackground(null);
    }
  }
}


