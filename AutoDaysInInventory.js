function updateDaysInInventoryOnEdit() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const range = SpreadsheetApp.getActiveRange();

  // Ensure we are working with the "Inventory" sheet
  if (sheet.getName() !== "Inventory") return;

  const editedColumn = range.getColumn();
  const editedRow = range.getRow();

  // Check if the edit was made in Column T (20th column)
  if (editedColumn === 20 && editedRow > 1) {
    const dateValue = range.getValue(); // Value entered in Column T
    const daysInInventoryCell = sheet.getRange(editedRow, 21); // Corresponding cell in Column U

    if (dateValue && Object.prototype.toString.call(dateValue) === '[object Date]') {
      // Treat the date as midnight
      const today = new Date();
      today.setHours(0, 0, 0, 0);

      const referenceDate = new Date(dateValue);
      referenceDate.setHours(0, 0, 0, 0);

      // Calculate days since the reference date
      const timeDifference = today.getTime() - referenceDate.getTime();
      const daysSince = Math.floor(timeDifference / (1000 * 60 * 60 * 24));

      // Update the "Days in Inventory" in Column U
      daysInInventoryCell.setValue(daysSince);
    }
  }
}
