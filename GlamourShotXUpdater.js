function onEditAddColumnK(e) {
  // Get the active sheet and event range
  const sheet = e.source.getActiveSheet();
  const range = e.range;

  // Ensure the script runs only on the desired sheet (replace 'Inventory' with your sheet name)
  if (sheet.getName() !== 'Inventory') return;

  // Get the column and row of the edited cell
  const editedColumn = range.getColumn();
  const editedRow = range.getRow();

  // Ensure the script only triggers when a value is added to Column A (not changed or deleted)
  if (editedColumn === 1 && range.getValue() !== '') {
    // Get the associated cell in Column K
    const columnKCell = sheet.getRange(editedRow, 11); // Column K is the 11th column

    // Update the cell in Column K with an "X"
    columnKCell.setValue('X');
  }
}

