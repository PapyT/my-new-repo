function appendEndOfMonthKPI() {
  const today = new Date();
  // Only run if it's after 10pm (22:00)
  if (today.getHours() < 22) return;
  
  const tomorrow = new Date(today);
  tomorrow.setDate(today.getDate() + 1);
  
  // Only proceed if tomorrow is the first day of the next month
  if (tomorrow.getDate() !== 1) return;

  // Determine the month that's ending
  const currentMonth = Utilities.formatDate(today, Session.getScriptTimeZone(), "MMMM yyyy");

  // Use PropertiesService to ensure we only run once for the month
  const properties = PropertiesService.getScriptProperties();
  const lastAppended = properties.getProperty("lastAppendedKPI");
  if (lastAppended === currentMonth) {
    Logger.log("Monthly KPI data for " + currentMonth + " has already been appended.");
    return;
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const kpiSheet = ss.getSheetByName("KPI");

  const fields = [
    { range: 'D5:F7', column: 2 },
    { range: 'G5:I7', column: 3 },
    { range: 'D9:E11', column: 4 },
    { range: 'F9:G11', column: 5 },
    { range: 'H9:I11', column: 6 },
    { range: 'D13:E15', column: 7 },
    { range: 'F13:F15', column: 8 },
    { range: 'G13:G15', column: 9 },
    { range: 'H13:I15', column: 10 },
    { range: 'D17:E19', column: 11 },
    { range: 'F17:G19', column: 12 },
    { range: 'H17:I19', column: 13 },
    { range: 'D21:E23', column: 14 },
    { range: 'F21:G23', column: 15 },
    { range: 'H21:I23', column: 16 }
  ];

  const nextRow = kpiSheet.getLastRow() + 1;
  kpiSheet.getRange(nextRow, 1).setValue(currentMonth);

  fields.forEach(field => {
    const rangeValues = kpiSheet.getRange(field.range).getValues();
    const value = rangeValues.flat().reduce((sum, cell) => sum + (cell || 0), 0);
    kpiSheet.getRange(nextRow, field.column).setValue(value);
  });

  const resetFields = [
    'G5:I7',
    'D9:E11',
    'H9:I11',
    'D13:E15',
    'F13:F15',
    'G13:G15',
    'H13:I15',
    'D17:E19',
    'F17:G19'
  ];
  
  resetFields.forEach(range => {
    kpiSheet.getRange(range).setValue(0);
  });

  properties.setProperty("lastAppendedKPI", currentMonth);
  Logger.log("Monthly KPI data appended for " + currentMonth);
}
