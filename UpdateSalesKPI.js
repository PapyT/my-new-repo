function resetMonthlyKPIs() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const salesSheet = ss.getSheetByName("Sales");
  const archiveSheet = ss.getSheetByName("KPI_Archive1") || ss.insertSheet("KPI_Archive1");

  // Format: Month Year (e.g., June 2025)
  const timestamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), "MMMM yyyy");

  // Insert a header row if archive is empty
  if (archiveSheet.getLastRow() === 0) {
    archiveSheet.appendRow([
      "Month",
      "Mike Leads", "Mike Uploads", "Mike Offers",
      "Reynolds Leads", "Reynolds Uploads", "Reynolds Offers",
      "Scott Leads", "Scott Uploads", "Scott Offers",
      "Total Leads", "Total Uploads", "Total Offers"
    ]);

    // Apply color formatting to header
    const headerRange = archiveSheet.getRange("A1:M1");
    const bgColors = [
      "#dddddd", // Month
      "#ffffff", "#ffff00", "#ff0000", // Mike
      "#ffffff", "#ffff00", "#ff0000", // Reynolds
      "#ffffff", "#ffff00", "#ff0000", // Scott
      "#ffffff", "#ffff00", "#ff0000"  // Totals
    ];
    headerRange.setBackgrounds([bgColors]);
    headerRange.setFontWeight("bold");
  }

  const row = [
    timestamp,
    salesSheet.getRange("G5").getValue(), // Mike Leads
    salesSheet.getRange("I5").getValue(), // Mike Uploads
    salesSheet.getRange("G9").getValue(), // Mike Offers
    salesSheet.getRange("L5").getValue(), // Reynolds Leads
    salesSheet.getRange("N5").getValue(), // Reynolds Uploads
    salesSheet.getRange("L9").getValue(), // Reynolds Offers
    salesSheet.getRange("Q5").getValue(), // Scott Leads
    salesSheet.getRange("S5").getValue(), // Scott Uploads
    salesSheet.getRange("Q9").getValue(), // Scott Offers
    salesSheet.getRange("B5").getValue(), // Total Leads
    salesSheet.getRange("D5").getValue(), // Total Uploads
    salesSheet.getRange("B9").getValue()  // Total Offers
  ];

  archiveSheet.appendRow(row);
  const lastRow = archiveSheet.getLastRow();
  const dataRange = archiveSheet.getRange(lastRow, 1, 1, 13);
  const archiveColors = [
    "#dddddd", // Month
    "#ffffff", "#ffff00", "#ff0000", // Mike
    "#ffffff", "#ffff00", "#ff0000", // Reynolds
    "#ffffff", "#ffff00", "#ff0000", // Scott
    "#ffffff", "#ffff00", "#ff0000"  // Totals
  ];
  dataRange.setBackgrounds([archiveColors]);

  Logger.log(`📁 Archived monthly KPIs for ${timestamp}`);

  // Reset KPI counters on Sales sheet
  const resetCells = ["G5", "I5", "G9", "L5", "N5", "L9", "Q5", "S5", "Q9", "B5", "D5", "B9"];
  resetCells.forEach(cell => salesSheet.getRange(cell).setValue(0));
  Logger.log("♻️ Reset KPI counters to 0");
}
