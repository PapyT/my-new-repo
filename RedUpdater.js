function highlightLowValuesInKPI() {
 var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("KPI");
 if (!sheet) return;
  var range = sheet.getRange("O:O"); // Get the entire Column O
 var values = range.getValues();
 var styles = range.getTextStyles();
  for (var i = 0; i < values.length; i++) {
   var cellValue = values[i][0];
   var cell = range.getCell(i + 1, 1);


   if (typeof cellValue === "number") {
     if (cellValue < 20) {
       styles[i][0] = SpreadsheetApp.newTextStyle().setForegroundColor("#000000").build(); // White text for contrast
       cell.setBackground("#FF0000"); // Solid red background
     } else {
       styles[i][0] = SpreadsheetApp.newTextStyle().build(); // Reset text color
       cell.setBackground(null); // Reset background
     }
   }
 }
  range.setTextStyles(styles);
}


function onEditHighlightKPI(e) {
 if (!e) return; // Prevent errors if the function runs without an event


 var sheet = e.source.getSheetByName("KPI");
 if (!sheet) return;


 var range = e.range;
 if (range.getColumn() === 15) { // Column O is the 15th column
   highlightLowValuesInKPI();
 }
}
