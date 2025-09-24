function onAirtable(e) {
  const sheet = e.source.getActiveSheet();
  
  // Ensure we are working with the correct sheet "Inventory"
  if (sheet.getName() !== "Inventory") return;
  
  const range = e.range;
  
  // Customize these column numbers based on your sheet
  const locationColumn = 12;      // Assuming column L contains the LOCATION
  const glamourShotColumn = 11;   // Assuming column K contains the Glamour Shot indicator (X)
  
  const yearColumn = 1;           // Assuming column A contains the Year
  const makeColumn = 3;           // Assuming column C contains the Make
  const modelColumn = 4;          // Assuming column D contains the Model
  const stockColumn = 2;          // Assuming column B contains the Stock Number
  const colorColumn = 5;          // Assuming column E contains the Color
  
  const row = range.getRow();
  const editedColumn = range.getColumn();
  
  // Check if either Glamour Shot or Location columns are edited
  if (editedColumn == glamourShotColumn || editedColumn == locationColumn) {
    
    // Get the values from the Glamour Shot and Location columns
    const location = sheet.getRange(row, locationColumn).getValue();
    const glamourShot = sheet.getRange(row, glamourShotColumn).getValue();
    
    // Check if Glamour Shot is "X" and Location is "DETAIL"
    if (glamourShot === "X" && location === "DETAIL") {
      
      const yearValue = sheet.getRange(row, yearColumn).getValue();
      
      // Log the year value for debugging
      Logger.log("Year value from sheet: " + yearValue);
      
      // Ensure year is a valid number and not empty
      const year = Number(yearValue);
      if (isNaN(year) || yearValue === '') {
        Logger.log("Error: Year is not a valid number or is empty.");
        return;  // Exit the function if the year is not valid
      }

      const make = sheet.getRange(row, makeColumn).getValue();
      const model = sheet.getRange(row, modelColumn).getValue();
      const stock = sheet.getRange(row, stockColumn).getValue().toString();  // Ensure stock is a string
      const color = sheet.getRange(row, colorColumn).getValue();  // Get the color value
      
      // Call the function to create a new record in Airtable
      createGlamourShotRecord(year, stock, make, model, color);
    }
  }
}

const AIRTABLE_TOKEN = process.env.AIRTABLE_TOKEN; // load from .env instead

  const options = {
    'method': 'POST',
    'headers': {
      'Authorization': 'Bearer ' + accessToken,
      'Content-Type': 'application/json'
    },
    'payload': JSON.stringify({
      'fields': {
        'Year': year,                  // Ensure Year is sent as a number
        'Stock Number': stock,         // Ensure Stock Number is sent as a string
        'Make': make,                  // Correct field name for Make
        'Model': model,                // Correct field name for Model
        'Color': color                 // Correct field name for Color in Airtable
      }
    }),
    'muteHttpExceptions': true
  };

  try {
    const response = UrlFetchApp.fetch(url, options);
    Logger.log("Airtable response: " + response.getContentText());
  } catch (error) {
    Logger.log("Error creating record in Airtable: " + error.message);
  }









