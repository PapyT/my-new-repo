function highlightMagentaConditionsAndNotify() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Inventory");
  
  const lastRow = sheet.getLastRow();

  // Fetch relevant columns data
  const columnHBackgrounds = sheet.getRange(2, 8, lastRow - 1).getBackgrounds(); // Column H: Background
  const columnProjectedProfit = sheet.getRange(2, 9, lastRow - 1).getValues(); // Column I: Projected Profit
  const columnDaysInInventory = sheet.getRange(2, 21, lastRow - 1).getValues(); // Column U: Days in Inventory
  const columnUBackgrounds = sheet.getRange(2, 21, lastRow - 1).getBackgrounds(); // Column U: Background
  
  const yearValues = sheet.getRange(2, 1, lastRow - 1).getValues(); // Column A: Year
  const stockValues = sheet.getRange(2, 2, lastRow - 1).getValues(); // Column B: Stock
  const makeValues = sheet.getRange(2, 3, lastRow - 1).getValues(); // Column C: Make
  const modelValues = sheet.getRange(2, 4, lastRow - 1).getValues(); // Column D: Model

  for (let i = 0; i < columnDaysInInventory.length; i++) {
    const row = i + 2; // Actual row number
    const bgColorH = columnHBackgrounds[i][0].toLowerCase(); // Column H Background
    const projectedProfit = columnProjectedProfit[i][0]; // Column I: Projected Profit
    const daysInInventory = columnDaysInInventory[i][0]; // Column U: Days in Inventory
    const columnUColor = columnUBackgrounds[i][0].toLowerCase(); // Column U Background
    
    const rangeUandV = sheet.getRange(row, 21, 1, 2); // Columns U and V
    
    // Skip rows where Column H is green, light red 3, or red
    if (bgColorH === "#00ff00" || bgColorH === "#f4cccc" || bgColorH === "#ff0000") { 
      continue; 
    }

    // Apply Magenta if Conditions Are Met
    let conditionMet = false;
    let emailBody = ""; // Define the email body dynamically
    
    if (daysInInventory >= 90) {
      conditionMet = true;
      emailBody = `Stock #${stockValues[i][0]} has been in inventory for ${daysInInventory} days, exceeding the 90-day threshold. Immediate review is recommended.`;
    } 
    if (projectedProfit < 7500) {
      conditionMet = true;
      if (emailBody) {
        emailBody += `\n\n`; // Add a separator if there's already another condition message
      }
      emailBody += `Stock #${stockValues[i][0]} has a projected profit of $${projectedProfit}, which is below the $7500 threshold. Please evaluate the pricing strategy.`;
    }

    if (conditionMet && columnUColor !== "#ff00ff") { // Prevent redundant updates
      rangeUandV.setBackground("#FF00FF"); // Set Columns U and V to Magenta

      // Send Email Notification
      const year = yearValues[i][0];
      const stock = stockValues[i][0];
      const make = makeValues[i][0];
      const model = modelValues[i][0];
      
      const subject = `Purple Update: ${year} ${make} ${model} #${stock}`;
      const message = emailBody;

      sendEmailNotification("scott@pcclassiccars.com, Michael@pcclassiccars.com", subject, message);
    }
  }
}

// Function to Send Email
function sendEmailNotification(to, subject, message) {
  try {
    MailApp.sendEmail(to, subject, message);
    Logger.log(`Email sent to ${to} with subject: ${subject}`);
  } catch (error) {
    Logger.log(`Error sending email: ${error}`);
  }
}
