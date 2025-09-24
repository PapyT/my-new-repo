function onEditPreWash(e) {
  const sheet = e.source.getActiveSheet();
  
  // Ensure we are working with the correct sheet "Inventory"
  if (sheet.getName() !== "Inventory") return;
  
  const range = e.range;
  const editedValue = e.value;

  // Customize these column numbers based on your sheet
  const locationColumn = 12;      // Assuming column E contains the LOCATION
  const yearColumn = 1;          // Assuming column A contains the Year
  const makeColumn = 3;          // Assuming column B contains the Make
  const modelColumn = 4;         // Assuming column C contains the Model
  const stockColumn = 2;         // Assuming column D contains the Stock Number

  const location = sheet.getRange(range.getRow(), locationColumn).getValue();

  if (range.getColumn() == locationColumn && editedValue === "PREWASH") {
    const row = range.getRow();
    const year = sheet.getRange(row, yearColumn).getValue();
    const make = sheet.getRange(row, makeColumn).getValue();
    const model = sheet.getRange(row, modelColumn).getValue();
    const stock = sheet.getRange(row, stockColumn).getValue();

    
    sendEmailToJake(year, make, model, stock);  // Call to send email to Jake
  }
}

function sendEmailToJake(year, make, model, stock) {
  const emailAddress = "Jake@pcclassiccars.com";  // Replace with jakes email
  const subject = `OPEN WORK ORDER(PREWASH)- ${year} ${make} ${model} (#${stock})`;
  const message = "";

  MailApp.sendEmail(emailAddress, subject, message);
}








