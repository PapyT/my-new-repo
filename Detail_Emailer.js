function onEditInventory(e) {
  Logger.log("Edit detected at: " + e.range.getA1Notation());
  
  const sheet = e.source.getActiveSheet();
  
  // Ensure we are working with the correct sheet "Inventory"
  if (sheet.getName() !== "Inventory") return;
  
  const range = e.range;
  const editedValue = e.value;
  const locationColumn = 12;      // Assuming column L contains the LOCATION
  const yearColumn = 1;          // Column A contains the Year
  const makeColumn = 3;          // Column C contains the Make
  const modelColumn = 4;         // Column D contains the Model
  const stockColumn = 2;         // Column B contains the Stock Number

  if (range.getColumn() == locationColumn && editedValue === "DETAIL") {
    Logger.log("DETAIL stage detected at row: " + range.getRow());

    const row = range.getRow();
    const year = sheet.getRange(row, yearColumn).getValue();
    const make = sheet.getRange(row, makeColumn).getValue();
    const model = sheet.getRange(row, modelColumn).getValue();
    const stock = sheet.getRange(row, stockColumn).getValue();

    sendEmailToMike(year, make, model, stock);
    sendEmailToJay(year, make, model, stock);
  }
}

// function sendEmailToMike(year, make, model, stock) {
//   const emailAddresses = "jakob@pcclassiccars.com, Michael@pcclassiccars.com, Shanita@pcclassiccars.com, Devin@warehousemedia.com"; // Email list
//   const subject = `Ad Request: ${year} ${make} ${model} (#${stock}) in DETAIL`;
//   const message = `Please write the ad for the ${year} ${make} ${model} (#${stock}), which has reached the DETAIL stage.`;

//   MailApp.sendEmail({
//     to: emailAddresses, 
//     subject: subject, 
//     body: message
//   });
//   Logger.log("Email sent to Mike & Team");
// } 

function sendEmailToJay(year, make, model, stock) {
  const emailAddress = "jay@pcclassiccars.com";
  const subject = `Update Check In and Add Does it Works Section: ${year} ${make} ${model} (#${stock})`;
  const message = `Please update the check-in and add the "Does it Work" section for the ${year} ${make} ${model} (#${stock}), which has reached the DETAIL stage.`;

  MailApp.sendEmail(emailAddress, subject, message);
  Logger.log("Email sent to Jay");
}
