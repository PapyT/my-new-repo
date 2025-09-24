function onEditPICL(e) {
  var sheet = e.source.getActiveSheet();
  var editedRange = e.range;
  
  // Check if the edit is in column L (12th column) and the sheet is 'Inventory'
  if (sheet.getName() === 'Inventory' && editedRange.getColumn() === 12) {
    var editedValue = e.value;
    
    // Check if the value in column L is 'PICL'
    if (editedValue === 'PICL') {
      // Get the stock number and row number
      var row = editedRange.getRow();
      var stockNumber = sheet.getRange(row, 2).getValue();
      var year = sheet.getRange(row, 1).getValue();
      var make = sheet.getRange(row, 3).getValue();
      var model = sheet.getRange(row, 4).getValue();
      var baseFolderLink = sheet.getRange(row, 24).getValue();  // Get the base folder URL from column V

      if (!baseFolderLink || !baseFolderLink.startsWith("https://drive.google.com/drive/folders/")) {
        Logger.log("Invalid base folder link for stock number: " + stockNumber);
        return;
      }

      // Extract the folder ID from the base folder link
      var folderId = extractFolderId(baseFolderLink);
      if (!folderId) {
        Logger.log("Invalid folder ID for base folder link: " + baseFolderLink);
        return;
      }

      // Find any file containing "Check In" in the Check In-Work Order subfolder
      var fileLink = findFileContainingCheckIn(folderId, "Check In-Work Order " + stockNumber);

      if (!fileLink) {
        Logger.log("File not found in Check In-Work Order subfolder for stock number: " + stockNumber);
        return;
      }

      Logger.log("File Link: " + fileLink);

      // Create the email content with just the file link
      var emailBody = "Vehicle is checked in.<br><br>";
      emailBody += "<b>Check In File</b><br>";
      emailBody += "<a href='" + fileLink + "'>" + fileLink + "</a><br><br>";

      // Send the email to the recipient
      MailApp.sendEmail({
        to: "ramseystwistedgarage@gmail.com",  // Replace with the new recipient's email
        subject: `Open Work Order PICL ${year} ${make} ${model} #${stockNumber}`,
        htmlBody: emailBody
      });

      Logger.log("Email sent for stock number " + stockNumber);
    }
  }
}

// Helper function to extract the folder ID from a Google Drive folder URL
function extractFolderId(folderLink) {
  var regex = /\/folders\/([a-zA-Z0-9_-]+)/;
  var match = folderLink.match(regex);
  return match ? match[1] : null;
}

// Helper function to find any file containing "Check In" in the Check In-Work Order subfolder
// Helper function to find any file containing "Check In" in the Check In-Work Order subfolder, including variants with (2)
function findFileContainingCheckIn(parentFolderId, subfolderName) {
  var parentFolder = DriveApp.getFolderById(parentFolderId);
  var subfolders = parentFolder.getFoldersByName(subfolderName);

  // Try to find the subfolder with the exact name first
  if (subfolders.hasNext()) {
    return searchSubfolderForCheckInFile(subfolders.next());
  } else {
    Logger.log("Subfolder not found: " + subfolderName + ", checking for variants...");

    // If not found, try appending " (2)" to the folder name
    var subfoldersWithVariant = parentFolder.getFoldersByName(subfolderName + " (2)");
    if (subfoldersWithVariant.hasNext()) {
      return searchSubfolderForCheckInFile(subfoldersWithVariant.next());
    } else {
      Logger.log("Variant subfolder not found: " + subfolderName + " (2)");
      return null;
    }
  }
}

// Helper function to search for a file containing "Check In" in the given subfolder
function searchSubfolderForCheckInFile(subfolder) {
  Logger.log("Searching subfolder: " + subfolder.getName());

  // Iterate through files in the subfolder
  var files = subfolder.getFiles();
  while (files.hasNext()) {
    var file = files.next();
    Logger.log("Checking file: " + file.getName());

    // Check if the file name contains "Check In"
    if (file.getName().includes("Check In")) {
      return file.getUrl();  // Return the direct link to the file
    }
  }
  Logger.log("No matching file found in subfolder: " + subfolder.getName());
  return null;
}




