function onEditPC2(e) {
  var sheet = e.source.getActiveSheet();
  var editedRange = e.range;
  
  // Check if the edit is in column L (12th column) and the sheet is 'Inventory'
  if (sheet.getName() === 'Inventory' && editedRange.getColumn() === 12) {
    var editedValue = e.value;
    
    // Check if the value in column L is 'PC2'
    if (editedValue === 'SEND') {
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

      // Find the subfolders in Google Drive dynamically
      var additionalPhotosLink = findSubFolderLink(folderId, "Additional Photos " + stockNumber);
      var workOrderLink = findSubFolderLink(folderId, "Check In-Work Order " + stockNumber);

      if (!additionalPhotosLink || !workOrderLink) {
        Logger.log("Subfolder links not found for stock number: " + stockNumber);
        return;
      }

      Logger.log("Additional Photos Link: " + additionalPhotosLink);
      Logger.log("Check In-Work Order Link: " + workOrderLink);

      // Create the email content
      var emailBody = "Vehicle is checked in.<br><br>";
      emailBody += "<b>Additional Photos</b><br>";
      emailBody += "<a href='" + additionalPhotosLink + "'>" + additionalPhotosLink + "</a><br><br>";
      emailBody += "<b>Check In-Work Order</b><br>";
      emailBody += "<a href='" + workOrderLink + "'>" + workOrderLink + "</a><br><br>";

      // Send the email
      MailApp.sendEmail({
        to: "managers@pcclassiccars.com", 
        subject: `Checked In-${year} ${make} ${model} #${stockNumber}`,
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

// Helper function to find subfolder links by name in Google Drive
// Helper function to find subfolder links by name in Google Drive, including variants with (2) if the folder has a duplicate
function findSubFolderLink(parentFolderId, subfolderName) {
  var parentFolder = DriveApp.getFolderById(parentFolderId);
  var subfolders = parentFolder.getFoldersByName(subfolderName);

  // Try to find the folder with the exact name first
  if (subfolders.hasNext()) {
    return subfolders.next().getUrl();
  } else {
    Logger.log("Subfolder not found: " + subfolderName + ", checking for variants...");

    // If not found, try appending " (2)" to the folder name
    var subfoldersWithVariant = parentFolder.getFoldersByName(subfolderName + " (2)");

    if (subfoldersWithVariant.hasNext()) {
      return subfoldersWithVariant.next().getUrl();
    } else {
      Logger.log("Variant subfolder not found: " + subfolderName + " (2)");
      return null;
    }
  }
}















