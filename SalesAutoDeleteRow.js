function manageSalesFolders() {
  const sheetName = "Sales";
  const deleteBgColor = "#4c1130"; // Dark Magenta 3
  const folderLinkColumn = 20; // Column T
  const triggerColumn = 12; // Column L
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error("Sheet not found: " + sheetName);

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const dataRange = sheet.getRange(1, 1, lastRow, lastCol);
  const data = dataRange.getValues();
  const bgColors = dataRange.getBackgrounds();

  for (let i = lastRow - 1; i >= 1; i--) {
    const folderLink = data[i][folderLinkColumn - 1];
    const bgColor = bgColors[i][triggerColumn - 1].toLowerCase();

    // Extra safety: only run on rows with content in column A
    if (!data[i][0]) continue;

    if (bgColor === deleteBgColor) {
      Logger.log(`🚨 Row ${i + 1} marked for deletion`);

      // Try to delete the folder
      if (folderLink && typeof folderLink === "string" && folderLink.includes("drive.google.com")) {
        const folderId = extractFolderIdFromLink(folderLink);
        if (folderId) {
          try {
            const folder = DriveApp.getFolderById(folderId);
            folder.setTrashed(true);
            Logger.log(`🗑️ Folder trashed: ${folderId}`);
          } catch (err) {
            Logger.log(`❌ Failed to trash folder ID ${folderId}: ${err.message}`);
          }
        }
      }

      // Delete the row from the sheet
      sheet.deleteRow(i + 1);
    }
  }
}

function extractFolderIdFromLink(link) {
  const match = link.match(/\/folders\/([a-zA-Z0-9_-]+)/);
  return match ? match[1] : null;
}
