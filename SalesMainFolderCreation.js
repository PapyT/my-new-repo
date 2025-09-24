function onEditCreateFolderForSales(e) {
  const sheetName = "Sales";
  const driveParentFolderId = "1iWBRQ-21lJnjxcKi8dqCvQNVclvmq5G7";
  const range = e.range;
  const sheet = range.getSheet();

  const yearColumn = 12; // L
  const makeColumn = 14; // N
  const modelColumn = 16; // P
  const colorColumn = 17; // Q
  const folderUrlColumn = 20; // T
  const notesColumn = 8; // H

  // Log the user executing the script
  const activeUser = Session.getActiveUser().getEmail();
  console.log(`Script executed by: ${activeUser}`);

  if (sheet.getName() === sheetName && range.getColumn() === yearColumn) {
    const row = range.getRow();
    const year = range.getValue();

    if (row < 2 || row > 350) {
      console.log(`Row ${row} is outside the valid range (2-350). Skipping.`);
      return;
    }

    const notesValue = sheet.getRange(row, notesColumn).getValue().toString().toLowerCase();
    if (notesValue !== "yes") {
      console.log(`Notes in row ${row} does not contain 'yes'. Skipping folder creation.`);
      return;
    }

    const make = sheet.getRange(row, makeColumn).getValue();
    const model = sheet.getRange(row, modelColumn).getValue();
    const color = sheet.getRange(row, colorColumn).getValue();
    if (!make || !model || !color) {
      console.log(`Skipping row ${row}, Make/Model/Color were missing before Year.`);
      return;
    }

    const existingFolderUrl = sheet.getRange(row, folderUrlColumn).getValue();
    if (existingFolderUrl && existingFolderUrl.trim() !== "") {
      console.log(`Folder URL already exists in Column T for row ${row}. Skipping creation.`);
      return;
    }

    try {
      const folderName = `${year} ${make} ${model} ${color}`;
      const parentFolder = DriveApp.getFolderById(driveParentFolderId);
      const newFolder = parentFolder.createFolder(folderName);

      // Set sharing permissions for the folder
      newFolder.setSharing(DriveApp.Access.DOMAIN, DriveApp.Permission.EDIT);
      console.log(`Set folder sharing to EDIT for domain`);

      // Log folder ownership (without changing it)
      const folderOwner = newFolder.getOwner().getEmail();
      console.log(`New folder '${folderName}' owner: ${folderOwner}`);

      const doc = DocumentApp.create(`${newFolder.getName()} Write Up`);
      const docFile = DriveApp.getFileById(doc.getId());
      
      // Set sharing permissions for the document
      docFile.setSharing(DriveApp.Access.DOMAIN, DriveApp.Permission.EDIT);
      console.log(`Set document sharing to EDIT for domain`);

      newFolder.addFile(docFile);
      DriveApp.getRootFolder().removeFile(docFile);

      // Log document ownership (without changing it)
      const docOwner = docFile.getOwner().getEmail();
      console.log(`New document '${doc.getName()}' owner: ${docOwner}`);

      const folderLink = newFolder.getUrl();
      sheet.getRange(row, yearColumn).setFormula(`=HYPERLINK("${folderLink}", "${year}")`);
      sheet.getRange(row, folderUrlColumn).setValue(folderLink);

      // Clear only the content, not the formatting
      sheet.getRange(row, notesColumn).setValue("");

      console.log(`Successfully created folder and document for row ${row}`);
    } catch (error) {
      console.error(`Error in folder creation process for row ${row}: ${error.message}`);
      console.error(`Stack trace: ${error.stack}`);
    }
  }
}