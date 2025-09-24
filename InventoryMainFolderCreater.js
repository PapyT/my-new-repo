function createOrUpdateInventoryFoldersFromTemplate() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Inventory");
  const parentFolderId = "DESTINATION_PARENT_FOLDER_ID"; // 🔁 Replace with your destination parent folder ID
  const templateFolderId = "TEMPLATE_FOLDER_ID"; // 🔁 Replace with your template folder ID

  const parentFolder = DriveApp.getFolderById(parentFolderId);
  const templateFolder = DriveApp.getFolderById(templateFolderId);

  const data = sheet.getDataRange().getValues();
  const backgrounds = sheet.getDataRange().getBackgrounds();

  for (let i = 1; i < data.length; i++) {
    const year = data[i][0];        // Column A
    const stock = data[i][1];       // Column B
    const make = data[i][2];        // Column C
    const model = data[i][3];       // Column D
    const folderUrl = data[i][24];  // Column X
    const bgColor = backgrounds[i][1]; // Column B background

    if (!year || !stock || !make || !model) continue;
    if (!isCyan(bgColor)) continue;

    const expectedName = `${year} ${make} ${model} #${stock}`;

    let carFolder;

    if (folderUrl && typeof folderUrl === "string" && folderUrl.includes("http")) {
      // Already has folder — verify if folder name is correct
      try {
        const folderId = extractFolderId(folderUrl);
        carFolder = DriveApp.getFolderById(folderId);

        if (carFolder.getName() !== expectedName) {
          carFolder.setName(expectedName); // Rename folder to match current row
        }

      } catch (err) {
        Logger.log(`⚠️ Could not access folder from URL in row ${i + 1}: ${err.message}`);
        continue;
      }

    } else {
      // No folder exists yet — create it and subfolders
      carFolder = parentFolder.createFolder(expectedName);
      copyFolderStructure(templateFolder, carFolder);
      carFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);

      // Write folder link to column X
      sheet.getRange(i + 1, 24).setValue(carFolder.getUrl());
    }

    // Ensure stock number (col B) is hyperlinked
    sheet.getRange(i + 1, 2).setFormula(`=HYPERLINK("${carFolder.getUrl()}", "${stock}")`);
  }
}

// === UTILITIES ===

function isCyan(hex) {
  return ["#00ffff", "#0ff", "#00f0ff", "#00faff"].includes(hex.toLowerCase());
}

function copyFolderStructure(sourceFolder, targetFolder) {
  const subfolders = sourceFolder.getFolders();
  while (subfolders.hasNext()) {
    const sub = subfolders.next();
    targetFolder.createFolder(sub.getName());
  }
}

function extractFolderId(url) {
  // Works for standard folder URLs
  const match = url.match(/[-\w]{25,}/);
  if (!match) throw new Error("Invalid folder URL");
  return match[0];
}
