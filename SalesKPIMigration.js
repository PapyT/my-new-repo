function manageMonthlyKPIs() {
  const now = new Date();
  const monthNames = ["January", "February", "March", "April", "May", "June", 
                      "July", "August", "September", "October", "November", "December"];
  const daysInMonth = new Date(now.getFullYear(), now.getMonth() + 1, 0).getDate();
  const today = now.getDate();
  const hours = now.getHours();
  const minutes = now.getMinutes();

  if (today === daysInMonth && hours === 23 && minutes >= 55) {
    migrateKPIsToInventory();
  } 
  else if (today === 1 && hours === 1 && minutes >= 0) {
    resetKPIs();
  }
}

function migrateKPIsToInventory() {
  Logger.log("Starting migrateKPIsToInventory...");
  const sourceSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const salesSheet = sourceSpreadsheet.getSheetByName("Sales");

  const inventorySpreadsheetId = "1o_PIdsUBKxMemTycOwg7UjSmrU17RD0Hy7bi2eN7j-o";
  const inventorySpreadsheet = SpreadsheetApp.openById(inventorySpreadsheetId);
  const inventorySheet = inventorySpreadsheet.getSheetByName("Sheet1");

  if (!salesSheet || !inventorySheet) {
    Logger.log("Missing sheets: Sales = " + !!salesSheet + ", Sheet1 = " + !!inventorySheet);
    return;
  }

  const now = new Date();
  const monthNames = ["January", "February", "March", "April", "May", "June", 
                      "July", "August", "September", "October", "November", "December"];
  const currentMonth = monthNames[now.getMonth()];
  const monthIndex = monthNames.indexOf(currentMonth); // 0 = Jan, 2 = Mar
  const startRow = 1 + monthIndex * 6; // Row 1 (Jan), 7 (Feb), 13 (Mar)

  // KPI locations in Sales sheet
  const kpiLocations = {
    michael: { 
      leads: "F5", uploaded: "H5", offers: "F9", pendingPurchases: "H9", 
      deposits: "F13", newPurchases: "H13:H15", funded: "I13", 
      soldProfitMargin: "F17", purchasedProfitMargin: "H17" 
    },
    jake: { 
      leads: "K5", uploaded: "M5", offers: "K9", pendingPurchases: "M9", 
      deposits: "K13", newPurchases: "M13:M15", funded: "N13", 
      soldProfitMargin: "K17", purchasedProfitMargin: "M17" 
    },
    scott: { 
      leads: "P5", uploaded: "R5", offers: "P9", pendingPurchases: "R9", 
      deposits: "P13", newPurchases: "R13:R15", funded: "S13", 
      soldProfitMargin: "P17", purchasedProfitMargin: "R17" 
    },
    totals: { 
      leads: "A5", uploaded: "C5", offers: "A9", pendingPurchases: "C9", 
      deposits: "A13", newPurchases: "C13:D15", soldProfitMargin: "A17", funded: "C17" 
    }
  };

  // Updated sections with corrected row offsets
  const sections = [
    { 
      name: "Sales Totals", 
      rowOffset: 2, // Row 3 (Jan), 9 (Feb), 15 (Mar)
      kpis: ["leads", "uploaded", "offers", "pendingPurchases", "deposits", "newPurchases", "funded", "soldProfitMargin"] 
    },
    { 
      name: "Michael", 
      rowOffset: 3, // Row 4 (Jan), 10 (Feb), 16 (Mar)
      kpis: ["leads", "uploaded", "offers", "pendingPurchases", "deposits", "newPurchases", "funded", "soldProfitMargin", "purchasedProfitMargin"]
    },
    { 
      name: "Jake", 
      rowOffset: 4, // Row 5 (Jan), 11 (Feb), 17 (Mar)
      kpis: ["leads", "uploaded", "offers", "pendingPurchases", "deposits", "newPurchases", "funded", "soldProfitMargin", "purchasedProfitMargin"]
    },
    { 
      name: "Scott", 
      rowOffset: 5, // Row 6 (Jan), 12 (Feb), 18 (Mar)
      kpis: ["leads", "uploaded", "offers", "pendingPurchases", "deposits", "newPurchases", "funded", "soldProfitMargin", "purchasedProfitMargin"]
    }
  ];

  sections.forEach(section => {
    const colMap = {
      leads: "B", uploaded: "C", offers: "D", pendingPurchases: "E",
      deposits: "F", newPurchases: "G", funded: "H", soldProfitMargin: "I", purchasedProfitMargin: "J"
    };
    const destRow = startRow + section.rowOffset;

    section.kpis.forEach(kpi => {
      const key = section.name.toLowerCase() === "sales totals" ? "totals" : section.name.toLowerCase();
      const rangeStr = kpiLocations[key][kpi];
      let value;
      if (rangeStr.includes(":")) { // Sum ranges like H13:H15
        const range = salesSheet.getRange(rangeStr);
        const values = range.getValues().flat();
        value = values.reduce((sum, val) => sum + (Number(val) || 0), 0);
      } else { // Single cell
        value = Number(salesSheet.getRange(rangeStr).getValue()) || 0;
      }
      const cell = `${colMap[kpi]}${destRow}`;
      inventorySheet.getRange(cell).setValue(value);
      Logger.log(`Migrated ${section.name} ${kpi} = ${value} to ${cell}`);
    });
  });

  SpreadsheetApp.flush();
}

function resetKPIs() {
  Logger.log("Starting resetKPIs...");
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const salesSheet = spreadsheet.getSheetByName("Sales");

  if (!salesSheet) {
    Logger.log("Missing sheet: Sales = " + !!salesSheet);
    return;
  }

  const kpiCells = [
    "A5", "C5", "A9", "C9", "A13", "C13:D15", "A17", "C17", // Totals
    "F5", "H5", "F9", "H9", "F13", "H13:H15", "I13", "F17", "H17", // Michael
    "K5", "M5", "K9", "M9", "K13", "M13:M15", "N13", "K17", "M17", // Jake
    "P5", "R5", "P9", "R9", "P13", "R13:R15", "S13", "P17", "R17"  // scott
  ];

  kpiCells.forEach(cell => {
    if (cell.includes(":")) {
      salesSheet.getRange(cell).setValue(0);
      Logger.log(`Reset range ${cell} to 0`);
    } else {
      salesSheet.getRange(cell).setValue(0);
      Logger.log(`Reset ${cell} to 0`);
    }
  });

  SpreadsheetApp.flush();
}

function setupDailyTrigger() {
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === "manageMonthlyKPIs") {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger("manageMonthlyKPIs")
    .timeBased()
    .everyDays(1)
    .atHour(23)
    .create();

  ScriptApp.newTrigger("manageMonthlyKPIs")
    .timeBased()
    .everyDays(1)
    .atHour(1)
    .create();

  Logger.log("Daily triggers set: 11 PM for migration, 1 AM for reset");
}