function updateProfitMargin() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const salesSheet = spreadsheet.getSheetByName("Sales");
  const soldSheet = spreadsheet.getSheetByName("SOLD 2025");

  if (!salesSheet || !soldSheet) {
    Logger.log("Missing sheets: Sales = " + !!salesSheet + ", SOLD 2025 = " + !!soldSheet);
    return;
  }

  const now = new Date();
  const currentMonth = now.getMonth(); // 0 = Jan, 1 = Feb, etc.
  const currentYear = now.getFullYear();

  // KPI locations for average profits and funded counts
  const kpiLocations = {
    mike: { 
      avgSoldProfit: "F17", 
      avgPurchasedProfit: "H17",
      fundedCount: "I13" // Funded count for Mike
    },
    jake: { 
      avgSoldProfit: "K17", 
      avgPurchasedProfit: "M17",
      fundedCount: "N13" // Funded count for Jake
    },
    scott: { 
      avgSoldProfit: "P17", 
      avgPurchasedProfit: "R17",
      fundedCount: "S13" // Funded count for scott
    },
    totals: { 
      avgSoldProfit: "A17",
      fundedCount: "C17" // Total funded count
    }
  };

  // Helper function to get current month's range in SOLD 2025
  // Helper function to get current month's range in SOLD 2025
function getCurrentMonthRange(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 1) {
    Logger.log("No data in sheet (lastRow < 1).");
    return null;
  }

  const columnAValues = sheet.getRange("A1:A" + lastRow).getValues().flat();
  Logger.log("Column A values: " + columnAValues.map(v => v instanceof Date ? v.toLocaleDateString() : v).join(", "));

  let startRow = -1;
  let endRow = lastRow;

  // Find the current month header (e.g., 4/1/2025 for April 2025)
  for (let i = 0; i < columnAValues.length; i++) {
    const cellValue = columnAValues[i];
    if (cellValue instanceof Date) {
      const cellMonth = cellValue.getMonth(); // 0 = Jan, 1 = Feb, etc.
      const cellYear = cellValue.getFullYear();
      if (cellMonth === currentMonth && cellYear === currentYear) {
        startRow = i + 2; // Data starts 2 rows below the header (adjust if needed)
        Logger.log(`Found header at row ${i + 1} for month ${currentMonth + 1}/${currentYear}, setting startRow to ${startRow}`);
        break;
      }
    }
  }

  if (startRow === -1) {
    const monthNames = ["January", "February", "March", "April", "May", "June", 
                        "July", "August", "September", "October", "November", "December"];
    const currentMonthHeader = monthNames[currentMonth] + " " + currentYear;
    Logger.log("Current month header not found for: " + currentMonthHeader);
    return null;
  }

  // Find the end of the current month's data (stop at next month's header)
  for (let i = startRow; i < columnAValues.length; i++) {
    const cellValue = columnAValues[i];
    if (cellValue instanceof Date) {
      const cellMonth = cellValue.getMonth();
      const cellYear = cellValue.getFullYear();
      if (cellMonth !== currentMonth || cellYear !== currentYear) {
        endRow = i; // Stop before the next month's header
        Logger.log(`Next month found at row ${i + 1}: ${cellValue.toLocaleDateString()}, setting endRow to ${endRow}`);
        break;
      }
    }
  }

  const monthNames = ["January", "February", "March", "April", "May", "June", 
                      "July", "August", "September", "October", "November", "December"];
  const currentMonthHeader = monthNames[currentMonth] + " " + currentYear;
  Logger.log(`Range for ${currentMonthHeader}: StartRow=${startRow}, EndRow=${endRow}, Rows=${endRow - startRow + 1}`);
  return { startRow, endRow };
}

  // Calculate Average Profits and Funded Counts from SOLD 2025
  const soldRange = getCurrentMonthRange(soldSheet);
  let totalSoldProfit = 0;
  const soldProfits = { mike: 0, jake: 0, scott: 0 };
  const purchasedProfits = { mike: 0, jake: 0, scott: 0 };
  let soldCount = { mike: 0, jake: 0, scott: 0 };
  let purchasedCount = { mike: 0, jake: 0, scott: 0 };
  let fundedCount = { mike: 0, jake: 0, scott: 0 };

  if (soldRange) {
    const { startRow, endRow } = soldRange;
    const numRows = endRow - startRow + 1;
    if (numRows > 0) {
      // Columns: C=Stock #, J=Profit, Y=Salesman Bought, Z=Salesman Sold
      const soldData = soldSheet.getRange(startRow, 1, numRows, 26).getValues(); // A to Z
      const soldBackgrounds = soldSheet.getRange(startRow, 3, numRows, 1).getBackgrounds(); // C backgrounds

      soldData.forEach((row, index) => {
        const stockNum = row[2].toString().trim(); // Column C (Stock #)
        const stockColor = soldBackgrounds[index][0]; // Column C background
        const profit = Number(row[9]) || 0;        // Column J (Profit)
        const boughtBy = row[24].toString().trim(); // Column Y (Salesman Bought)
        const soldBy = row[25].toString().trim();  // Column Z (Salesman Sold)

        // Funded Count Logic (include trade-ins, less strict conditions)
        if (stockNum !== "" && stockNum.length === 6) { // Only check stock number for funded counts
          let soldSalesmanKey;
          if (soldBy === "Mike" || soldBy === "Michael") soldSalesmanKey = "mike";
          else if (soldBy === "Reynolds") soldSalesmanKey = "jake";
          else if (soldBy === "Scott") soldSalesmanKey = "scott";

          if (soldSalesmanKey) {
            fundedCount[soldSalesmanKey]++;
            Logger.log(`Funded: Row ${startRow + index}, Stock=${stockNum}, Salesman=${soldBy}, Funded=true`);
          }
        }

        // Profit Logic (keep stricter conditions for profits)
        if (stockNum !== "" && stockNum.length === 6 && stockColor === "#00ff00" && profit !== 0) {
          // Sold Profit (based on Salesman Sold, Column Z)
          let soldSalesmanKey;
          if (soldBy === "Mike" || soldBy === "Michael") soldSalesmanKey = "mike";
          else if (soldBy === "Reynolds") soldSalesmanKey = "jake";
          else if (soldBy === "Scott") soldSalesmanKey = "scott";

          if (soldSalesmanKey) {
            soldProfits[soldSalesmanKey] += profit;
            soldCount[soldSalesmanKey]++;
            totalSoldProfit += profit;
            Logger.log(`Sold: Row ${startRow + index}, Stock=${stockNum}, Salesman=${soldBy}, Profit=${profit}`);
          }

          // Purchased Profit (based on Salesman Bought, Column Y)
          let boughtSalesmanKey;
          if (boughtBy === "Mike" || boughtBy === "Michael") boughtSalesmanKey = "mike";
          else if (boughtBy === "Reynolds") boughtSalesmanKey = "jake";
          else if (boughtBy === "Scott") boughtSalesmanKey = "scott";

          if (boughtSalesmanKey) {
            purchasedProfits[boughtSalesmanKey] += profit;
            purchasedCount[boughtSalesmanKey]++;
            Logger.log(`Purchased: Row ${startRow + index}, Stock=${stockNum}, Salesman=${boughtBy}, Profit=${profit}`);
          }
        }
      });
    }
  } else {
    Logger.log("No current month range found in SOLD 2025.");
  }

  // Update Sales Sheet with averages and funded counts for individual salesmen
  const salesmen = ["mike", "jake", "scott"];
  salesmen.forEach(salesman => {
    // Average Sold Profit
    const soldAvg = soldCount[salesman] > 0 ? soldProfits[salesman] / soldCount[salesman] : 0;
    salesSheet.getRange(kpiLocations[salesman].avgSoldProfit).setValue(soldAvg);
    
    // Average Purchased Profit
    const purchasedAvg = purchasedCount[salesman] > 0 ? purchasedProfits[salesman] / purchasedCount[salesman] : 0;
    salesSheet.getRange(kpiLocations[salesman].avgPurchasedProfit).setValue(purchasedAvg);

    // Funded Count
    salesSheet.getRange(kpiLocations[salesman].fundedCount).setValue(fundedCount[salesman]);

    Logger.log(`${salesman}: Avg Sold Profit=${soldAvg}, Avg Purchased Profit=${purchasedAvg}, Funded Count=${fundedCount[salesman]}`);
  });

  // Update Totals (Sold Profit and Funded Count)
  const totalSoldCount = soldCount.mike + soldCount.jake + soldCount.scott;
  const totalSoldAvg = totalSoldCount > 0 ? totalSoldProfit / totalSoldCount : 0;
  const totalFundedCount = fundedCount.mike + fundedCount.jake + fundedCount.scott;

  salesSheet.getRange(kpiLocations.totals.avgSoldProfit).setValue(totalSoldAvg);
  // Update total funded count
  salesSheet.getRange(kpiLocations.totals.fundedCount).setValue(totalFundedCount);
  // B17:B19 left untouched unless specified

  Logger.log(`Totals: Avg Sold Profit=${totalSoldAvg}, Funded Count=${totalFundedCount}`);
  Logger.log("Average Profits and Funded Counts updated successfully from SOLD 2025.");
}