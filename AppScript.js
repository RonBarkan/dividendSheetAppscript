const categoryRange = "B1:B11"
const categoryUnitPrice = "C1:C11"

function appendHistory() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var investments = spreadsheet.getSheetByName("Investments")
  var history = spreadsheet.getSheetByName("History")
  var values = investments.getRange(categoryRange).getValues().flat();
  var unitPrices = investments.getRange(categoryUnitPrice).getValues().flat();
  var newRow = [new Date().toLocaleDateString(), ...values, "", ...unitPrices];
  history.appendRow(newRow);
}

/**
 * Configuration Constants
 * Modify these values if your sheet layout or structural regions change.
 */
// Row structures
const K_SUMMARY_START_ROW = 1;
const K_SUMMARY_END_ROW = 10;
const K_SUMMARY_TOTALS_ROW = 11;

// Column positions (1 = A, 2 = B, 3 = C, etc.)
const K_COL_ENTRY_ID = 1;       // Col A
const K_COL_LOOKUP_KEY = 2;     // Col B
const K_COL_UNIT_PRICE = 3;     // Col C (Summary Table)
const K_COL_QUANTITY = 4;       // Col D (Summary Table)
const K_COL_DETAIL_QTY = 5;     // Col E (Detail Rows)
const K_COL_DETAIL_PRICE = 6;   // Col F (Detail Rows)

// Decimal precision for rounding JavaScript floats
const K_ROUNDING_PRECISION = 8;

/**
 * Automatically creates a custom menu when the spreadsheet opens.
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Investment')
    .addItem('Update Quantity', 'updateDetailQuantity')
    .addItem('Retroactive Dividend Update', 'retroactiveDividendUpdate')
    .addToUi();
}

/**
 * Main function to update quantities and recalculate summary distributions.
 */
function updateDetailQuantity() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();
  
  // 1. Identify active cell and its row
  const activeCell = sheet.getActiveCell();
  const selectedRow = activeCell.getRow();
  
  // Guard clause: Ensure selection is below the summary table and the summary totals row
  if (selectedRow <= K_SUMMARY_TOTALS_ROW) {
    ui.alert(
      'Error', 
      `Invalid Selection: Please select a row below the summary table data (Row ${K_SUMMARY_TOTALS_ROW + 1} or lower).`, 
      ui.ButtonSet.OK
    );
    return;
  }
  
  // Read Detail Row values using defined column constants
  const entryId = sheet.getRange(selectedRow, K_COL_ENTRY_ID).getValue(); 
  const lookupKey = sheet.getRange(selectedRow, K_COL_LOOKUP_KEY).getValue(); 
  const currentQuantity = sheet.getRange(selectedRow, K_COL_DETAIL_QTY).getValue(); 
  const unitPrice = sheet.getRange(selectedRow, K_COL_DETAIL_PRICE).getValue(); 
  
  // Quick sanity check if the selected row is completely blank
  if (!entryId && !lookupKey) {
    ui.alert('Error', 'The selected row appears to be empty.', ui.ButtonSet.OK);
    return;
  }
  
  // 2. Lookup in the summary table bounding region
  const summaryRange = sheet.getRange(
    K_SUMMARY_START_ROW, 
    1, 
    (K_SUMMARY_END_ROW - K_SUMMARY_START_ROW + 1), 
    sheet.getLastColumn()
  );
  const summaryValues = summaryRange.getValues();
  let summaryRowIndex = -1;
  
  // Look for matching key in Column A (array index 0)
  for (let i = 0; i < summaryValues.length; i++) {
    if (summaryValues[i][0] == lookupKey && lookupKey !== "") {
      // Re-align array 0-index back to sheet row index
      summaryRowIndex = i + K_SUMMARY_START_ROW; 
      break;
    }
  }
  
  if (summaryRowIndex === -1) {
    ui.alert('Error', `Key "${lookupKey}" not found in the Summary Table rows.`, ui.ButtonSet.OK);
    return;
  }
  
  // Capture Summary values from the found row
  const summaryUnitPrice = sheet.getRange(summaryRowIndex, K_COL_UNIT_PRICE).getValue(); 
  const summaryQuantity = sheet.getRange(summaryRowIndex, K_COL_QUANTITY).getValue(); 

  // Capture the total row values
  const totalsRowUnitPrice = sheet.getRange(K_SUMMARY_TOTALS_ROW, K_COL_UNIT_PRICE).getValue(); 
  const totalsRowQuantity = sheet.getRange(K_SUMMARY_TOTALS_ROW, K_COL_QUANTITY).getValue(); 
  
  // 3. Prompt the user for the new quantity
  const promptResponse = ui.prompt(
    'Update Quantity',
    `Please enter new quantity for ${entryId}:`,
    ui.ButtonSet.OK_CANCEL
  );
  
  // Exit if user canceled or closed the dialog
  if (promptResponse.getSelectedButton() !== ui.Button.OK) {
    return;
  }
  
  const inputString = promptResponse.getResponseText().trim().replaceAll(",", "");
  const newQuantity = parseFloat(inputString);
  
  // Validate that the input string parses cleanly to a number
  if (isNaN(newQuantity)) {
    ui.alert('Error', `"${inputString}" is not a valid number. Please try again.`, ui.ButtonSet.OK);
    return;
  }
  
  // 4. Find the difference
  const diff = newQuantity - currentQuantity;
  
  // 5. Total Delta
  const totalDelta = diff * unitPrice;
  
  // 6. Guard against division by zero for matched summary row
  if (summaryUnitPrice === 0 || summaryUnitPrice === "") {
    ui.alert('Error', `Calculation aborted: The summary unit price in row ${summaryRowIndex} is zero or blank, causing a division by zero.`, ui.ButtonSet.OK);
    return;
  }
  if (totalsRowUnitPrice === 0 || totalsRowUnitPrice === "") {
    ui.alert('Error', `Calculation aborted: The unit price in the summary totals row (Row ${K_SUMMARY_TOTALS_ROW}) is zero or blank, causing a division by zero.`, ui.ButtonSet.OK);
    return;
  }
  const summaryQuantityDelta = totalDelta / summaryUnitPrice;
  
  // 7. Update Col D of the matched summary table row
  const updatedSummaryQty = roundToPrecision(summaryQuantity + summaryQuantityDelta, K_ROUNDING_PRECISION);
  Logger.log(`lookupKey:${lookupKey} diff:${diff} totalDelta:${totalDelta} summaryQuantityDelta:${summaryQuantityDelta} updatedSummaryQty:${updatedSummaryQty}`);
  sheet.getRange(summaryRowIndex, K_COL_QUANTITY).setValue(updatedSummaryQty);
  
  // 8. Repeat logic for Summary Totals Row (Row 11)
  const totalsRowQuantityDelta = totalDelta / totalsRowUnitPrice;
  const updatedTotalsRowQty = roundToPrecision(totalsRowQuantity + totalsRowQuantityDelta, K_ROUNDING_PRECISION);
  Logger.log(`totalsRowQuantityDelta:${totalsRowQuantityDelta} updatedTotalsRowQty:${updatedTotalsRowQty}`);
  sheet.getRange(K_SUMMARY_TOTALS_ROW, K_COL_QUANTITY).setValue(updatedTotalsRowQty);
  
  // 9. Store newQuantity in Col E of the currently selected detail row
  sheet.getRange(selectedRow, K_COL_DETAIL_QTY).setValue(newQuantity);
  
  // Optional toast notification completion message
  ss.toast(`Successfully updated ${entryId} and redistributed deltas.`, 'Success', 3);
}

/**
 * Helper function to safely handle JavaScript floating point arithmetic math quirks.
 * Rounds to a specified maximum number of decimal places.
 */
function roundToPrecision(num, places) {
  const factor = Math.pow(10, places);
  return Math.round(num * factor) / factor;
}

/**
 * Global Configuration Constants
 */
const CONFIG = {
  INVESTMENTS_SHEET: "Investments",
  HISTORY_SHEET: "History",
  START_ROW: 48,                  // The first row of the unitized approach data
  HEADER_ROW: 1,                  // The row containing category names in History sheet
  TICKER_COL: 1,                  // Column A in Investments tab
  CATEGORY_COL: 2                 // Column B in Investments tab
};

/**
 * Executes the retroactive dividend phantom trick workflow.
 */
function retroactiveDividendUpdate() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  
  // 1. Validate the active row and sheet
  const activeSheet = ss.getActiveSheet();
  if (activeSheet.getName() !== CONFIG.INVESTMENTS_SHEET) {
    ui.alert(`Error: You must run this script while looking at the "${CONFIG.INVESTMENTS_SHEET}" tab.`);
    return;
  }
  
  const activeRow = activeSheet.getActiveCell().getRow();
  const ticker = activeSheet.getRange(activeRow, CONFIG.TICKER_COL).getValue().toString().trim();
  const categoryName = activeSheet.getRange(activeRow, CONFIG.CATEGORY_COL).getValue().toString().trim();
  
  if (!ticker) {
    ui.alert("Error: The selected row's Ticker (Column A) is empty. Please select a row with a valid investment.");
    return;
  }
  
  // 2. Prompt user for Dividend Date and Amount
  const dateResponse = ui.prompt('Dividend Update', `Enter Dividend Date for ${ticker} (Format: MM/DD/YYYY):`, ui.ButtonSet.OK_CANCEL);
  if (dateResponse.getSelectedButton() !== ui.Button.OK) return;
  const dateInputStr = dateResponse.getResponseText().trim();
  
  const amountResponse = ui.prompt('Dividend Update', `Enter Total Dividend Amount ($) received for ${ticker}:`, ui.ButtonSet.OK_CANCEL);
  if (amountResponse.getSelectedButton() !== ui.Button.OK) return;
  const dividendAmount = parseFloat(amountResponse.getResponseText().replaceAll(",", "").replaceAll("$", "").trim());
  
  if (isNaN(dividendAmount) || dividendAmount <= 0) {
    ui.alert("Error: Please enter a valid positive numeric amount for the dividend.");
    return;
  }
  
  // Parse user input date (Strictly expecting MM/DD/YYYY)
  const dateParts = dateInputStr.split('/');
  if (dateParts.length !== 3) {
    ui.alert("Error: Invalid date format. Please use MM/DD/YYYY (e.g., 12/31/2026).");
    return;
  }
  const dividendDate = new Date(dateParts[2], dateParts[0] - 1, dateParts[1]);
  
  // 3. Locate historical tracking columns
  const historySheet = ss.getSheetByName(CONFIG.HISTORY_SHEET);
  if (!historySheet) {
    ui.alert(`Error: Could not find the "${CONFIG.HISTORY_SHEET}" tab.`);
    return;
  }
  
  const lastCol = historySheet.getLastColumn();
  const headers = historySheet.getRange(CONFIG.HEADER_ROW, 1, 1, lastCol).getValues()[0];
  
  let totalValueCol = -1;
  let unitPriceCol = -1;
  let totalTotalValueCol = -1;
  let totalUnitPriceCol = -1;
  
  // Find sub-category columns
  for (let i = 0; i < headers.length; i++) {
    if (headers[i].toString().trim() === categoryName) {
      totalValueCol = i + 1;
      break;
    }
  }
  if (totalValueCol !== -1) {
    for (let i = totalValueCol; i < headers.length; i++) {
      if (headers[i].toString().trim() === categoryName) {
        unitPriceCol = i + 1;
        break;
      }
    }
  }
  
  // Find global "Total" columns
  for (let i = 0; i < headers.length; i++) {
    if (headers[i].toString().trim() === "Total") {
      totalTotalValueCol = i + 1;
      break;
    }
  }
  if (totalTotalValueCol !== -1) {
    for (let i = totalTotalValueCol; i < headers.length; i++) {
      if (headers[i].toString().trim() === "Total") {
        totalUnitPriceCol = i + 1;
        break;
      }
    }
  }
  
  if (totalValueCol === -1 || unitPriceCol === -1) {
    ui.alert(`Warning: Could not fully map columns for category "${categoryName}". Ensure both Total Value and Unit Price headers match this exact string.`);
    return;
  }
  if (totalTotalValueCol === -1 || totalUnitPriceCol === -1) {
    ui.alert(`Warning: Could not fully map columns for global "Total" metric. Ensure both Total Value and Unit Price headers match "Total" exactly.`);
    return;
  }
  
  // 4. Find the target rows in the History sheet
  const lastRow = historySheet.getLastRow();
  if (lastRow < CONFIG.START_ROW) {
    ui.alert(`Error: No data found in "${CONFIG.HISTORY_SHEET}" starting from row ${CONFIG.START_ROW}.`);
    return;
  }
  
  const maxColRequired = Math.max(totalValueCol, unitPriceCol, totalTotalValueCol, totalUnitPriceCol);
  const historyRange = historySheet.getRange(CONFIG.START_ROW, 1, (lastRow - CONFIG.START_ROW) + 1, maxColRequired);
  const historyData = historyRange.getValues();
  
  let firstMatchingIndex = -1;
  
  for (let i = 0; i < historyData.length; i++) {
    let cellDate = historyData[i][0]; // Column A (Index 0)
    if (cellDate instanceof Date) {
      let checkDate = new Date(cellDate.getFullYear(), cellDate.getMonth(), cellDate.getDate());
      let targetDate = new Date(dividendDate.getFullYear(), dividendDate.getMonth(), dividendDate.getDate());
      
      if (checkDate >= targetDate) {
        firstMatchingIndex = i;
        break;
      }
    }
  }
  
  if (firstMatchingIndex === -1) {
    ui.alert("Error: Could not find a historical tracking row on or after the specified dividend date.");
    return;
  }
  
  // 5. Execute Mathematical Adjustments
  let unitQuantityDelta = 0;
  let totalUnitQuantityDelta = 0;
  let firstRowUpdated = CONFIG.START_ROW + firstMatchingIndex;
  let lastRowUpdated = firstRowUpdated;
  
  // Independent loop operational lifecycles
  let updateCategory = true;
  let updateTotal = true;
  
  for (let i = firstMatchingIndex; i < historyData.length; i++) {
    let currentRowNum = CONFIG.START_ROW + i;
    
    let totalCategoryValue = parseFloat(historyData[i][totalValueCol - 1]);
    let categoryUnitPrice = parseFloat(historyData[i][unitPriceCol - 1]);
    let totalTotalValue = parseFloat(historyData[i][totalTotalValueCol - 1]);
    let totalUnitPrice = parseFloat(historyData[i][totalUnitPriceCol - 1]);
    
    // Initial validation check on the first row
    if (i === firstMatchingIndex) {
      if (!historyData[i][0] || isNaN(totalCategoryValue) || isNaN(categoryUnitPrice) || totalCategoryValue === 0 || isNaN(totalTotalValue) || isNaN(totalUnitPrice) || totalTotalValue === 0) {
        ui.alert("Error: The initial matching historical row contains invalid data or a zero value. Cannot process dividend math.");
        return;
      }
    }
    
    if (i === firstMatchingIndex) {
      // Logic for the first matching row: Calculate base metrics and set frozen delta footprints
      let oldQuantity = totalCategoryValue / categoryUnitPrice;
      let newUnitPrice = (totalCategoryValue + dividendAmount) / oldQuantity;
      unitQuantityDelta = dividendAmount / newUnitPrice;
      historySheet.getRange(currentRowNum, unitPriceCol).setValue(newUnitPrice);
      
      let oldTotalQuantity = totalTotalValue / totalUnitPrice;
      let newTotalUnitPrice = (totalTotalValue + dividendAmount) / oldTotalQuantity;
      totalUnitQuantityDelta = dividendAmount / newTotalUnitPrice;
      historySheet.getRange(currentRowNum, totalUnitPriceCol).setValue(newTotalUnitPrice);
    } else {
      // Subsequent rows: Handle tracking streams independently
      if (updateCategory) {
        if (!historyData[i][0] || isNaN(totalCategoryValue) || isNaN(categoryUnitPrice) || totalCategoryValue === 0) {
          updateCategory = false;
        } else {
          let currentQuantity = totalCategoryValue / categoryUnitPrice;
          let updatedQuantity = currentQuantity - unitQuantityDelta;
          
          if (currentQuantity <= 0 || updatedQuantity <= 0) {
            updateCategory = false;
          } else {
            let newCategoryUnitPrice = totalCategoryValue / updatedQuantity;
            historySheet.getRange(currentRowNum, unitPriceCol).setValue(newCategoryUnitPrice);
          }
        }
      }
      
      if (updateTotal) {
        if (!historyData[i][0] || isNaN(totalTotalValue) || isNaN(totalUnitPrice) || totalTotalValue === 0) {
          updateTotal = false;
        } else {
          let currentTotalQuantity = totalTotalValue / totalUnitPrice;
          let updatedTotalQuantity = currentTotalQuantity - totalUnitQuantityDelta;
          
          if (currentTotalQuantity <= 0 || updatedTotalQuantity <= 0) {
            updateTotal = false;
          } else {
            let newTotalUnitPrice = totalTotalValue / updatedTotalQuantity;
            historySheet.getRange(currentRowNum, totalUnitPriceCol).setValue(newTotalUnitPrice);
          }
        }
      }
      
      if (!updateCategory && !updateTotal) break; // Break entirely if both tracks are completed
    }
    lastRowUpdated = currentRowNum;
  }

  // 5.5 Synchronize the live Investments tab with the final updated history metrics
  const investmentSummaryRange = activeSheet.getRange(K_SUMMARY_START_ROW, 1, (K_SUMMARY_END_ROW - K_SUMMARY_START_ROW + 1), 1);
  const investmentSummaryValues = investmentSummaryRange.getValues();
  
  let investmentSummaryRow = -1;
  for (let j = 0; j < investmentSummaryValues.length; j++) {
    if (investmentSummaryValues[j][0].toString().trim() === categoryName) {
      investmentSummaryRow = j + K_SUMMARY_START_ROW;
      break;
    }
  }
  
  if (investmentSummaryRow !== -1) {
    // 1. Fetch, reduce, and update specific sub-category Unit Quantity (Col D)
    const currentLiveQty = activeSheet.getRange(investmentSummaryRow, K_COL_QUANTITY).getValue();
    const updatedLiveQty = roundToPrecision(currentLiveQty - unitQuantityDelta, K_ROUNDING_PRECISION);
    activeSheet.getRange(investmentSummaryRow, K_COL_QUANTITY).setValue(updatedLiveQty);
    
    // 2. Fetch, reduce, and update global Summary Totals Row Quantity (Row 11, Col D)
    const currentTotalsLiveQty = activeSheet.getRange(K_SUMMARY_TOTALS_ROW, K_COL_QUANTITY).getValue();
    const updatedTotalsLiveQty = roundToPrecision(currentTotalsLiveQty - totalUnitQuantityDelta, K_ROUNDING_PRECISION);
    activeSheet.getRange(K_SUMMARY_TOTALS_ROW, K_COL_QUANTITY).setValue(updatedTotalsLiveQty);
    
    Logger.log(`Synchronized Investments tab row ${investmentSummaryRow} (${categoryName}): Updated Qty = ${updatedLiveQty}.`);
    Logger.log(`Synchronized Investments tab Summary Totals Row ${K_SUMMARY_TOTALS_ROW}: Updated Total Qty = ${updatedTotalsLiveQty}.`);
  } else {
    Logger.log(`Warning: Could not find category "${categoryName}" in Investments summary table to sync metrics.`);
  }
  
  // 6. Log completion metric to AppsScript Execution logs
  Logger.log(`Updated rows [${firstRowUpdated}, ${lastRowUpdated}] to reduce ${ticker} quantity by ${unitQuantityDelta.toFixed(4)} and Total quantity by ${totalUnitQuantityDelta.toFixed(4)}, due to a dividend of ${dividendAmount}, paid on ${dateInputStr}`);
  
  ui.alert(`Success!\n\nHistorical unit prices have been adjusted starting from row ${firstRowUpdated} down to row ${lastRowUpdated}.\n\nUnit Quantity Footprint Reduction:\n- Sub-Category: -${unitQuantityDelta.toFixed(4)} units.\n- Global Portfolio Total: -${totalUnitQuantityDelta.toFixed(4)} units.`);
}
