const K_CATEGORY_RANGE = "B1:B11"
const K_CATEGORY_UNIT_PRICE_RANGE = "C1:C11"

/**
 * Configuration Constants
 * Modify these values if your sheet layout or structural regions change.
 */
// Row structures
const K_SUMMARY_START_ROW = 1;
const K_SUMMARY_END_ROW = 10;
const K_SUMMARY_TOTALS_ROW = 11;

// Column positions (1 = A, 2 = B, 3 = C, etc.)
const K_TICKER_COL = 1;       // Col A
const K_CATEGORY_COL = 2;     // Col B
const K_COL_UNIT_PRICE = 3;     // Col C (Summary Table)
const K_COL_QUANTITY = 4;       // Col D (Summary Table)
const K_COL_DETAIL_QTY = 5;     // Col E (Detail Rows)
const K_COL_DETAIL_PRICE = 6;   // Col F (Detail Rows)

const K_INVESTMENTS_SHEET = "Investments";
const K_HISTORY_SHEET = "History";
const K_DIVIDEND_LOG_SHEET = "Dividend Log";
const K_START_ROW = 48;           // The first row of the unitized approach data
const K_HEADER_ROW = 1;           // The row containing category names in History sheet
const K_TOTAL = "Total";

// Decimal precision for rounding JavaScript floats
const K_ROUNDING_PRECISION = 8;

// Invoked weekly to capture historical values.
function appendHistory() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var investments = spreadsheet.getSheetByName(K_INVESTMENTS_SHEET)
  var history = spreadsheet.getSheetByName(K_HISTORY_SHEET)
  var values = investments.getRange(K_CATEGORY_RANGE).getValues().flat();
  var unitPrices = investments.getRange(K_CATEGORY_UNIT_PRICE_RANGE).getValues().flat();
  var newRow = [new Date().toLocaleDateString(), ...values, "", ...unitPrices];
  history.appendRow(newRow);
}

/**
 * Automatically creates a custom menu when the spreadsheet opens.
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Investment')
    .addItem('Update Quantity', 'updateDetailQuantity')
    .addItem('Retroactive Dividend Update', 'retroactiveDividendUpdate')
    .addItem('Batch Dividend Update', 'batchDividendUpdate')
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
  if (sheet.getName() !== K_INVESTMENTS_SHEET) {
    ui.alert(`Error: You must run this script while looking at the "${K_INVESTMENTS_SHEET}" tab.`);
    return;
  }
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
  const entryId = sheet.getRange(selectedRow, K_TICKER_COL).getValue(); 
  const lookupKey = sheet.getRange(selectedRow, K_CATEGORY_COL).getValue(); 
  const currentQuantity = sheet.getRange(selectedRow, K_COL_DETAIL_QTY).getValue(); 
  const unitPrice = sheet.getRange(selectedRow, K_COL_DETAIL_PRICE).getValue(); 
  
  // Quick sanity check if the selected row is completely blank
  if (!entryId && !lookupKey) {
    ui.alert('Error', 'The selected row appears to be empty.', ui.ButtonSet.OK);
    return;
  }
  
  // 2. Lookup in the summary table bounding region
  const categoryInfo = getCategoryInfo(false);
  const summaryRowIndex = lookupKey in categoryInfo ? categoryInfo[lookupKey].summaryRow : -1;
  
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
 * Executes the retroactive dividend phantom trick workflow.
 */
function retroactiveDividendUpdate() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  
  // 1. Validate the active row and sheet
  const activeSheet = ss.getActiveSheet();
  if (activeSheet.getName() !== K_INVESTMENTS_SHEET) {
    ui.alert(`Error: You must run this script while looking at the "${K_INVESTMENTS_SHEET}" tab.`);
    return;
  }
  
  const categoryInfos = getCategoryInfo(true);
  const activeRow = activeSheet.getActiveCell().getRow();
  const ticker = activeSheet.getRange(activeRow, K_TICKER_COL).getValue().toString().trim();
  const categoryName = activeSheet.getRange(activeRow, K_CATEGORY_COL).getValue().toString().trim();
  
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
  const result = dividendUpdateInternal(categoryInfos, dividendDate, categoryName, dividendAmount);
  ui.alert(`Success!\n\nHistorical unit prices have been adjusted starting from row ${result.firstRowUpdated} down to row ${result.lastRowUpdated}.\n\nUnit Quantity Footprint Reduction:\n- Sub-Category: ${result.unitQuantityDelta.toFixed(4)} units.\n- Global Portfolio Total: ${result.totalUnitQuantityDelta.toFixed(4)} units.`);
}

function getTickerToCategoryMap(categoryInfo) {
  const investmentSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(K_INVESTMENTS_SHEET);
  if (!investmentSheet) {
    throw new Error("No " + K_INVESTMENTS_SHEET + " tab");
  }
  const firstCol = Math.min(K_TICKER_COL, K_CATEGORY_COL);
  const candidateArray = investmentSheet.getRange(K_SUMMARY_TOTALS_ROW + 1, firstCol, 
      investmentSheet.getLastRow() - K_SUMMARY_TOTALS_ROW, Math.max(K_TICKER_COL, K_CATEGORY_COL) - firstCol + 1).getValues();
  const result = {};
  for (let i = 0; i < candidateArray.length; i++) {
    const category = candidateArray[i][K_CATEGORY_COL - 1];
    if (!(category in categoryInfo) || category in result)
      continue;
    result[candidateArray[i][K_TICKER_COL - 1]] = category;
  }
  return result;
}

function batchDividendUpdate() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  if (sheet.getName() !== K_DIVIDEND_LOG_SHEET) {
    ui.alert(`Error: You must run this script while looking at the "${K_DIVIDEND_LOG_SHEET}" tab and select the range of the table to apply.`);
    return;
  }
  const range = ss.getActiveRange();
  if (!range || range.getHeight() < 1) {
    ui.alert(`Error: You must run this script while looking at the "${K_DIVIDEND_LOG_SHEET}" tab and select the range of the table to apply.`);
    return;
  }
  const categoryInfos = getCategoryInfo(true);
  const tickerToCategory = getTickerToCategoryMap(categoryInfos);

  const values = sheet.getRange(range.getRow(), 1, range.getHeight(), 4).getValues();
  const entries = {};
  const merge = (entry1, entry2) => ({ ...entry1, amount: entry1.amount + entry2.amount });
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    if (!(row[0] instanceof Date)) {
      ui.alert(`Error: row "${range.getRow() + i}" contains a non-date in column A: "${row[0]}"`);
      return;
    }
    if (!(row[1] in tickerToCategory)) {
      ui.alert(`Error: row "${range.getRow() + i}" contains an unknown ticker in column B: "${row[1]}"`);
      return;
    }
    if (isNaN(row[3]) || row[3] <= 0) {
      ui.alert(`Error: row "${range.getRow() + i}" contains bad dividend amount in column D: "${row[3]}"`);
      return;
    }
    const category = tickerToCategory[row[1]];
    sheet.getRange(range.getRow() + i, 3).setValue(category);
    const key = category + ":" + row[0];
    const entry = {date: row[0], category: category, amount: row[3]};
    entries[key] = key in entries ? merge(entries[key], entry) : entry;
  }
  const sorted = Object.values(entries).sort((a, b) => a.date - b.date);
  Logger.log("sorted:" + JSON.stringify(sorted));
  for (let i = 0; i < sorted.length; i++) {
    let result = dividendUpdateInternal(categoryInfos, sorted[i].date, sorted[i].category, sorted[i].amount);
    sheet.getRange(range.getRow() + i, 5, 1, 2).setValues([[result.unitQuantityDelta, result.totalUnitQuantityDelta]]);
  }
}

function getCategoryInfo(withHistory) {
  const investmentSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(K_INVESTMENTS_SHEET);
  if (!investmentSheet) {
    throw new Error("No " + K_INVESTMENTS_SHEET + " tab");
  }
  const categoryCount = K_SUMMARY_TOTALS_ROW - K_SUMMARY_START_ROW + 1;
  const categories = investmentSheet.getRange(K_SUMMARY_START_ROW, 1, categoryCount, 1).getValues();

  const historySheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(K_HISTORY_SHEET);
  if (!historySheet) {
    throw new Error("No " + K_HISTORY_SHEET + " tab");
  }
  let lastCol = 0;
  let headers = [];
  if (withHistory) {
    lastCol = historySheet.getLastColumn();
    headers = historySheet.getRange(K_HEADER_ROW, 2, 1, lastCol).getValues()[0];
  }
  let result = {};
  for (let r = K_SUMMARY_START_ROW; r <= K_SUMMARY_TOTALS_ROW; r++) {
    const index = r - K_SUMMARY_START_ROW
    const k = categories[index]
    let v = {summaryRow: r, index: index};
    if (withHistory) {
      const c = r - K_SUMMARY_START_ROW;
      if (k != headers[c]) {
        throw new Error("Unexpected header " + headers[c] + " in col " + String.fromCharCode(65 + c) + " expected="+ k +" in tab " + K_HISTORY_SHEET);
      }
      const cup = c + categoryCount + 1;
      if (k != headers[cup]) {
        throw new Error("Unexpected header " + headers[cup] + " in col " + String.fromCharCode(65 + cup) + " expected="+ k +" in tab " + K_HISTORY_SHEET);
      }
      v = {...v, ...{categoryTotalCol: c + 2, unitPriceCol: cup + 2, unitPriceIndex: cup}};
    }
    result[k] = v;
  }
  return result;
}

function debug() {
  const categoryInfo = getCategoryInfo(false);
  Logger.log("with true " + JSON.stringify(getTickerToCategoryMap(categoryInfo)));
}

function dividendUpdateInternal(categoryInfos, dividendDate, categoryName, dividendAmount) {
  // 3. Locate historical tracking columns
  const historySheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(K_HISTORY_SHEET);
  if (!historySheet) {
    throw new Error("Missing " + K_HISTORY_SHEET + " tab");
  }
  const investmentSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(K_INVESTMENTS_SHEET);
  if (!investmentSheet) {
    throw new Error("Missing " + K_INVESTMENTS_SHEET + " tab");
  }
  
  if (!(categoryName in categoryInfos)) {
    throw new Error(`Could not find category "${categoryName}".`);
  }
  if (!(K_TOTAL in categoryInfos)) {
    throw new Error(`Could not find category "${K_TOTAL}".`);
  }
  const categoryInfo = categoryInfos[categoryName];
  const totalInfo = categoryInfos[K_TOTAL];
  
  // 4. Find the target rows in the History sheet
  const lastRow = historySheet.getLastRow();
  if (lastRow < K_START_ROW) {
    throw new Error(`No data found in "${K_HISTORY_SHEET}" starting from row ${K_START_ROW}.`);
  }
  
  const maxColRequired = Math.max(categoryInfo.categoryTotalCol, categoryInfo.unitPriceCol, totalInfo.categoryTotalCol, totalInfo.unitPriceCol);
  const historyRange = historySheet.getRange(K_START_ROW, 1, (lastRow - K_START_ROW) + 1, maxColRequired);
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
    throw new Error("Could not find a historical tracking row on or after the specified dividend date.");
  }
  
  // 5. Execute Mathematical Adjustments
  let unitQuantityDelta = 0;
  let totalUnitQuantityDelta = 0;
  let firstRowUpdated = K_START_ROW + firstMatchingIndex;
  let lastRowUpdated = firstRowUpdated;
  
  // Independent loop operational lifecycles
  let updateCategory = true;
  let updateTotal = true;
  
  for (let i = firstMatchingIndex; i < historyData.length; i++) {
    let currentRowNum = K_START_ROW + i;
    
    let totalCategoryValue = parseFloat(historyData[i][categoryInfo.categoryTotalCol - 1]);
    let K_CATEGORY_UNIT_PRICE_RANGE = parseFloat(historyData[i][categoryInfo.unitPriceCol - 1]);
    let totalTotalValue = parseFloat(historyData[i][totalInfo.categoryTotalCol - 1]);
    let totalUnitPrice = parseFloat(historyData[i][totalInfo.unitPriceCol - 1]);
    
    // Initial validation check on the first row
    if (i === firstMatchingIndex) {
      if (!historyData[i][0] || isNaN(totalCategoryValue) || isNaN(K_CATEGORY_UNIT_PRICE_RANGE) || totalCategoryValue === 0 || isNaN(totalTotalValue) || isNaN(totalUnitPrice) || totalTotalValue === 0) {
        throw new Error("The initial matching historical row contains invalid data or a zero value. Cannot process dividend math.");
      }
    }
    
    if (i === firstMatchingIndex) {
      // Logic for the first matching row: Calculate base metrics and set frozen delta footprints
      let oldQuantity = totalCategoryValue / K_CATEGORY_UNIT_PRICE_RANGE;
      let newUnitPrice = (totalCategoryValue + dividendAmount) / oldQuantity;
      unitQuantityDelta = dividendAmount / newUnitPrice;
      historySheet.getRange(currentRowNum, categoryInfo.unitPriceCol).setValue(newUnitPrice);
      
      let oldTotalQuantity = totalTotalValue / totalUnitPrice;
      let newTotalUnitPrice = (totalTotalValue + dividendAmount) / oldTotalQuantity;
      totalUnitQuantityDelta = dividendAmount / newTotalUnitPrice;
      historySheet.getRange(currentRowNum, totalInfo.unitPriceCol).setValue(newTotalUnitPrice);
    } else {
      // Subsequent rows: Handle tracking streams independently
      if (updateCategory) {
        if (!historyData[i][0] || isNaN(totalCategoryValue) || isNaN(K_CATEGORY_UNIT_PRICE_RANGE) || totalCategoryValue === 0) {
          updateCategory = false;
        } else {
          let currentQuantity = totalCategoryValue / K_CATEGORY_UNIT_PRICE_RANGE;
          let updatedQuantity = currentQuantity - unitQuantityDelta;
          
          if (currentQuantity <= 0 || updatedQuantity <= 0) {
            updateCategory = false;
          } else {
            let newCategoryUnitPrice = totalCategoryValue / updatedQuantity;
            historySheet.getRange(currentRowNum, categoryInfo.unitPriceCol).setValue(newCategoryUnitPrice);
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
            historySheet.getRange(currentRowNum, totalInfo.unitPriceCol).setValue(newTotalUnitPrice);
          }
        }
      }
      
      if (!updateCategory && !updateTotal) break; // Break entirely if both tracks are completed
    }
    lastRowUpdated = currentRowNum;
  }

  // 5.5 Synchronize the live Investments tab with the final updated history metrics
  // 1. Fetch, reduce, and update specific sub-category Unit Quantity (Col D)
  const currentLiveQty = investmentSheet.getRange(categoryInfo.summaryRow, K_COL_QUANTITY).getValue();
  const updatedLiveQty = roundToPrecision(currentLiveQty - unitQuantityDelta, K_ROUNDING_PRECISION);
  investmentSheet.getRange(categoryInfo.summaryRow, K_COL_QUANTITY).setValue(updatedLiveQty);
  
  // 2. Fetch, reduce, and update global Summary Totals Row Quantity (Row 11, Col D)
  const currentTotalsLiveQty = investmentSheet.getRange(K_SUMMARY_TOTALS_ROW, K_COL_QUANTITY).getValue();
  const updatedTotalsLiveQty = roundToPrecision(currentTotalsLiveQty - totalUnitQuantityDelta, K_ROUNDING_PRECISION);
  investmentSheet.getRange(K_SUMMARY_TOTALS_ROW, K_COL_QUANTITY).setValue(updatedTotalsLiveQty);
  
  Logger.log(`Synchronized Investments tab row ${categoryInfo.summaryRow} (${categoryName}): Updated Qty = ${updatedLiveQty}.`);
  Logger.log(`Synchronized Investments tab Summary Totals Row ${K_SUMMARY_TOTALS_ROW}: Updated Total Qty = ${updatedTotalsLiveQty}.`);
  
  // 6. Log completion metric to AppsScript Execution logs
  Logger.log(`Updated rows [${firstRowUpdated}, ${lastRowUpdated}] to reduce ${categoryName} quantity by ${unitQuantityDelta.toFixed(4)} and Total quantity by ${totalUnitQuantityDelta.toFixed(4)}, due to a dividend of ${dividendAmount}, paid on ${dividendDate}`);
  return {firstRowUpdated: firstRowUpdated, lastRowUpdated: lastRowUpdated,
          unitQuantityDelta: unitQuantityDelta, totalUnitQuantityDelta: totalUnitQuantityDelta};
}
