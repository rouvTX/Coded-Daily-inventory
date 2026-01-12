function Dailyreport() { // Main function to generate the report extract
  const ss = SpreadsheetApp.getActiveSpreadsheet(); // Get the current spreadsheet
  const source = ss.getActiveSheet(); // Get the active sheet as source
  const lastRow = source.getLastRow(); // Get the last row with data in source
  const startRow = 1; // Start from row 1 (includes headers)
  
  // Locate END in column D (4th column)
  const dVals = source.getRange(startRow, 4, lastRow, 1).getValues(); // Get values from D1 to D:lastRow
  let endIdx = -1; // Initialize index of END
  for (let i = 0; i < dVals.length; i++) { // Loop through D column values
    if (String(dVals[i][0]).trim().toUpperCase() === "END") { // Check if value is "END" (trimmed, uppercase)
      endIdx = i + startRow; // Set absolute row of END
      break; // Stop loop once found
    }
  }
  if (endIdx < 0) { // If END not found
    SpreadsheetApp.getUi().alert('No "END" marker found in column D.'); // Show alert
    return; // Exit function
  }
  const numRows = endIdx; // Number of rows to copy (headers + data up to END)

  // Wanted columns (1-based: A=1, B=2, C=3, D=4, E=5, K=11, L=12, O=15)
  const wantedCols = [1, 2, 3, 4, 5, 11, 12, 15]; // Array of columns to extract

  // New sheet name
  const newSheetName = source.getName() + " Extract"; // Name based on source sheet + " Extract"
  let newSheet = ss.getSheetByName(newSheetName); // Check if sheet exists
  if (newSheet) ss.deleteSheet(newSheet); // Delete if exists to overwrite
  newSheet = ss.insertSheet(newSheetName); // Insert new sheet

  // Batch copy values and formats
  wantedCols.forEach((col, i) => { // Loop through wanted columns
    const srcRange = source.getRange(startRow, col, numRows, 1); // Source range for column
    const tgtRange = newSheet.getRange(startRow, i + 1, numRows, 1); // Target range in new sheet
    tgtRange.setValues(srcRange.getDisplayValues()); // Copy display values
    srcRange.copyTo(tgtRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false); // Copy formats only
  });

  // Preserve merges (batch process)
  const merges = source.getRange(startRow, 1, numRows, source.getLastColumn()).getMergedRanges(); // Get all merges in source
  merges.forEach(m => { // Loop through each merge range
    const mRow = m.getRow(); // Merge row
    const mCol = m.getColumn(); // Merge column
    const mRows = m.getNumRows(); // Merge height
    const mCols = m.getNumColumns(); // Merge width
    const overlap = wantedCols.filter(c => c >= mCol && c < mCol + mCols); // Find overlapping wanted columns
    if (overlap.length > 0) { // If overlap exists
      const newStart = wantedCols.indexOf(overlap[0]) + 1; // New start column
      const newEnd = wantedCols.indexOf(overlap[overlap.length - 1]) + 1; // New end column
      newSheet.getRange(mRow, newStart, mRows, newEnd - newStart + 1).merge(); // Apply merge in new sheet
    }
  });

  // Auto-resize all columns
  for (let j = 1; j <= wantedCols.length; j++) { // Loop through new columns
    newSheet.autoResizeColumn(j); // Resize to fit content
  }

  // Log the generation (optional, remove if not needed)
  logReport(newSheetName, new Date()); // Call log function
  SpreadsheetApp.getUi().alert('Report sheet created: ' + newSheetName); // Alert success
}

function logReport(sheetName, date) { // Function to log report generation
  const ss = SpreadsheetApp.getActiveSpreadsheet(); // Get spreadsheet
  let logSheet = ss.getSheetByName('Log'); // Get or create Log sheet
  if (!logSheet) { // If Log sheet doesn't exist
    logSheet = ss.insertSheet('Log'); // Insert new sheet
    logSheet.getRange('A1:B1').setValues([['Date', 'Report Name']]); // Set headers
  }
  logSheet.appendRow([date, sheetName]); // Append new log entry
}