function Coded() { // Main function to duplicate and reset daily sheet
  const ss = SpreadsheetApp.getActiveSpreadsheet(); // Get current spreadsheet
  const lastSheet = ss.getActiveSheet(); // Get active sheet as source

  // --- Read A2 date ---
  const raw = lastSheet.getRange("A2").getValue(); // Get date from A2
  const baseDate = new Date(raw); // Convert to date object
  if (isNaN(baseDate.getTime())) { // Check if valid date
    SpreadsheetApp.getUi().alert("Cell A2 does not contain a valid date!"); // Alert if invalid
    return; // Exit function
  }

  // --- New date & name ---
  const tz = Session.getScriptTimeZone(); // Get timezone
  const newDate = new Date(baseDate); // Copy base date
  newDate.setDate(newDate.getDate() + 1); // Add 1 day
  const newSheetName = "Stock (" + Utilities.formatDate(newDate, tz, "yyyy-MM-dd") + ")"; // Create new name

  // --- Duplicate sheet & rename ---
  const newSheet = lastSheet.copyTo(ss); // Copy source sheet
  ss.setActiveSheet(newSheet); // Activate new sheet
  if (ss.getSheetByName(newSheetName)) { // Check if name exists
    SpreadsheetApp.getUi().alert("A sheet named '" + newSheetName + "' already exists."); // Alert if exists
    return; // Exit function
  }
  newSheet.setName(newSheetName); // Set new name

  // --- Set Date in Col A for all data rows ---
  newSheet.getRange("A2:A").setValue(newDate).setNumberFormat("dd/MM/yyyy"); // Update column A with new date

  // --- Locate END in column F (Stock Début), starting from row 2 ---
  const lastRow = newSheet.getLastRow(); // Get last row
  const startRow = 2; // Data starts on line 2
  const dVals = newSheet.getRange(startRow, 6, Math.max(lastRow - startRow + 1, 1), 1).getValues(); // F2:F values
  let endIdx = -1; // Initialize END index
  for (let i = 0; i < dVals.length; i++) { // Loop through F column
    if (String(dVals[i][0]).trim().toUpperCase() === "END") { // Check for "END" (trim, uppercase)
      endIdx = i; // Set index if found
      break; // Stop loop
    }
  }
  if (endIdx < 0) { // If END not found
    SpreadsheetApp.getUi().alert('No "END" marker found in column F.'); // Alert
    return; // Exit function
  }
  const endRow = startRow + endIdx; // Absolute row of END
  const numRows = endRow - startRow; // Rows to process (before END)

  // === STEP 1: Copy N (Quantité finale) → F (Stock Début) ===
  const L_vals = newSheet.getRange(startRow, 14, numRows, 1).getValues(); // N2:N values (Qté Finale)
  newSheet.getRange(startRow, 6, numRows, 1).setValues(L_vals); // Set in F2:F (Stock Début)

  // === STEP 2: For each row, add M's value (Retour) as a constant into P's formula (Total), then reset M ===
  for (let r = startRow; r < endRow; r++) { // Loop through rows
    const kVal = newSheet.getRange(r, 13).getValue(); // Get M (Retour) value
    if (kVal !== "" && typeof kVal === "number" && !isNaN(kVal) && kVal !== 0) { // Check if valid non-zero number
      const cellM = newSheet.getRange(r, 16); // P (Total) cell
      const formulaM = cellM.getFormula(); // Get current formula in P
      if (formulaM && formulaM.length > 0) { // If formula exists
        const body = formulaM.charAt(0) === "=" ? formulaM.substring(1) : formulaM; // Remove '=' if present
        const constStr = (kVal >= 0) ? ("+" + kVal) : ("-" + Math.abs(kVal)); // Create + or - constant
        const newFormula = "=(" + body + ")" + constStr; // New formula with constant added
        cellM.setFormula(newFormula); // Set new formula
      } else { // If no formula
        cellM.setValue(kVal); // Set value directly
      }
    }
    // Reset M (Retour) to 0 regardless
    newSheet.getRange(r, 13).setValue(0); // Set M to 0
  }

  // === STEP 3: Reset other numeric cells to 0 ===
  // Colonnes Protégées (Index): F, M, N, O, P, Q (6, 13, 14, 15, 16, 17)
  const protectedCols = new Set([6, 13, 14, 15, 16, 17]); // Set of protected columns
  for (let c = 1; c <= 26; c++) { // Loop through columns A-Z
    // Exclure A (Date) et les colonnes textes B, C, D, E (2, 3, 4, 5)
    if (c > 5 && !protectedCols.has(c)) { // If column is numeric and not protected
      const rng = newSheet.getRange(startRow, c, numRows, 1); // Range for column
      const vals = rng.getValues(); // Get values
      let dirty = false; // Flag for changes
      for (let r = 0; r < numRows; r++) { // Loop through rows
        if (vals[r][0] !== "" && typeof vals[r][0] === "number" && !isNaN(vals[r][0])) { // If numeric and non-empty
          vals[r][0] = 0; // Set to 0
          dirty = true; // Mark as changed
        }
      }
      if (dirty) rng.setValues(vals); // Set values back if changed
    }
  }

  SpreadsheetApp.getUi().alert(
    "Sheet '" + newSheetName + "' created."
  );
}