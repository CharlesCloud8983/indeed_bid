// Created By Charles Cloud

const SHEET_NAME = 'Projects';    // Tab name to use
const END_COLUMN_LETTER = 'A';    // Column that contains the word "end".
const PUT_TEXT_IN_COLUMNS = ['B','C','D']; // The three columns for 3 text inputs.
const ROOT_FOLDER = '1v0aiUv85cxFF78gJPXvM-Y8e-IG-1hjO';
const TEMPLATE_STATEMENT = '1W7-2wbFJ4Y_JHZM8HPNUhRWmzGmR65PWwV3mOMcHY6I';
const TEMPLATE_BUDGET = '1WUno4GwPK_dPxMjDlDO2nzL1GhOu8ZtVPVyO0XuEOiI';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Projects')
    .addItem('New client', 'showNewClientDialog')
    // .addItem('New Payment Schedule', 'showPaymentScheduleDialog')
    .addToUi();
}

// This is for New Client Part
function showNewClientDialog() {
  const html = HtmlService.createHtmlOutputFromFile('NewClientForm')
    .setWidth(700)
    .setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, 'New client');
}

function addNewClientRow(valB, valC, valD, valTabName, fileId, isoDate) {
  /** Part of new client */
  const ss = SpreadsheetApp.getActive();
  const sheet = SHEET_NAME ? ss.getSheetByName(SHEET_NAME) : ss.getActiveSheet();
  if (!sheet) throw new Error('Could not find the sheet/tab to write to.');

  // Read entire END column once
  const endColA1 = `${END_COLUMN_LETTER}:${END_COLUMN_LETTER}`;
  const colValues = sheet.getRange(endColA1).getValues().map(r => r[0]);

  // Locate "end"
  const endIndex0 = colValues.findIndex(v => String(v).trim().toLowerCase() === 'end');
  if (endIndex0 === -1) throw new Error(`Could not find "end" in column ${END_COLUMN_LETTER}.`);
  let endRow = endIndex0 + 1; // 1-based

  if (endRow <= 1) throw new Error('The "end" marker is at the first row; cannot insert above it.');

  // Helper to test if a row is blank (A..lastColumn)
  const lastCol = sheet.getLastColumn();
  const isRowBlank = (row) => {
    const vals = sheet.getRange(row, 1, 1, lastCol).getValues()[0];
    return vals.every(v => String(v).trim() === '');
  };

  // create a blank by inserting a row before end.
  let newRow = endRow - 1;
  if (!isRowBlank(newRow)) {
    sheet.insertRowsBefore(endRow, 1); // creates a blank row at endRow
    endRow += 1;                       // end shifts down one
    newRow = endRow - 1;               // now blank
  }

  // Compute next number
  const numsAbove = colValues.slice(0, endIndex0);
  const numeric = numsAbove
    .map(v => (typeof v === 'number' ? v : parseInt(String(v).replace(/[, ]/g, ''), 10)))
    .filter(n => !isNaN(n));
  const nextNumber = (numeric.length ? Math.max(...numeric) : 0) + 1;


  const projectFolder = getOrCreateSubFolder(ROOT_FOLDER, valC);

  // --- copy Statement template and rename ---
  const statementTemplateId = TEMPLATE_STATEMENT; // template file ID
  const statementTemplateFile = DriveApp.getFileById(statementTemplateId);
  const newStatementName = `${valC} Statement`;
  const newStatementFile = statementTemplateFile.makeCopy(newStatementName, projectFolder); 
  const newStatementSpreadsheet = SpreadsheetApp.open(newStatementFile);

  // --- update Statement sheet ---
  const stmtSheet = newStatementSpreadsheet.getSheetByName('Statement');
  if (!stmtSheet) throw new Error('Template is missing "Statement" sheet.');
  stmtSheet.getRange('B1').setValue(`${valB} Residence`); // Client name + Residence
  stmtSheet.getRange('B2').setValue(valC);                 // Class

  // --- copy Budget template and rename ---
  const budgetTemplateId = TEMPLATE_BUDGET; // template file ID
  const budgetTemplateFile = DriveApp.getFileById(budgetTemplateId);
  const newBudgetName = `${valC} Budget`;
  const newBudgetFile = budgetTemplateFile.makeCopy(newBudgetName, projectFolder); 
  const newBudgetSpreadsheet = SpreadsheetApp.open(newBudgetFile);

  // --- update Statement sheet ---
  const budgetSummarySheet = newBudgetSpreadsheet.getSheetByName('Summary');
  if (!budgetSummarySheet) throw new Error('Template is missing "Summary" sheet.');
  budgetSummarySheet.getRange('B2').setValue(`${valB}`); // Client name

  const budgetPerformanceSheet = newBudgetSpreadsheet.getSheetByName('Budget Performance');
  if (!budgetPerformanceSheet) throw new Error('Template is missing "Budget Performance" sheet.');
  budgetPerformanceSheet.getRange('I2').setValue(`${valB}`); // Client name
  budgetPerformanceSheet.getRange('B4').setValue(`${valC}`); // Class

  const budgetCostSheet = newBudgetSpreadsheet.getSheetByName('Cost Detail');
  budgetPerformanceSheet.getRange('Y1').setValue(`${newBudgetSpreadsheet.getUrl()}#gid=${budgetCostSheet.getSheetId()}&range=`);


  // Build output row up to furthest target column
  const toColumnIndex = Math.max(1, ...PUT_TEXT_IN_COLUMNS.map(letterToCol));
  const out = new Array(toColumnIndex).fill('');
  out[0] = nextNumber; // Column A
  [valB, valC, valD].forEach((v, i) => {
    const idx = letterToCol(PUT_TEXT_IN_COLUMNS[i]) - 1; // zero-based
    out[idx] = v || '';
  });

  // Write new row into the row directly above "end"
  sheet.getRange(newRow, 1, 1, out.length).setValues([out]);

  // Insert one blank row right before current endRow
  sheet.insertRowsBefore(endRow, 1);
  // "end" automatically shifts down one row.
  sheet.getRange(endRow + 1, letterToCol(END_COLUMN_LETTER)).setValue('end');
  
  // match formatting to the row above
  const refRow = Math.max(1, newRow - 1);
  try {
    const refHeight = sheet.getRowHeight(refRow);
    sheet.setRowHeight(newRow, refHeight);
  } catch (e) {
    // if rows are merged or height unavailable, just skip
  }
  // copy formatting (borders, fills, fonts) from the row above
  sheet.getRange(refRow, 1, 1, lastCol).copyTo(sheet.getRange(newRow, 1, 1, lastCol), { formatOnly: true });

  
  // --- add VLOOKUP/IMPORTRANGE formula in Column E (Original Contract) ---
  const importRangeFormulaE = `=VLOOKUP($E$1,IMPORTRANGE("${newStatementSpreadsheet.getId()}","Statement!B2:C12"),2,FALSE)`;
  sheet.getRange(newRow, 5).setFormula(importRangeFormulaE); // column E is index 5
  // --- add VLOOKUP/IMPORTRANGE formula in Column F (Modifications) ---
  const importRangeFormulaF = `=VLOOKUP($F$1,IMPORTRANGE("${newStatementSpreadsheet.getId()}","Statement!B2:C12"),2,FALSE)`;
  sheet.getRange(newRow, 6).setFormula(importRangeFormulaF); // column F is index 6
  // --- add formula in Column G (sum of E + F) ---
  const sumFormulaG = `=${sheet.getRange(newRow, 5).getA1Notation()}+${sheet.getRange(newRow, 6).getA1Notation()}`;
  sheet.getRange(newRow, 7).setFormula(sumFormulaG); // column G is index 7
  // --- add default value in Column I (20%) ---
  sheet.getRange(newRow, 9).setValue('20%'); // column I is index 9
  // --- add formula in Column H (G * I) ---
  const sumFormulaH = `=${sheet.getRange(newRow, 7).getA1Notation()}*${sheet.getRange(newRow, 9).getA1Notation()}`;
  sheet.getRange(newRow, 8).setFormula(sumFormulaH); // column H is index 8
  // --- add formula in Column J (G - H) ---
  const sumFormulaJ = `=${sheet.getRange(newRow, 7).getA1Notation()}-${sheet.getRange(newRow, 8).getA1Notation()}`;
  sheet.getRange(newRow, 10).setFormula(sumFormulaJ); // column J is index 10
  // --- add formula in Column K ---
  const sumFormulaK = `=${sheet.getRange(newRow, 6).getA1Notation()}-VLOOKUP("CM Payments",IMPORTRANGE("${newStatementSpreadsheet.getId()}","Statement!B1:C15"),2,FALSE)`;
  sheet.getRange(newRow, 11).setFormula(sumFormulaK); // column K is index 11
  // --- add VLOOKUP/IMPORTRANGE formula in Column L ---
  const importRangeFormulaL = `=-VLOOKUP("Payments",IMPORTRANGE("${newStatementSpreadsheet.getId()}","Statement!B1:C15"),2,FALSE)`;
  sheet.getRange(newRow, 12).setFormula(importRangeFormulaL); // column L is index 12
  // --- add formula in Column M (G - L) ---
  const sumFormulaM = `=${sheet.getRange(newRow, 7).getA1Notation()}-${sheet.getRange(newRow, 12).getA1Notation()}`;
  sheet.getRange(newRow, 13).setFormula(sumFormulaM); // column M is index 13
  // --- add formula in Column N (M - J) ---
  const sumFormulaN = `=${sheet.getRange(newRow, 13).getA1Notation()}-${sheet.getRange(newRow, 10).getA1Notation()}`;
  sheet.getRange(newRow, 14).setFormula(sumFormulaN); // column N is index 14
  // --- add formula in Column P (IMPORTRANGE) ---
  const sumFormulaP = `=IMPORTRANGE("${newBudgetSpreadsheet.getId()}","summary!i5:i5")`;
  sheet.getRange(newRow, 16).setFormula(sumFormulaP); // column P is index 16
  // --- add formula in Column O (G - P) ---
  const sumFormulaO = `=${sheet.getRange(newRow, 7).getA1Notation()}-${sheet.getRange(newRow, 16).getA1Notation()}`;
  sheet.getRange(newRow, 15).setFormula(sumFormulaO); // column O is index 15
  // --- add formula in Column Q (IMPORTRANGE) ---
  const sumFormulaQ = `=IMPORTRANGE("${newBudgetSpreadsheet.getId()}","summary!g5:g5")`;
  sheet.getRange(newRow, 17).setFormula(sumFormulaQ); // column Q is index 17
  // --- add formula in Column R (O / E) ---
  const sumFormulaR = `=${sheet.getRange(newRow, 15).getA1Notation()}/${sheet.getRange(newRow, 5).getA1Notation()}`;
  sheet.getRange(newRow, 18).setFormula(sumFormulaR); // column R is index 18
  // --- add formula in Column S (IMPORTRANGE) ---
  const sumFormulaS = `=mid(IMPORTRANGE("${newBudgetSpreadsheet.getId()}","summary!e3:e3"),20,5)`;
  sheet.getRange(newRow, 19).setFormula(sumFormulaS); // column S is index 19
  // --- add formula in Column W (G / U) ---
  const sumFormulaW = `=${sheet.getRange(newRow, 7).getA1Notation()}/${sheet.getRange(newRow, 21).getA1Notation()}`;
  sheet.getRange(newRow, 23).setFormula(sumFormulaW); // column W is index 23

  // duplicate the Template Tab and renamed it
  if (valTabName && valTabName.trim() !== '') {
    const templateTab = ss.getSheetByName('Template Tab');
    if (!templateTab) throw new Error('The "Template Tab" does not exist.');
    const newTab = templateTab.copyTo(ss);
    newTab.setName(valTabName);

    // Move new tab right after the template tab
    const templateIndex = templateTab.getIndex();
    ss.setActiveSheet(newTab);
    ss.moveActiveSheet(templateIndex + 1);

    // Put value from column A (newRow, col 1) into C1 of new tab
    const valFromA1 = sheet.getRange(newRow, 1).getValue();
    newTab.getRange('C1').setValue(valFromA1);

    // restore previously active sheet (optional)
    ss.setActiveSheet(sheet);
  }

  // Create a new row in Cash Flow sheet and update the D
  const cashFlowSheet = ss.getSheetByName("Cash Flow");
  if (!cashFlowSheet) throw new Error('Could not find Cash Flow sheet/tab to write to.');

  // Read entire END column once
  const endColC1 = "C:C";
  const colCValues = cashFlowSheet.getRange(endColC1).getValues().map(r => r[0]);

  // Locate "end"
  const subtotalIndex0 = colCValues.findIndex(v => String(v).trim().toLowerCase() === 'subtotal projects');
  if (subtotalIndex0 === -1) throw new Error(`Could not find "end" in column C.`);
  let endCashFlowRow = subtotalIndex0 + 1; // 1-based

  if (endCashFlowRow <= 1) throw new Error('The "Subtotal Projects" marker is at the first row; cannot insert above it.');

  // Helper to test if a row is blank (A..lastColumn)
  const lastCashCol = cashFlowSheet.getLastColumn();
  const isCashRowBlank = (row) => {
    const vals = cashFlowSheet.getRange(row, 1, 1, lastCashCol).getValues()[0];
    return vals.every(v => String(v).trim() === '');
  };

  // create a blank by inserting a row before end.
  let newCashFlowRow = endCashFlowRow - 1;
  if (!isCashRowBlank(newCashFlowRow)) {
    cashFlowSheet.insertRowsBefore(endCashFlowRow, 1); // creates a blank row at endCashFlowRow
    endCashFlowRow += 1;                       // end shifts down one
    newCashFlowRow = endCashFlowRow - 1;               // now blank
  }
  // match formatting to the row above
  const refCashRow = Math.max(1, newCashFlowRow - 1);
  try {
    const refCashHeight = cashFlowSheet.getRowHeight(refCashRow);
    cashFlowSheet.setRowHeight(newCashFlowRow, refCashHeight);
  } catch (e) {
    // if rows are merged or height unavailable, just skip
  }
  // copy formatting (borders, fills, fonts) from the row above
  cashFlowSheet.getRange(refCashRow, 1, 1, lastCashCol).copyTo(cashFlowSheet.getRange(newCashFlowRow, 1, 1, lastCashCol), { formatOnly: true });
  cashFlowSheet.insertRowsBefore(endCashFlowRow, 1);

  SpreadsheetApp.getActiveSpreadsheet()
    .toast(`Added row ${newRow} with number ${nextNumber}. Created sheet "${newStatementName}".`, 'New client');

  /** Part of New Payment Schedule */
  if (!fileId) throw new Error('Missing file id.');
  const src = SpreadsheetApp.openById(fileId);
  const pay = src.getSheetByName('Payment Schedule');
  if (!pay) throw new Error('No sheet named "Payment Schedule" found in that file.');

  const dataRange = pay.getDataRange();
  const values = dataRange.getValues();
  const rows = values.length;
  const cols = values[0] ? values[0].length : 0;
  let className = valC;

  className = String(className || '').trim();
  if (!className) throw new Error('Class is required to create a new Google Sheet.');

  // const parentInfo = getParentInfo(fileId);
  // const parentId = parentInfo && parentInfo.parentId;
  // if (!parentId) {
  //   throw new Error(
  //     'Could not read the parent folder of the selected file. ' +
  //     'If this file is only “Shared with me”, put it in a shared folder and share that folder with you (Editor / Can organize).'
  //   );
  // }

  const ssName = `${className} Payment Schedule`;
  const created = createSpreadsheetInFolder(ssName, projectFolder.getId());

  // Populate first sheet and rename
  const paymentScheduleSheet = SpreadsheetApp.openById(created.id);
  const targetSheet = paymentScheduleSheet.getSheets()[0];
  targetSheet.setName('Payment Schedule');
  ensureSize(targetSheet, rows, Math.max(1, cols));
  if (rows && cols) {
    const srcRange = pay.getDataRange();
    const tgtRange = targetSheet.getRange(1, 1, rows, cols);

    // Write raw values
    tgtRange.setValues(srcRange.getValues());
    tgtRange.setNumberFormats(srcRange.getNumberFormats());

    // delete column B in the newly created spreadsheet
    if (cols >= 2) {
      targetSheet.deleteColumn(2);
      targetSheet.insertColumnBefore(3);
    }

    var lastRow = Math.max(1, targetSheet.getLastRow());
    var colB = targetSheet.getRange(1, 2, lastRow, 1).getDisplayValues().map(r => String(r[0]).trim().toLowerCase());
    var colD = targetSheet.getRange(1, 4, lastRow, 1).getDisplayValues().map(r => String(r[0]).trim().toLowerCase());

    var headerRow = 0;
    for (var i = 0; i < lastRow; i++) {
      if (colB[i] === 'amount' && colD[i] === 'work description') {
        headerRow = i + 1;
        break;
      }
    }
    if (headerRow === 0) headerRow = 1; // fallback if not found

    // Put "Date" into the new column C on that header row
    targetSheet.getRange(headerRow, 3).setValue('Date');

    // format the Date column cells under the header
    if (!isoDate) return;

    var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(isoDate));
    if (!m) return;

    // Construct a local date (avoids timezone shifts)
    var dateObj = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));

    // Ensure the row exists, then set value + format as a date
    var targetRow = headerRow + 1;
    if (targetSheet.getMaxRows() < targetRow) {
      targetSheet.insertRowsAfter(targetSheet.getMaxRows(), targetRow - targetSheet.getMaxRows());
    }
    targetSheet.getRange(targetRow, 3).setValue(dateObj).setNumberFormat('m/d/yyyy');

    (function copyNumDaysPaste() {
      const activeSS = SpreadsheetApp.getActive(); // your Cash Flow file
      const setup = activeSS.getSheetByName('Setup');
      if (!setup) return;

      const setupLastRow = setup.getLastRow();
      if (!setupLastRow) return;

      const aVals = setup.getRange(1, 1, setupLastRow, 1).getDisplayValues().map(r => String(r[0]).trim().toLowerCase());
      const labelIdx = aVals.findIndex(v => String(v).trim().toLowerCase() === 'num days');

      if (labelIdx === -1) return;

      const startRow = labelIdx + 2; // one row below the label
      if (startRow > setupLastRow) return;

      const raw = setup.getRange(startRow, 1, setupLastRow - (startRow - 1), 1).getValues(); // column B numbers
      const out = [];
      for (let i = 0; i < raw.length; i++) {
        const v = raw[i][0];
        if (v === '' || v === null) break; // stop at first blank
        const n = (typeof v === 'number') ? v : parseFloat(String(v).replace(/,/g, ''));
        if (isNaN(n)) break;
        out.push([n]);
      }
      if (!out.length) return;

      const pasteStart = headerRow + 1; // row under "Date"
      const needRows = pasteStart + out.length - 1;
      if (targetSheet.getMaxRows() < needRows) {
        targetSheet.insertRowsAfter(targetSheet.getMaxRows(), needRows - targetSheet.getMaxRows());
      }
      targetSheet.getRange(pasteStart, 5, out.length, 1).setValues(out).setNumberFormat('0');

      // === Fill running dates in Column C ===
      // C<pasteStart> already has the first Start Date. Now make:
      // C(pasteStart+1) = C(pasteStart) + E(pasteStart)
      // C(pasteStart+2) = C(pasteStart+1) + E(pasteStart+1)
      // … and so on.

      if (out.length > 1) {
        const formulaRows = out.length - 1;                // how many rows to fill under the first date
        const startRow = pasteStart + 1;                   // first row that needs a formula

        // Build formulas like =C9+E9, =C10+E10, ...
        const formulas = Array.from({ length: formulaRows }, (_, i) => {
          const r = startRow + i;
          return [`=C${r-1}+E${r-1}`];
        });

        // Write formulas and format as dates
        targetSheet
          .getRange(startRow, 3, formulaRows, 1)           // Column C
          .setFormulas(formulas)
          .setNumberFormat('m/d/yyyy');
      }

      // Ensure the first date cell is formatted as a date too
      targetSheet.getRange(pasteStart, 3).setNumberFormat('m/d/yyyy');

      // last data row = bottom of the Num Days series we just pasted
      if (!out || !out.length) return;
      var lastDataRow = pasteStart + out.length - 1;

      // Find the "Start of Excavation..." row (Column D starts with that text)
      var dVals = targetSheet
        .getRange(1, 4, targetSheet.getLastRow() || 1, 1)
        .getDisplayValues()
        .map(r => String(r[0]).trim().toLowerCase());

      var excavIdx0 = dVals.findIndex(s => s.startsWith('start of excavation'));
      if (excavIdx0 === -1) return; // nothing to do if not found
      var excavRow = excavIdx0 + 1;  // 1-based

      // Read the two dates as Date objects
      var lastDate = targetSheet.getRange(lastDataRow, 3).getValue(); // Column C
      var excavDate = targetSheet.getRange(excavRow, 3).getValue();   // Column C

      if (!(lastDate instanceof Date) || !(excavDate instanceof Date)) return;

      // Months ≈ (days / 30)
      var days = (lastDate - excavDate) / (1000 * 60 * 60 * 24);
      var months = days / 30;

      // Put into Column D of the last data row
      targetSheet.getRange(lastDataRow + 2, 3).setValue(months).setNumberFormat('0.0');
    })();

    for (let c = 1; c <= cols; c++) {
      targetSheet.setColumnWidth(c, pay.getColumnWidth(c));
    }
    for (let r = 1; r <= rows; r++) {
      targetSheet.setRowHeight(r, pay.getRowHeight(r));
    }

    // Set total of Payment Schedule to Budget Sheet B3
    const paymentScheduleValues = targetSheet.getDataRange().getValues();
    for (let i = 0; i < paymentScheduleValues.length; i++) {
      const label = String(paymentScheduleValues[i][0]).trim().toLowerCase();
      if (label === "total") {
        budgetPerformanceSheet.getRange('B3').setValue(`${paymentScheduleValues[i][1]}`);
      }
    }

    // Copy the values from Column T and Paste to Column C

    const lastTRow = budgetPerformanceSheet.getLastRow();
    const bugetPerformanceColB = budgetPerformanceSheet.getRange(1, 2, lastTRow, 1).getDisplayValues().map(r => String(r[0]).trim().toLowerCase());
    // Find the row with "TOTALS:"
    const totalsIdx0 = bugetPerformanceColB.findIndex(v => v === "totals:");
    if (totalsIdx0 === -1) throw new Error('No "TOTALS:" found in Column B.');
    const endTRow = totalsIdx0; // row before totals
    if (endTRow < 7) throw new Error('Not enough rows before "TOTALS:" to copy.');
    const numTRows = endTRow - 7 + 1;
    // Get values from Column T
    const valuesT = budgetPerformanceSheet.getRange(7, 20, numTRows, 1).getValues();
    // Paste them into Column C
    budgetPerformanceSheet.getRange(7, 3, numTRows, 1).setValues(valuesT);
  }

  // let folderName = '', folderUrl = '';
  // try {
  //   const folder = DriveApp.getFolderById(parentId);
  //   folderName = folder.getName();
  //   folderUrl  = folder.getUrl();
  // } catch (_){}

  // Update the statement file for original contract
  // --- add formula in Column K ---
  const allFiles = projectFolder.getFilesByName(`${className} Statement`);
  if (!allFiles.hasNext()) {
    throw new Error("No file named Statement found in this folder.");
  }
  const statementUrl = allFiles.next();
  const statementFile = SpreadsheetApp.openById(statementUrl.getId());
  const statementSheet = statementFile.getSheets()[0];

  const sumFormula = `=VLOOKUP("TOTAL",IMPORTRANGE("${paymentScheduleSheet.getId()}","Payment Schedule!A1:B40"),2,FALSE)`;
  statementSheet.getRange("C8").setFormula(sumFormula);

  // update the tab of Cash Flow sheet
  updateTabOfCashFlow(paymentScheduleSheet.getId(), valTabName, sheet);

  // set value in Cash Flow sheet
  const targetTab = ss.getSheetByName(valTabName);

  const gid = targetTab.getSheetId();
  const url = `${ss.getUrl()}#gid=${gid}`;

  const richText = SpreadsheetApp.newRichTextValue()
    .setText(valC)
    .setLinkUrl(url)
    .build();

  cashFlowSheet.getRange(newCashFlowRow, 3).setRichTextValue(richText);

  // Set the column D from New Tab's Net cash flow
  const endColB1 = "B:B";
  const colBValues = targetTab.getRange(endColB1).getValues().map(r => r[0]);

  // Locate "end"
  const netIndex0 = colBValues.findIndex(v => String(v).trim().toLowerCase() === 'net cash flow');
  cashFlowSheet.getRange(newCashFlowRow, 4).setFormula(`='${valTabName}'!D${netIndex0+1}`);

  return { 
    newRow, 
    nextNumber, 
    newStatementUrl: 'https://docs.google.com/spreadsheets/d/' + newStatementSpreadsheet.getId(), 
    newBudgetUrl: 'https://docs.google.com/spreadsheets/d/' + newBudgetSpreadsheet.getId(),
    newScheduleUrl: 'https://docs.google.com/spreadsheets/d/' + paymentScheduleSheet.getId()
  };
}

/** convert column letter(s) to 1-based index (A=1, Z=26, AA=27, etc.) */
function letterToCol(letter) {
  let col = 0;
  const s = letter.toUpperCase().trim();
  for (let i = 0; i < s.length; i++) {
    col = col * 26 + (s.charCodeAt(i) - 64);
  }
  return col;
}
// End of the New Client Part

/**
 * Get or create a subfolder inside a parent folder by name
 * @param {GoogleAppsScript.Drive.Folder} parentFolder - the parent folder
 * @param {string} subFolderName - the name of the subfolder to create
 * @return {GoogleAppsScript.Drive.Folder} - the found or newly created folder
 */
function getOrCreateSubFolder(parentFolderId, subFolderName) {
  const parentFolder = DriveApp.getFolderById(parentFolderId);
  const folders = parentFolder.getFoldersByName(subFolderName);
  if (folders.hasNext()) {
    return folders.next();  // folder already exists
  } else {
    return parentFolder.createFolder(subFolderName); // create new one
  }
}

// Search Google Drive for Google Sheets by name
function searchSpreadsheets(query) {
  const q = (query || '').trim();
  if (!q) return [];
  const safe = q.replace(/'/g, "\\'"); // escape single quotes
  const files = DriveApp.searchFiles(
    "mimeType = 'application/vnd.google-apps.spreadsheet' and trashed = false and title contains '" + safe + "'"
  );

  const results = [];
  let count = 0;
  while (files.hasNext() && count < 10) { // limit to top 10
    const f = files.next();
    results.push({
      id: f.getId(),
      name: f.getName(),
      url: f.getUrl(),
      updated: f.getLastUpdated() ? f.getLastUpdated().toISOString() : ''
    });
    count++;
  }

  // sort newest first
  results.sort((a,b) => (b.updated || '').localeCompare(a.updated || ''));
  return results;
}

// Get a small preview (first 10 rows x 10 cols) from "Payment Schedule" sheet in the selected file
function getPaymentSchedulePreview(fileId) {
  if (!fileId) throw new Error('Missing file id.');
  const src = SpreadsheetApp.openById(fileId);
  const sh = src.getSheetByName('Payment Schedule');
  if (!sh) throw new Error('No sheet named "Payment Schedule" found in that file.');

  const lastRow = Math.min(sh.getLastRow(), 10);
  const lastCol = Math.min(sh.getLastColumn(), 10);
  const values = lastRow && lastCol ? sh.getRange(1, 1, lastRow, lastCol).getValues() : [];
  return {
    fileName: src.getName(),
    rows: lastRow,
    cols: lastCol,
    preview: values
  };
}

function ensureSize(sheet, minRows, minCols) {
  if (sheet.getMaxRows() < minRows) sheet.insertRowsAfter(sheet.getMaxRows(), minRows - sheet.getMaxRows());
  if (sheet.getMaxColumns() < minCols) sheet.insertColumnsAfter(sheet.getMaxColumns(), minCols - sheet.getMaxColumns());
}

function sanitizeName(s) {
  // Sheets forbids certain characters in names; keep it simple.
  return String(s).replace(/[\\/:?*\[\]]/g, '-').slice(0, 95);
}

function uniqueSheetName(ss, base) {
  let name = base;
  let i = 2;
  while (ss.getSheetByName(name)) {
    name = `${base} (${i})`;
    i++;
  }
  return name;
}

function getParentInfo(fileId) {
  // Try DriveApp first (works for "My Drive" folders)
  try {
    var it = DriveApp.getFileById(fileId).getParents();
    if (it.hasNext()) {
      var f = it.next();
      return { parentId: f.getId(), isRoot: false };
    }
  } catch (e) {
    // ignore and fall through to Advanced Drive
  }

  // Advanced Drive: try v3-style 
  try {
    var meta3 = Drive.Files.get(fileId, { supportsAllDrives: true, fields: 'parents' });
    if (meta3 && meta3.parents && meta3.parents.length) {
      return { parentId: meta3.parents[0], isRoot: false };
    }
  } catch (e1) {
    // ignore and try v2
  }

  // Advanced Drive v2-style
  try {
    var meta2 = Drive.Files.get(fileId, { supportsTeamDrives: true }); // no fields filter (safer)
    if (meta2 && meta2.parents && meta2.parents.length) {
      var p = meta2.parents[0];
      return { parentId: p.id || null, isRoot: !!p.isRoot };
    }
  } catch (e2) {
    throw new Error('Drive.Files.get failed (v3 and v2). Last error: ' + (e2.message || e2));
  }

  return { parentId: null, isRoot: false };
}

/** Creates a Google Sheet INSIDE a specific folder, for either v3 or v2 Advanced Drive. */
function createSpreadsheetInFolder(name, parentFolderId) {
  // Prefer v3 if available
  if (Drive && Drive.Files && typeof Drive.Files.create === 'function') {
    return Drive.Files.create(
      {
        name: name,
        mimeType: 'application/vnd.google-apps.spreadsheet',
        parents: parentFolderId ? [parentFolderId] : []
      },
      null,
      { supportsAllDrives: true }
    );
  }

  // Fallback to v2
  if (Drive && Drive.Files && typeof Drive.Files.insert === 'function') {
    return Drive.Files.insert(
      {
        title: name,
        mimeType: 'application/vnd.google-apps.spreadsheet',
        parents: parentFolderId ? [{ id: parentFolderId }] : []
      },
      null,
      { supportsTeamDrives: true }
    );
  }

  throw new Error('Advanced Drive service is not enabled. In Apps Script: Services (puzzle icon) + add “Drive API”.');
}

function updateTabOfCashFlow(newSSId, tabName, cashFlowSheet) {
  const targetSS = SpreadsheetApp.openById(cashFlowSheet);
  const tabSheet = targetSS.getSheetByName(tabName);
  if (!tabSheet) throw new Error(`Sheet ${tabName} not found in target spreadsheet.`);

  // Construct IMPORTRANGE formula pointing to the new Payment Schedule
  // const formula = `=IMPORTRANGE("${newSSId}", "Payment Schedule!A:Z")`;
  const formula = `=LET(
    data, IMPORTRANGE("${newSSId}","Payment Schedule!A:Z"),
    headerRow, MATCH("Payment", INDEX(data,,1), 0),
    FILTER(
      data,
      SEQUENCE(ROWS(data)) > headerRow
    )
  )`;

  // Write formula to AD6
  tabSheet.getRange('AD6').setFormula(formula);
}

function test_import_new_client_sheet() {
  const fileId = '17LphdunxBtGXkqTgiclOf6TJH1tKluvNr8-6dsx3pPk';
  const res = addNewClientRow('Test Charles', 'Test Charles', '125TC', fileId, '2025-08-22');
}
