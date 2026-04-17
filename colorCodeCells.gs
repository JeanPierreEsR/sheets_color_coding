/**
 * Color-codes cells in a selected range:
 *   Blue    (#0000FF) — hardcoded numeric values (no formula)
 *   Green   (#008000) — formulas referencing another sheet in this document
 *   Black   (#000000) — formulas referencing only the current sheet
 *
 * Cells that are empty or contain non-numeric constants are left untouched.
 *
 * Usage: select a range, then run colorCodeCells() from Extensions > Macros.
 */
function colorCodeCells() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const range = SpreadsheetApp.getActiveRange();
  const sheetName = sheet.getName();

  const formulas = range.getFormulas();   // empty string when no formula
  const values   = range.getValues();

  const numRows = range.getNumRows();
  const numCols = range.getNumColumns();

  for (let r = 0; r < numRows; r++) {
    for (let c = 0; c < numCols; c++) {
      const formula = formulas[r][c];
      const value   = values[r][c];
      const cell    = range.getCell(r + 1, c + 1);

      if (formula !== '') {
        // Cell contains a formula — check whether it references another sheet.
        // Cross-sheet references look like: SheetName! or 'Sheet Name'!
        const crossSheetPattern = /('[^']+'|[A-Za-z0-9_]+)!/;

        if (crossSheetPattern.test(formula)) {
          // Verify the referenced sheet name is not the current sheet.
          // This handles both quoted ('My Sheet'!) and unquoted (Sheet1!) forms.
          const matches = formula.match(/(?:'([^']+)'|([A-Za-z0-9_]+))!/g) || [];
          const currentNormalized = sheetName.toLowerCase().replace(/\s+/g, '');

          const hasExternalRef = matches.some(match => {
            // Strip the trailing !
            const raw = match.slice(0, -1).replace(/^'|'$/g, '');
            return raw.toLowerCase().replace(/\s+/g, '') !== currentNormalized;
          });

          cell.setFontColor(hasExternalRef ? '#008000' : '#000000');
        } else {
          cell.setFontColor('#000000');
        }

      } else if (typeof value === 'number') {
        // Plain numeric constant — no formula
        cell.setFontColor('#0000FF');
      }
      // Empty cells and non-numeric text constants are left unchanged.
    }
  }

  SpreadsheetApp.getUi().alert('Color coding complete!');
}
