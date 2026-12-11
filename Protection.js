/**
 * Protect every cell that currently contains a formula in every sheet.
 * Existing protections created by this function are replaced; unrelated
 * protections are left unchanged.
 *
 * Run this function manually after adding new formula ranges.
 */
function protectFormulaCells() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const descriptionPrefix = "AUTO_FORMULA_PROTECTION:";
  let protectedRangeCount = 0;

  ss.getSheets().forEach(sheet => {
    sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(protection => {
      if (String(protection.getDescription()).indexOf(descriptionPrefix) === 0 && protection.canEdit()) {
        protection.remove();
      }
    });

    const dataRange = sheet.getDataRange();
    const formulas = dataRange.getFormulas();
    const firstRow = dataRange.getRow();
    const firstColumn = dataRange.getColumn();

    formulas.forEach((row, rowIndex) => {
      let runStart = -1;

      row.forEach((formula, columnIndex) => {
        const hasFormula = formula !== "";

        if (hasFormula && runStart === -1) runStart = columnIndex;

        const isEndOfRun = runStart !== -1 && (!hasFormula || columnIndex === row.length - 1);
        if (isEndOfRun) {
          const runEnd = hasFormula && columnIndex === row.length - 1
            ? columnIndex
            : columnIndex - 1;
          const range = sheet.getRange(
            firstRow + rowIndex,
            firstColumn + runStart,
            1,
            runEnd - runStart + 1
          );
          const protection = range.protect();
          protection.setDescription(descriptionPrefix + sheet.getName());
          protection.setWarningOnly(false);
          protection.removeEditors(protection.getEditors());
          if (protection.canDomainEdit()) protection.setDomainEdit(false);
          protectedRangeCount++;
          runStart = -1;
        }
      });
    });
  });

  return "Protected " + protectedRangeCount + " formula ranges.";
}

/**
 * Protect the Responses sheet while leaving L and N available for payment
 * checkbox edits.
 */
function protectResponsesExceptCheckboxes() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Responses");
  if (!sheet) throw new Error("Responses sheet was not found.");

  const responseProtectionPrefix = "AUTO_RESPONSES_PROTECTION:";
  const formulaProtectionPrefix = "AUTO_FORMULA_PROTECTION:Responses";

  sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(protection => {
    const description = String(protection.getDescription());
    if ((description.indexOf(responseProtectionPrefix) === 0 ||
         description === formulaProtectionPrefix) && protection.canEdit()) {
      protection.remove();
    }
  });

  ["A:K", "M:M", "O:O"].forEach(columnRange => {
    const protection = sheet.getRange(columnRange).protect();
    protection.setDescription(responseProtectionPrefix + columnRange);
    protection.setWarningOnly(false);
    protection.removeEditors(protection.getEditors());
    if (protection.canDomainEdit()) protection.setDomainEdit(false);
  });

  return "Protected Responses columns A:K, M, and O. Columns L and N remain editable.";
}
