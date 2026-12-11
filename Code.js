function doGet() {
  return HtmlService.createHtmlOutputFromFile("form")
    .addMetaTag("viewport", "width=device-width, initial-scale=1, viewport-fit=cover")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getBooks() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Purchase History"); 
  
  if (!sheet) return []; 
  
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return []; 
  
  const data = sheet.getRange(3, 4, lastRow - 2, 2).getValues();
  
  const uniqueBooksMap = new Map();
  
  data.forEach(row => {
    const bookName = String(row[0]).trim();
    const bookPrice = Number(row[1]);
    
    if (bookName !== "" && bookPrice > 0 && !uniqueBooksMap.has(bookName)) {
      uniqueBooksMap.set(bookName, bookPrice);
    }
  });
  
  const bookList = [];
  uniqueBooksMap.forEach((price, name) => {
    bookList.push({ name: name, price: price });
  });
  
  return bookList;
}

function normalizeCellValue(value) {
  if (value instanceof Date) return String(value.getTime());
  return String(value === null || value === undefined ? "" : value).trim();
}

function normalizeSheetDate(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return value;

  const text = String(value === null || value === undefined ? "" : value).trim();
  const dateParts = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (dateParts) {
    return new Date(Number(dateParts[3]), Number(dateParts[2]) - 1, Number(dateParts[1]));
  }

  const parsed = new Date(text);
  return isNaN(parsed.getTime()) ? value : parsed;
}

function submissionKey(row) {
  // B:G identify one form submission. The extra fields prevent two submissions
  // made at the same time by the same devotee from sharing checkbox state.
  return [1, 2, 3, 4, 5, 6].map(index => normalizeCellValue(row[index])).join("|");
}

function getSubmissionGroups(rows) {
  const groups = [];
  let start = 0;

  for (let i = 0; i < rows.length; i++) {
    const currentKey = submissionKey(rows[i]);
    const nextKey = i + 1 < rows.length ? submissionKey(rows[i + 1]) : null;
    if (i === rows.length - 1 || currentKey !== nextKey) {
      groups.push({ start: start, end: i });
      start = i + 1;
    }
  }
  return groups;
}

function submitToSheet(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  let result;
  try {
    result = submitToSheetLocked(data);
  } finally {
    lock.releaseLock();
  }

  // Contact creation is a separate network operation and should not hold up
  // other sheet submissions. A contact failure must not undo a saved entry.
  try {
    saveContact(data);
  } catch (error) {
    console.error("Contact creation failed: " + error.message);
  }

  return result;
}

function ensureResponsesHeaders(sheet) {
  if (sheet.getLastRow() !== 0) return;

  sheet.appendRow(["S.No.", "Timestamp", "DEVOTEE", "Address", "Name", "Mobile", "Remarks", "Book", "Quantity", "TOTAL AMOUNT", "LAXMI RECEIVED", "", "", "", "REMAINING"]);
  sheet.getRange("K1:N1").merge();
  sheet.getRange("K1").setValue("LAXMI RECEIVED").setHorizontalAlignment("center").setFontWeight("bold").setBackground("#d9ead3");

  ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "O"].forEach(column => {
    sheet.getRange(column + "1:" + column + "2").merge();
  });

  sheet.getRange("K2").setValue("CASH");
  sheet.getRange("L2").setValue("PAID?");
  sheet.getRange("M2").setValue("ONLINE");
  sheet.getRange("N2").setValue("PAID?");
  sheet.getRange("K2:N2").setFontWeight("bold").setHorizontalAlignment("center").setBackground("#d9ead3");
  sheet.getRange("A1:J2").setBackground("#f3f3f3").setFontWeight("bold");
  sheet.getRange("O1:O2").setBackground("#f3f3f3").setFontWeight("bold").setHorizontalAlignment("center");
  sheet.getRange("A1:O2").setHorizontalAlignment("center").setVerticalAlignment("middle");
  sheet.setFrozenRows(2);

  [60, 100, 220, 200, 150, 150, 180, 100, 80, 100, 90, 60, 90, 60, 100]
    .forEach((width, index) => sheet.setColumnWidth(index + 1, width));
}

function submitToSheetLocked(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("Responses");
  if (!sheet) sheet = ss.insertSheet("Responses");
  ensureResponsesHeaders(sheet);

  // Read only the current used row count, never entire A:O columns.
  const usedRowCount = Math.max(sheet.getLastRow(), 2);
  const existingData = sheet.getRange(1, 1, usedRowCount, 15).getValues();
  let actualLastRow = 1;
  for (let i = existingData.length - 1; i >= 0; i--) {
    if (existingData[i].some(cell => cell !== "" && cell !== null)) {
      actualLastRow = i + 1;
      break;
    }
  }

  let previousSerial = 0;
  for (let i = 2; i < actualLastRow; i++) {
    const serial = Number(existingData[i][0]);
    if (Number.isFinite(serial)) previousSerial = Math.max(previousSerial, serial);
  }

  const timestamp = new Date();
  const books = (data.books || []).filter(book => book && book.name && Number(book.qty) > 0);
  const rowCount = books.length > 0 ? books.length : 1;
  const startRow = actualLastRow + 1;
  const values = [];
  const totalFormulas = [];
  const remainingFormulas = [];

  for (let i = 0; i < rowCount; i++) {
    const rowNumber = startRow + i;
    const book = books[i] || { name: "", qty: 0 };
    const cash = i === 0 ? (data.cashAmount || 0) : "";
    const online = i === 0 ? (data.onlineAmount || 0) : "";

    values.push([
      previousSerial + 1,
      timestamp,
      data.email,
      data.address,
      data.name,
      data.mobile,
      data.remarks,
      book.name,
      book.qty,
      "",
      cash,
      false,
      online,
      false,
      ""
    ]);

    totalFormulas.push([`=IFERROR(VLOOKUP(H${rowNumber}, 'Purchase History'!$D$3:$E, 2, FALSE) * I${rowNumber}, 0)`]);
    remainingFormulas.push(i === 0
      ? [`=SUM(J${startRow}:J${startRow + rowCount - 1}) - (IF(L${startRow}, K${startRow}, 0) + IF(N${startRow}, M${startRow}, 0))`]
      : [""]);
  }

  const newBlock = sheet.getRange(startRow, 1, rowCount, 15);
  newBlock.setValues(values);
  sheet.getRange(startRow, 10, rowCount, 1).setFormulas(totalFormulas);
  sheet.getRange(startRow, 15, rowCount, 1).setFormulas(remainingFormulas);
  newBlock.setHorizontalAlignment("center").setVerticalAlignment("middle");
  newBlock.setNumberFormats(Array.from({ length: rowCount }, () => [
    "@", "dd/MM/yyyy", "@", "@", "@", "@", "@", "@", "#,##0", "#,##0.00",
    "#,##0.00", "General", "#,##0.00", "General", "#,##0.00"
  ]));

  const checkboxRule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  sheet.getRange(startRow, 12, rowCount, 1).setDataValidation(checkboxRule);
  sheet.getRange(startRow, 14, rowCount, 1).setDataValidation(checkboxRule);
  sheet.getRange(startRow, 12, rowCount, 1).setValues(Array.from({ length: rowCount }, () => [false]));
  sheet.getRange(startRow, 14, rowCount, 1).setValues(Array.from({ length: rowCount }, () => [false]));

  const email = String(data.email || "");
  let hash = 0;
  for (let i = 0; i < email.length; i++) hash = email.charCodeAt(i) + ((hash << 5) - hash);
  const color = ["#E3F2FD", "#E8F5E9", "#FFF3E0", "#F3E5F5", "#E0F7FA", "#FCE4EC"][Math.abs(hash) % 6];
  newBlock.setBackground(color);

  if (rowCount > 1) {
    [1, 2, 3, 4, 5, 6, 7, 11, 12, 13, 14, 15].forEach(column => {
      sheet.getRange(startRow, column, rowCount, 1).mergeVertically();
    });
  }

  ensureRemainingConditionalFormatting(sheet);
  return "OK";
}

function ensureRemainingConditionalFormatting(sheet) {
  const rules = sheet.getConditionalFormatRules();
  const hasRemainingRules = rules.some(rule => rule.getRanges().some(range => range.getColumn() === 15));
  if (hasRemainingRules) return;

  rules.push(
    SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0).setBackground("#c6efce").setFontColor("#006100").setRanges([sheet.getRange("O3:O")]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setBackground("#ffc7ce").setFontColor("#9c0006").setRanges([sheet.getRange("O3:O")]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberEqualTo(0).setBackground("#ffffff").setFontColor("#000000").setRanges([sheet.getRange("O3:O")]).build()
  );
  sheet.setConditionalFormatRules(rules);
}

/* legacy submission implementation removed */
/*
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("Responses");
  
  if (!sheet) { sheet = ss.insertSheet("Responses"); }

  // 1. Setup Headers (Runs only once)
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["S.No.", "Timestamp", "DEVOTEE", "Address", "Name", "Mobile", "Remarks", "Book", "Quantity", "TOTAL AMOUNT", "LAXMI RECEIVED", "", "", "", "REMAINING"]);
    
    sheet.getRange("K1:N1").merge();
    sheet.getRange("K1").setValue("LAXMI RECEIVED").setHorizontalAlignment("center").setFontWeight("bold").setBackground("#d9ead3");
    
    sheet.getRange("A1:A2").merge(); 
    sheet.getRange("B1:B2").merge(); 
    sheet.getRange("C1:C2").merge(); 
    sheet.getRange("D1:D2").merge(); 
    sheet.getRange("E1:E2").merge(); 
    sheet.getRange("F1:F2").merge(); 
    sheet.getRange("G1:G2").merge(); 
    sheet.getRange("H1:H2").merge(); 
    sheet.getRange("I1:I2").merge(); 
    sheet.getRange("J1:J2").merge();
    sheet.getRange("O1:O2").merge();
    
    sheet.getRange("K2").setValue("CASH").setFontWeight("bold").setHorizontalAlignment("center").setBackground("#d9ead3");
    sheet.getRange("L2").setValue("PAID?").setFontWeight("bold").setHorizontalAlignment("center").setBackground("#d9ead3");
    sheet.getRange("M2").setValue("ONLINE").setFontWeight("bold").setHorizontalAlignment("center").setBackground("#d9ead3");
    sheet.getRange("N2").setValue("PAID?").setFontWeight("bold").setHorizontalAlignment("center").setBackground("#d9ead3");
    
    sheet.getRange("A1:J2").setBackground("#f3f3f3").setFontWeight("bold");
    sheet.getRange("O1:O2").setBackground("#f3f3f3").setFontWeight("bold").setHorizontalAlignment("center");
    sheet.getRange("A1:O2").setHorizontalAlignment("center").setVerticalAlignment("middle");
    sheet.setFrozenRows(2); 
    
    sheet.setColumnWidth(1, 60);
    sheet.setColumnWidth(2, 100);
    sheet.setColumnWidth(3, 220);
    sheet.setColumnWidth(4, 200);
    sheet.setColumnWidth(5, 150);
    sheet.setColumnWidth(6, 150);
    sheet.setColumnWidth(7, 180);
    sheet.setColumnWidth(8, 100);
    sheet.setColumnWidth(9, 80);
    sheet.setColumnWidth(10, 100);
    sheet.setColumnWidth(11, 90);
    sheet.setColumnWidth(12, 60);
    sheet.setColumnWidth(13, 90);
    sheet.setColumnWidth(14, 60);
    sheet.setColumnWidth(15, 100);
  }

  const timestamp = new Date();
  const books = (data.books || []).filter(b => b && b.name && Number(b.qty) > 0);
  const numRows = books.length > 0 ? books.length : 1;

  const mainData = sheet.getRange("A:O").getValues();
  let actualLastRow = 1; 
  for (let i = mainData.length - 1; i >= 0; i--) {
    if (mainData[i].some(cell => cell !== "" && cell !== null)) {
      actualLastRow = i + 1; 
      break;
    }
  }

  // Save checkbox state before unmerging. Values in the lower rows of a merged
  // block are blank, so carry the shared B:G identity forward while reading.
  const checkboxMemory = {};

  if (actualLastRow > 2) {
    const numRowsOld = actualLastRow - 2;
    const oldData = sheet.getRange(3, 1, numRowsOld, 15).getValues();
    const previousIdentity = ["", "", "", "", "", ""];

    oldData.forEach(row => {
      for (let i = 1; i <= 6; i++) {
        if (normalizeCellValue(row[i]) !== "") previousIdentity[i - 1] = row[i];
        else row[i] = previousIdentity[i - 1];
      }

      const key = submissionKey(row);
      if (key && !Object.prototype.hasOwnProperty.call(checkboxMemory, key)) {
        checkboxMemory[key] = {
          cashChecked: row[11] === true,
          onlineChecked: row[13] === true
        };
      }
    });

    // Use the physical last row only for removing stale oversized merges.
    // It must not be used to decide how many data rows exist.
    const physicalLastRow = sheet.getLastRow();
    if (physicalLastRow > 2) {
      sheet.getRange(3, 1, physicalLastRow - 2, 15).breakApart();
    }
    // Restore shared identity values into every row after unmerging.
    sheet.getRange(3, 2, numRowsOld, 6).setValues(oldData.map(row => row.slice(1, 7)));
  }

  const startRow = actualLastRow + 1;
  let prevSNo = 0;
  for (let i = 2; i < actualLastRow; i++) {
    const serial = Number(mainData[i][0]);
    if (Number.isFinite(serial)) prevSNo = Math.max(prevSNo, serial);
  }

  const values = [];
  const totalFormulas = [];
  const remainingFormulas = [];

  for (let i = 0; i < numRows; i++) {
    const currentRow = startRow + i;
    const b = books.length > 0 ? books[i] : { name: "", qty: 0 };
    
    // Values go on the FIRST row of the block
    const cash = (i === 0) ? (data.cashAmount || 0) : "";
    const online = (i === 0) ? (data.onlineAmount || 0) : "";

    values.push([
      prevSNo + 1,
      timestamp,
      data.email,
      data.address,
      data.name,
      data.mobile,
      data.remarks,
      b.name,
      b.qty,
      "", // Total
      cash,
      false, // Cash Paid
      online,
      false, // Online Paid
      ""  // Remaining
    ]);

    totalFormulas.push([`=IFERROR(VLOOKUP(H${currentRow}, 'Purchase History'!$D$3:$E, 2, FALSE) * I${currentRow}, 0)`]);
    
    if (i === 0) {
      const endRow = startRow + numRows - 1;
      remainingFormulas.push([`=SUM(J${startRow}:J${endRow}) - (IF(L${startRow}, K${startRow}, 0) + IF(N${startRow}, M${startRow}, 0))`]);
    } else {
      remainingFormulas.push([``]);
    }
  }

  sheet.getRange(startRow, 1, numRows, 15).setValues(values);
  sheet.getRange(startRow, 10, numRows, 1).setFormulas(totalFormulas);
  sheet.getRange(startRow, 15, numRows, 1).setFormulas(remainingFormulas);

  const fullBlock = sheet.getRange(startRow, 1, numRows, 15);
  fullBlock.setHorizontalAlignment("center").setVerticalAlignment("middle");
  
    const formats = [];
  for (let i = 0; i < numRows; i++) {
    formats.push(["@", "dd/MM/yyyy", "@", "@", "@", "@", "@", "@", "#,##0", "#,##0.00", "#,##0.00", "General", "#,##0.00", "General", "#,##0.00"]);
  }
  fullBlock.setNumberFormats(formats);

  saveContact(data);

  // ===== SORT =====
  const lastRow = startRow + numRows - 1;
  if (lastRow > 2) {
    const timestampRange = sheet.getRange(3, 2, lastRow - 2, 1);
    timestampRange.setValues(timestampRange.getValues().map(row => [normalizeSheetDate(row[0])]));

    sheet.getRange(3, 1, lastRow - 2, 15).sort([
      { column: 2, ascending: true },  
      { column: 3, ascending: true },
      { column: 4, ascending: true },
      { column: 5, ascending: true },
      { column: 6, ascending: true },
      { column: 7, ascending: true }
    ]);
  }

  // ===== RESTORE CHECKBOXES & RE-MERGE =====
  const finalLastRow = startRow + numRows - 1;
  if (finalLastRow > 2) {
    const numRowsFinal = finalLastRow - 2;
    const finalData = sheet.getRange(3, 1, numRowsFinal, 15).getValues();
    
    const groups = getSubmissionGroups(finalData);

    // S.No. counts submissions, not books. Normalize all rows so every
    // submission gets one sequential number before merging the S.No. cells.
    groups.forEach((group, index) => {
      const blockSize = group.end - group.start + 1;
      sheet.getRange(group.start + 3, 1, blockSize, 1)
        .setValues(Array.from({ length: blockSize }, () => [index + 1]));
    });

    // Apply checkbox validation without relying on the current cell contents.
    // This keeps Boolean false as an unchecked checkbox rather than plain text.
    const checkboxRule = SpreadsheetApp.newDataValidation()
      .requireCheckbox()
      .build();
    sheet.getRange(3, 12, numRowsFinal, 1).setDataValidation(checkboxRule);
    sheet.getRange(3, 14, numRowsFinal, 1).setDataValidation(checkboxRule);

    groups.forEach(group => {
      const sheetStart = group.start + 3;
      const blockSize = group.end - group.start + 1;
      const savedState = checkboxMemory[submissionKey(finalData[group.start])] || {
        cashChecked: false,
        onlineChecked: false
      };

      sheet.getRange(sheetStart, 12).setValue(savedState.cashChecked);
      sheet.getRange(sheetStart, 14).setValue(savedState.onlineChecked);

      if (blockSize > 1) {
        sheet.getRange(sheetStart + 1, 12, blockSize - 1, 1).setValue(false);
        sheet.getRange(sheetStart + 1, 14, blockSize - 1, 1).setValue(false);
      }
    });

    // 2. Color
    const colors = [
      "#E3F2FD", "#E8F5E9", "#FFF3E0", "#F3E5F5", "#E0F7FA", "#FCE4EC", "#F9FBE7",
      "#E1F5FE", "#F1F8E9", "#FFFDE7", "#FBE9E7", "#EDE7F6", "#E0F2F1", "#FCE4EC"
    ];
    const backgrounds = finalData.map(row => {
      let hash = 0;
      const emailStr = String(row[2] || "");
      for (let i = 0; i < emailStr.length; i++) {
        hash = emailStr.charCodeAt(i) + ((hash << 5) - hash);
      }
      const color = colors[Math.abs(hash) % colors.length];
      return new Array(15).fill(color);
    });
    sheet.getRange(3, 1, numRowsFinal, 15).setBackgrounds(backgrounds);

    // 3. Merge shared submission fields and payment fields. Book, quantity,
    // and total remain separate for each selected book.
    groups.forEach(group => {
      const sheetStart = group.start + 3;
      const blockSize = group.end - group.start + 1;
      if (blockSize > 1) {
        [1, 2, 3, 4, 5, 6, 7, 11, 12, 13, 14, 15].forEach(column => {
          sheet.getRange(sheetStart, column, blockSize, 1).mergeVertically();
        });
      }
    });

    // 4. Fix widths
    sheet.setColumnWidth(1, 60);
    sheet.setColumnWidth(2, 100);
    sheet.setColumnWidth(3, 220);
    sheet.setColumnWidth(4, 200);
    sheet.setColumnWidth(5, 150);
    sheet.setColumnWidth(6, 150);
    sheet.setColumnWidth(7, 180);
    sheet.setColumnWidth(8, 100);
    sheet.setColumnWidth(9, 80);
    sheet.setColumnWidth(10, 100);
    sheet.setColumnWidth(11, 90);
    sheet.setColumnWidth(12, 60);
    sheet.setColumnWidth(13, 90);
    sheet.setColumnWidth(14, 60);
    sheet.setColumnWidth(15, 100);
  }

  // Conditional Formatting for Remaining
  const cfRules = sheet.getConditionalFormatRules();
  const newRules = cfRules.filter(rule => {
    const ranges = rule.getRanges();
    return ranges.length === 0 || ranges[0].getColumn() !== 15;
  });
  
  const ruleNegative = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(0).setBackground("#c6efce").setFontColor("#006100").setRanges([sheet.getRange("O3:O")]).build();
  const rulePositive = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberGreaterThan(0).setBackground("#ffc7ce").setFontColor("#9c0006").setRanges([sheet.getRange("O3:O")]).build();
  const ruleZero = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberEqualTo(0).setBackground("#ffffff").setFontColor("#000000").setRanges([sheet.getRange("O3:O")]).build();

  newRules.push(ruleNegative, rulePositive, ruleZero);
  sheet.setConditionalFormatRules(newRules);

  return "OK";
}*/

function saveContact(data) {
  const mobile = String(data.mobile || "").trim();
  if (mobile === "") return;

  const phoneNumbers = mobile.split(",")
    .map(n => n.trim())
    .filter(n => n !== "")
    .map(n => ({ value: n }));
  if (phoneNumbers.length === 0) return;

  const resource = {
    names: [{ givenName: data.name || "Book Distribution Contact", familyName: "vbp" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "ddMMyy") }],
    phoneNumbers: phoneNumbers
  };
  People.People.createContact(resource);
}
