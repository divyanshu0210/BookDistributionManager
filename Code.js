function doGet() {
  return HtmlService.createHtmlOutputFromFile("form").setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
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

function submitToSheet(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("Responses");
  
  if (!sheet) { sheet = ss.insertSheet("Responses"); }

  // 1. Setup Headers (Runs only once)
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["S.No.", "Timestamp", "DEVOTEE", "Address", "Name", "Mobile", "Book", "Quantity", "TOTAL AMOUNT", "LAXMI RECEIVED", "", "", "", "REMAINING"]);
    
    sheet.getRange("J1:M1").merge();
    sheet.getRange("J1").setValue("LAXMI RECEIVED").setHorizontalAlignment("center").setFontWeight("bold").setBackground("#d9ead3");
    
    sheet.getRange("A1:A2").merge(); 
    sheet.getRange("B1:B2").merge(); 
    sheet.getRange("C1:C2").merge(); 
    sheet.getRange("D1:D2").merge(); 
    sheet.getRange("E1:E2").merge(); 
    sheet.getRange("F1:F2").merge(); 
    sheet.getRange("G1:G2").merge(); 
    sheet.getRange("H1:H2").merge(); 
    sheet.getRange("I1:I2").merge(); 
    sheet.getRange("N1:N2").merge(); 
    
    sheet.getRange("J2").setValue("CASH").setFontWeight("bold").setHorizontalAlignment("center").setBackground("#d9ead3");
    sheet.getRange("K2").setValue("PAID?").setFontWeight("bold").setHorizontalAlignment("center").setBackground("#d9ead3");
    sheet.getRange("L2").setValue("ONLINE").setFontWeight("bold").setHorizontalAlignment("center").setBackground("#d9ead3");
    sheet.getRange("M2").setValue("PAID?").setFontWeight("bold").setHorizontalAlignment("center").setBackground("#d9ead3");
    
    sheet.getRange("A1:I2").setBackground("#f3f3f3").setFontWeight("bold");
    sheet.getRange("N1:N2").setBackground("#f3f3f3").setFontWeight("bold").setHorizontalAlignment("center");
    sheet.getRange("A1:N2").setHorizontalAlignment("center").setVerticalAlignment("middle");
    sheet.setFrozenRows(2); 
    
    sheet.setColumnWidth(1, 60);
    sheet.setColumnWidth(2, 100);
    sheet.setColumnWidth(3, 220);
    sheet.setColumnWidth(4, 200);
    sheet.setColumnWidth(5, 150);
    sheet.setColumnWidth(6, 150);
    sheet.setColumnWidth(7, 100);
    sheet.setColumnWidth(8, 80);
    sheet.setColumnWidth(9, 100);
    sheet.setColumnWidth(10, 90);
    sheet.setColumnWidth(11, 60);
    sheet.setColumnWidth(12, 90);
    sheet.setColumnWidth(13, 60);
    sheet.setColumnWidth(14, 100);
  }

  const timestamp = new Date();
  const books = (data.books || []).filter(b => b && b.name && Number(b.qty) > 0);
  const numRows = books.length > 0 ? books.length : 1;

  const mainData = sheet.getRange("A:N").getValues();
  let actualLastRow = 1; 
  for (let i = mainData.length - 1; i >= 0; i--) {
    if (mainData[i].some(cell => cell !== "" && cell !== null)) {
      actualLastRow = i + 1; 
      break;
    }
  }

  // ===== REMEMBER CHECKBOXES CORRECTLY & UNMERGE =====
  const lastRowBeforeWrite = sheet.getLastRow();
  let checkboxMemory = {}; // Use a dictionary for fast lookup
  
  if (lastRowBeforeWrite > 2) {
    const numRowsOld = lastRowBeforeWrite - 2;
    
    // We use getFormulas() to see exactly which cells are actually merged
    const formulaRange = sheet.getRange(3, 11, numRowsOld, 3).getFormulas();
    const valueRange = sheet.getRange(3, 11, numRowsOld, 3).getValues();
    
    for (let i = 0; i < numRowsOld; i++) {
      const tsStr = new Date(mainData[i][1]).getTime().toString();
      const email = String(mainData[i][2]);
      const key = tsStr + "|" + email;
      
      // If the cell is NOT part of a merge (it has its own formula/value), we remember it
      if (formulaRange[i][0] !== "" || !checkboxMemory[key]) {
         checkboxMemory[key] = { 
           cashChecked: valueRange[i][0] === true, 
           onlineChecked: valueRange[i][2] === true 
         };
      }
    }
    
    sheet.getRange(3, 1, numRowsOld, 14).breakApart();
  }

  const startRow = actualLastRow + 1;
  const prevSNo = actualLastRow > 2 ? Number(sheet.getRange(actualLastRow, 1).getValue()) || 0 : 0;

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
      prevSNo + 1 + i,
      timestamp,
      data.email,
      data.address,
      data.name,
      data.mobile,
      b.name,
      b.qty,
      "", // Total
      cash,
      false, // Cash Paid
      online,
      false, // Online Paid
      ""  // Remaining
    ]);

    totalFormulas.push([`=IFERROR(VLOOKUP(G${currentRow}, 'Purchase History'!$D$3:$E, 2, FALSE) * H${currentRow}, 0)`]);
    
    if (i === 0) {
      const endRow = startRow + numRows - 1;
      remainingFormulas.push([`=SUM(I${startRow}:I${endRow}) - (IF(K${startRow}, J${startRow}, 0) + IF(M${startRow}, L${startRow}, 0))`]);
    } else {
      remainingFormulas.push([``]);
    }
  }

  sheet.getRange(startRow, 1, numRows, 14).setValues(values);
  sheet.getRange(startRow, 9, numRows, 1).setFormulas(totalFormulas);
  sheet.getRange(startRow, 14, numRows, 1).setFormulas(remainingFormulas);

  const fullBlock = sheet.getRange(startRow, 1, numRows, 14);
  fullBlock.setHorizontalAlignment("center").setVerticalAlignment("middle");
  
  const formats = [];
  for (let i = 0; i < numRows; i++) {
    formats.push(["@", "dd/MM/yyyy", "@", "@", "@", "@", "@", "#,##0", "#,##0.00", "#,##0.00", "@", "#,##0.00", "@", "#,##0.00"]);
  }
  fullBlock.setNumberFormats(formats);

  saveContact(data);

  // ===== SORT =====
  const lastRow = sheet.getLastRow();
  if (lastRow > 2) {
    sheet.getRange(3, 1, lastRow - 2, 14).sort([
      { column: 2, ascending: true },  
      { column: 3, ascending: true }   
    ]);
  }

  // ===== RESTORE CHECKBOXES & RE-MERGE =====
  const finalLastRow = sheet.getLastRow();
  if (finalLastRow > 2) {
    const numRowsFinal = finalLastRow - 2;
    const finalData = sheet.getRange(3, 1, numRowsFinal, 14).getValues();
    
    // 1. Restore Checkbox Values (Only on the top row of each block)
    let startBlock = 3;
    for (let i = 0; i < numRowsFinal; i++) {
      const isLastRow = (i === numRowsFinal - 1);
      
      const currentTimestamp = new Date(finalData[i][1]).getTime();
      const nextTimestamp = isLastRow ? null : new Date(finalData[i+1][1]).getTime();
      const currentEmail = finalData[i][2];
      const nextEmail = isLastRow ? null : finalData[i+1][2];
      
      const nextRowDiff = !isLastRow && (currentTimestamp !== nextTimestamp || currentEmail !== nextEmail);
      
      if (isLastRow || nextRowDiff) {
        const endBlock = i + 3; 
        const blockSize = endBlock - startBlock + 1;
        
        // Lookup the saved state for this specific block
        const blockKey = currentTimestamp.toString() + "|" + currentEmail;
        const savedState = checkboxMemory[blockKey] || { cashChecked: false, onlineChecked: false };
        
        // Write the boolean values ONLY to the top row
        sheet.getRange(startBlock, 11).setValue(savedState.cashChecked);
        sheet.getRange(startBlock, 13).setValue(savedState.onlineChecked);
        
        // If it's a multi-row block, make sure the rows below are cleared of any "TRUE" text
        if (blockSize > 1) {
          sheet.getRange(startBlock + 1, 11, blockSize - 1, 1).clearContent();
          sheet.getRange(startBlock + 1, 13, blockSize - 1, 1).clearContent();
        }
        
        startBlock = endBlock + 1;
      }
    }
    
    // Turn the column into actual checkboxes
    sheet.getRange(3, 11, numRowsFinal, 1).insertCheckboxes();
    sheet.getRange(3, 13, numRowsFinal, 1).insertCheckboxes();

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
      return new Array(14).fill(color);
    });
    sheet.getRange(3, 1, numRowsFinal, 14).setBackgrounds(backgrounds);

    // 3. Re-merge groupings
    startBlock = 3;
    for (let i = 0; i < numRowsFinal; i++) {
      const isLastRow = (i === numRowsFinal - 1);
      
      const currentTimestamp = new Date(finalData[i][1]).getTime();
      const nextTimestamp = isLastRow ? null : new Date(finalData[i+1][1]).getTime();
      const currentEmail = finalData[i][2];
      const nextEmail = isLastRow ? null : finalData[i+1][2];
      
      const nextRowDiff = !isLastRow && (currentTimestamp !== nextTimestamp || currentEmail !== nextEmail);
      
      if (isLastRow || nextRowDiff) {
        const endBlock = i + 3; 
        const blockSize = endBlock - startBlock + 1;
        
        if (blockSize > 1) {
          sheet.getRange(startBlock, 10, blockSize, 1).mergeVertically(); // Cash Amount
          sheet.getRange(startBlock, 11, blockSize, 1).mergeVertically(); // Cash Checkbox
          sheet.getRange(startBlock, 12, blockSize, 1).mergeVertically(); // Online Amount
          sheet.getRange(startBlock, 13, blockSize, 1).mergeVertically(); // Online Checkbox
          sheet.getRange(startBlock, 14, blockSize, 1).mergeVertically(); // Remaining
        }
        
        startBlock = endBlock + 1;
      }
    }

    // 4. Fix widths
    sheet.setColumnWidth(1, 60);
    sheet.setColumnWidth(2, 100);
    sheet.setColumnWidth(3, 220);
    sheet.setColumnWidth(4, 200);
    sheet.setColumnWidth(5, 150);
    sheet.setColumnWidth(6, 150);
    sheet.setColumnWidth(7, 100);
    sheet.setColumnWidth(8, 80);
    sheet.setColumnWidth(9, 100);
    sheet.setColumnWidth(10, 90);
    sheet.setColumnWidth(11, 60);
    sheet.setColumnWidth(12, 90);
    sheet.setColumnWidth(13, 60);
    sheet.setColumnWidth(14, 100);
  }

  // Conditional Formatting for Remaining
  const cfRules = sheet.getConditionalFormatRules();
  const newRules = cfRules.filter(rule => {
    const ranges = rule.getRanges();
    return ranges.length === 0 || ranges[0].getColumn() !== 14; 
  });
  
  const ruleNegative = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(0).setBackground("#c6efce").setFontColor("#006100").setRanges([sheet.getRange("N3:N")]).build();
  const rulePositive = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberGreaterThan(0).setBackground("#ffc7ce").setFontColor("#9c0006").setRanges([sheet.getRange("N3:N")]).build();
  const ruleZero = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberEqualTo(0).setBackground("#ffffff").setFontColor("#000000").setRanges([sheet.getRange("N3:N")]).build();

  newRules.push(ruleNegative, rulePositive, ruleZero);
  sheet.setConditionalFormatRules(newRules);

  return "OK";
}

function saveContact(data) {
  const phoneNumbers = data.mobile.split(",").map(n => n.trim()).filter(n => n !== "").map(n => ({ value: n }));
  const resource = {
    names: [{ givenName: data.name, familyName: "vbp" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "ddMMyy") }],
    phoneNumbers: phoneNumbers
  };
  People.People.createContact(resource);
}