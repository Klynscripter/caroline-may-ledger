const MACAR = {
  categories: [
    "Hats",
    "Dresses",
    "Blouses",
    "Jeans",
    "Mummy jeans",
    "Children's clothing",
    "Children's dresses",
    "Skirts",
    "Other"
  ],
  types: ["Sale", "Purchase", "Expense", "Transaction fee", "Capital contribution"],
  inventoryHeaders: [
    "SKU", "Item", "Category", "Size", "Colour", "Opening Qty",
    "Selling Price (KSh)", "Purchased Qty", "Sold Qty", "Qty Available", "Status"
  ],
  ledgerHeaders: [
    "Date", "Type", "SKU", "Description", "Supplier", "Clothing Category",
    "Quantity", "Amount (KSh)", "Cost of Goods Sold (KSh)", "Partner",
    "Payment Method", "Reference", "Notes", "Recorded By"
  ]
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("MaCar Outfits")
    .addItem("Set / change ledger password", "setLedgerPassword_")
    .addItem("Set up / refresh workbook", "setupMaCarOutfits_")
    .addToUi();
}

function setupMaCarOutfits_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("Open this script from the MaCar Outfits Google Sheet.");

  const inventory = getOrCreateSheet_(ss, "Inventory", MACAR.inventoryHeaders);
  const ledger = getOrCreateSheet_(ss, "Ledger", MACAR.ledgerHeaders);
  const dashboard = getOrCreateSheet_(ss, "Private Dashboard", ["MaCar Outfits · Partner finances"]);
  const notes = getOrCreateSheet_(ss, "Photo Notes", ["Figures transcribed from the notebook photos"]);
  const guide = getOrCreateSheet_(ss, "Read Me", ["Welcome to MaCar Outfits"]);

  setupInventory_(inventory);
  setupLedger_(ledger);
  setupDashboard_(dashboard);
  setupPhotoNotes_(notes);
  setupGuide_(guide, ss.getUrl());
  styleSheets_([inventory, ledger, dashboard, notes, guide]);

  const sample = ss.getSheetByName("Sheet1");
  if (sample && sample.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sample);
  ss.setActiveSheet(dashboard);
  SpreadsheetApp.getUi().alert(
    "Workbook ready. Share the spreadsheet privately with Caroline and May. Publish only Inventory for the public website."
  );
}

function setLedgerPassword_() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(
    "Set a private ledger password",
    "Choose a unique password with at least 14 characters. It is saved in this spreadsheet's private Apps Script settings, not in the website or source code.",
    ui.ButtonSet.OK_CANCEL
  );
  if (response.getSelectedButton() !== ui.Button.OK) return;
  const password = response.getResponseText();
  if (password.length < 14) {
    ui.alert("Use a unique password with at least 14 characters. Nothing was saved.");
    return;
  }
  PropertiesService.getScriptProperties().setProperty("MACAR_LEDGER_PASSWORD_SHA256", sha256_(password));
  ui.alert("Ledger password saved privately. Share it only with Caroline and May.");
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile("Ledger")
    .setTitle("MaCar Outfits · Partner ledger")
    .addMetaTag("viewport", "width=device-width, initial-scale=1")
    .addMetaTag("robots", "noindex,nofollow");
}

function loginLedger(password) {
  const savedHash = PropertiesService.getScriptProperties().getProperty("MACAR_LEDGER_PASSWORD_SHA256");
  if (!savedHash) throw new Error("The ledger password has not been set. Run MaCar Outfits → Set / change ledger password in the spreadsheet.");
  if (typeof password !== "string" || !constantTimeEqual_(sha256_(password), savedHash)) {
    throw new Error("That password did not match. Please try again.");
  }
  const token = Utilities.getUuid() + Utilities.getUuid();
  const tokenHash = sha256_(token);
  CacheService.getScriptCache().put("ledger-session-" + tokenHash, "ok", 21600);
  return { token: token, expiresIn: 21600 };
}

function getLedgerData(token) {
  requireSession_(token);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ledger = ss.getSheetByName("Ledger");
  const inventory = ss.getSheetByName("Inventory");
  if (!ledger || !inventory) throw new Error("Workbook tabs are missing. Run setupMaCarOutfits first.");
  const rows = ledger.getLastRow() < 2 ? [] : ledger.getRange(2, 1, ledger.getLastRow() - 1, MACAR.ledgerHeaders.length).getValues();
  const entries = rows.filter(row => row[0] || row[3]).map(row => ({
    date: row[0] instanceof Date ? Utilities.formatDate(row[0], ss.getSpreadsheetTimeZone(), "yyyy-MM-dd") : String(row[0] || ""),
    type: String(row[1] || ""),
    sku: String(row[2] || ""),
    description: String(row[3] || ""),
    supplier: String(row[4] || ""),
    category: String(row[5] || ""),
    quantity: Number(row[6]) || 0,
    amount: Number(row[7]) || 0,
    cost: Number(row[8]) || 0,
    partner: String(row[9] || ""),
    payment: String(row[10] || ""),
    reference: String(row[11] || ""),
    notes: String(row[12] || ""),
    recordedBy: String(row[13] || "")
  })).reverse();
  const totals = entries.reduce((sum, item) => {
    if (item.type === "Sale") { sum.sales += item.amount; sum.costOfSales += item.cost; }
    if (item.type === "Purchase") sum.purchases += item.amount;
    if (item.type === "Expense" || item.type === "Transaction fee") sum.expenses += item.amount;
    if (item.type === "Capital contribution") sum.contributions += item.amount;
    return sum;
  }, { sales: 0, costOfSales: 0, purchases: 0, expenses: 0, contributions: 0 });
  totals.profit = totals.sales - totals.costOfSales - totals.expenses;
  const products = inventory.getLastRow() < 2 ? [] : inventory.getRange(2, 1, inventory.getLastRow() - 1, MACAR.inventoryHeaders.length).getValues()
    .filter(row => row[0] && row[1])
    .map(row => ({
      sku: String(row[0]), item: String(row[1]), category: String(row[2] || ""),
      size: String(row[3] || ""), colour: String(row[4] || ""),
      openingQty: Number(row[5]) || 0, price: Number(row[6]) || 0,
      purchased: Number(row[7]) || 0, sold: Number(row[8]) || 0,
      available: Number(row[9]) || 0
    }));
  return { entries: entries.slice(0, 100), totals: totals, products: products };
}

function saveLedgerEntry(token, input) {
  requireSession_(token);
  if (!input || !MACAR.types.includes(input.type)) throw new Error("Choose a valid transaction type.");
  const amount = Number(input.amount);
  if (!Number.isFinite(amount) || amount <= 0) throw new Error("Enter an amount greater than zero.");
  const date = new Date(String(input.date || "") + "T12:00:00");
  if (isNaN(date.getTime())) throw new Error("Enter a valid date.");
  const quantity = Number(input.quantity || 0);
  const cost = Number(input.cost || 0);
  if (!Number.isFinite(quantity) || quantity < 0 || !Number.isFinite(cost) || cost < 0) {
    throw new Error("Quantity and cost must be zero or a positive number.");
  }
  const description = String(input.description || "").trim();
  if (!description) throw new Error("Enter a transaction description.");
  if ((input.type === "Sale" || input.type === "Purchase") && (!input.sku || !input.category)) {
    throw new Error("Select a clothing category and enter an item SKU for each sale or purchase.");
  }
  if (input.category && !MACAR.categories.includes(input.category)) throw new Error("Choose a clothing category from the list.");
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Ledger");
  if (!sheet) throw new Error("Ledger sheet is missing. Run setupMaCarOutfits first.");
  if (input.type === "Sale" || input.type === "Purchase") {
    if (!Number.isInteger(quantity) || quantity < 1) throw new Error("Enter a whole-number quantity greater than zero for a sale or purchase.");
    const inventory = ss.getSheetByName("Inventory");
    const count = inventory ? inventory.getLastRow() - 1 : 0;
    const stockRows = count > 0 ? inventory.getRange(2, 1, count, 11).getValues() : [];
    const stock = stockRows.find(row => String(row[0]).toLowerCase() === String(input.sku).trim().toLowerCase());
    if (!stock) throw new Error("Add this SKU to Inventory before recording its sale or purchase.");
    if (String(stock[2]) !== input.category) throw new Error("The clothing category does not match this SKU in Inventory.");
    if (input.type === "Sale" && quantity > Number(stock[9] || 0)) throw new Error("The sale quantity is greater than the available stock.");
  }
  sheet.appendRow([
    date, input.type, String(input.sku || "").trim(), String(input.description || "").trim(),
    String(input.supplier || "").trim(), String(input.category || ""),
    quantity, amount, cost, String(input.partner || ""), String(input.payment || ""),
    String(input.reference || "").trim(), String(input.notes || "").trim(),
    String(input.recordedBy || "")
  ]);
  return getLedgerData(token);
}

function saveInventoryItem(token, input) {
  requireSession_(token);
  if (!input) throw new Error("Enter item details.");
  const sku = String(input.sku || "").trim();
  const name = String(input.item || "").trim();
  const category = String(input.category || "");
  const openingQty = Number(input.openingQty || 0);
  const price = Number(input.price || 0);
  if (!sku || !name || !MACAR.categories.includes(category)) throw new Error("Enter an item, a unique SKU, and a clothing category.");
  if (!Number.isInteger(openingQty) || openingQty < 0 || !Number.isFinite(price) || price < 0) throw new Error("Opening quantity and selling price must be zero or more.");
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Inventory");
  if (!sheet) throw new Error("Inventory sheet is missing. Run setupMaCarOutfits first.");
  const last = sheet.getLastRow();
  if (last > 1) {
    const skus = sheet.getRange(2, 1, last - 1, 1).getDisplayValues().flat();
    const existing = skus.findIndex(value => value.toLowerCase() === sku.toLowerCase());
    if (existing >= 0) throw new Error("That SKU already exists. Edit its row in the Inventory sheet instead.");
  }
  const row = Math.max(last + 1, 2);
  sheet.getRange(row, 1, 1, 7).setValues([[
    sku, name, category, String(input.size || ""), String(input.colour || ""), openingQty, price
  ]]);
  sheet.getRange(row, 8, 1, 4).setFormulas([[
    `=SUMIFS(Ledger!$G:$G,Ledger!$C:$C,A${row},Ledger!$B:$B,"Purchase")`,
    `=SUMIFS(Ledger!$G:$G,Ledger!$C:$C,A${row},Ledger!$B:$B,"Sale")`,
    `=F${row}+H${row}-I${row}`,
    `=IF(J${row}>0,"Available","Sold out")`
  ]]);
  return getLedgerData(token);
}

function setupInventory_(sheet) {
  const formulaRows = [];
  for (let row = 2; row <= 501; row++) {
    formulaRows.push([
      `=IF(A${row}="","",SUMIFS(Ledger!$G:$G,Ledger!$C:$C,A${row},Ledger!$B:$B,"Purchase"))`,
      `=IF(A${row}="","",SUMIFS(Ledger!$G:$G,Ledger!$C:$C,A${row},Ledger!$B:$B,"Sale"))`,
      `=IF(A${row}="","",F${row}+H${row}-I${row})`,
      `=IF(A${row}="","",IF(J${row}>0,"Available","Sold out"))`
    ]);
  }
  sheet.getRange(2, 8, formulaRows.length, 4).setFormulas(formulaRows);
  sheet.getRange(2, 3, 500, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(MACAR.categories, true).setAllowInvalid(false).build()
  );
  sheet.getRange(2, 6, 500, 1).setNumberFormat("0");
  sheet.getRange(2, 7, 500, 1).setNumberFormat('"KSh" #,##0');
  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, MACAR.inventoryHeaders.length, 140);
  sheet.setColumnWidth(2, 210);
}

function setupLedger_(sheet) {
  sheet.getRange(2, 2, 1000, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(MACAR.types, true).setAllowInvalid(false).build()
  );
  sheet.getRange(2, 6, 1000, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(MACAR.categories, true).setAllowInvalid(false).build()
  );
  sheet.getRange(2, 1, 1000, 1).setNumberFormat("dd mmm yyyy");
  sheet.getRange(2, 7, 1000, 1).setNumberFormat("0");
  sheet.getRange(2, 8, 1000, 2).setNumberFormat('"KSh" #,##0');
  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, MACAR.ledgerHeaders.length, 140);
  sheet.setColumnWidth(4, 220);
  sheet.setColumnWidth(13, 260);
}

function setupDashboard_(sheet) {
  const rows = [
    ["Metric", "Amount (KSh)", "How to read this"],
    ["Sales entered", '=SUMIF(Ledger!B:B,"Sale",Ledger!H:H)', "Only sales entered in the Ledger."],
    ["Cost of sold items", '=SUMIF(Ledger!B:B,"Sale",Ledger!I:I)', "Enter cost of goods sold for each sale."],
    ["Gross profit from entered sales", "=B4-B5", "Sales less cost of goods sold."],
    ["Stock purchases entered", '=SUMIF(Ledger!B:B,"Purchase",Ledger!H:H)', "Purchases are cash outflows, not automatically a profit expense."],
    ["Operating expenses & fees entered", '=SUMIF(Ledger!B:B,"Expense",Ledger!H:H)+SUMIF(Ledger!B:B,"Transaction fee",Ledger!H:H)', "Expenses and transfer fees entered in the Ledger."],
    ["Net profit from entered sales", "=B6-B8", "Reflects only verified entries in the Ledger."],
    ["Partner contributions entered", '=SUMIF(Ledger!B:B,"Capital contribution",Ledger!H:H)', "Only contributions entered in the Ledger."],
    ["Opening capital noted · verify separately", 200000, "A handwritten note says May gave KSh 200,000; a separate KSh 4,200 is also mentioned. Neither is included in calculated totals."],
    ["Physical tally noted · breakdown unclear", 238135, "Notebook total says KSh 238,135; photos do not clearly reconcile what this amount represents."],
    ["Transaction-cost total noted · verify", 1160, "Handwritten total; individual charges need checking before entry as expenses."]
  ];
  sheet.getRange(3, 1, rows.length, 3).setValues(rows);
  sheet.getRange("A1:C1").merge().setValue("MaCar Outfits · Private partner finances");
  sheet.getRange("A2:C2").merge().setValue("Private ledger. Share this Google Sheet only with Caroline and May. Photo figures are provisional.");
  sheet.getRange("B4:B13").setNumberFormat('"KSh" #,##0;[Red]-"KSh" #,##0');
  sheet.setFrozenRows(3);
  sheet.setColumnWidth(1, 290);
  sheet.setColumnWidth(2, 160);
  sheet.setColumnWidth(3, 480);
  sheet.getRange("A15:C15").merge().setValue("Use the Ledger for every sale, purchase, expense, transaction fee, and partner contribution. Use Inventory for items, starting quantities and prices.");
  sheet.getRange("A15:C15").setWrap(true);
}

function setupPhotoNotes_(sheet) {
  const rows = [
    ["Figure / note", "Amount (KSh)", "Transcription and caution"],
    ["Money received from May", 200000, "Photo 1 says “Received 200,000 from May”; a separate 4,200 and an unclear at-hand amount are also written. Confirm the true opening capital and date."],
    ["Separate amount mentioned", 4200, "Photo 1 appears to mention KSh 4,200 in an M-Pesa account. Not added to any totals."],
    ["Handwritten physical tally", 238135, "Photo 4 page 5 ends with “Total = 238,135 + (cost 1,160)”. The breakdown is unclear."],
    ["Transaction costs total", 1160, "Photo 4 page 5. Check individual fees and arithmetic before adding them to the Ledger."],
    ["M-Pesa balances written", "129,433; 127,337", "Different balances appear on different pages/dates. They are snapshots, not sales or profit."],
    ["Purchases and transfers", "", "The notes list many transfers, withdrawals and transport costs, but recipients, purpose, and changing balances cannot all be reconciled confidently. Enter verified transactions individually."]
  ];
  sheet.getRange(1, 1, rows.length, 3).setValues(rows);
  sheet.setColumnWidth(1, 235);
  sheet.setColumnWidth(2, 180);
  sheet.setColumnWidth(3, 680);
  sheet.getRange(1, 1, rows.length, 3).setWrap(true);
}

function setupGuide_(sheet, url) {
  const rows = [
    ["Step", "Instructions"],
    ["Share privately", "Use Share to add Caroline and May by email as Editors. Keep the spreadsheet private."],
    ["Set password", "Use the MaCar Outfits menu → Set / change ledger password. Choose a unique password of at least 14 characters and share it with Caroline and May privately."],
    ["Deploy ledger", "Deploy → New deployment → Web app. Execute as you (the sheet owner); set access to Anyone. Copy the web app URL into the website config.js as ledgerUrl."],
    ["Enter records", "Use the private ledger link for sales, stock purchases, expenses, fees and partner contributions. Supplier and clothing category are captured on every transaction."],
    ["Update stock", "In the ledger's Inventory tab add each item, SKU, category, starting quantity and selling price. Purchases and sales update stock automatically."],
    ["Publish public availability", "File → Share → Publish to web. Select only Inventory and CSV. Never publish the whole spreadsheet or Private Dashboard."],
    ["Connect the public catalogue", "Set inventoryCsvUrl in the website config.js to the published Inventory CSV URL. Set ledgerUrl to the Apps Script web app URL."],
    ["Spreadsheet URL", url],
    ["Photo figures", "Notebook figures appear in Photo Notes and the Private Dashboard as unverified references only. They are not included in the calculated profit."]
  ];
  sheet.getRange(1, 1, rows.length, 2).setValues(rows);
  sheet.setColumnWidth(1, 240);
  sheet.setColumnWidth(2, 760);
  sheet.getRange(1, 1, rows.length, 2).setWrap(true);
}

function styleSheets_(sheets) {
  sheets.forEach(sheet => {
    const columns = sheet.getLastColumn();
    const rows = Math.max(sheet.getLastRow(), 1);
    sheet.getRange(1, 1, 1, columns).setBackground("#8d2938").setFontColor("#fffaf2").setFontWeight("bold").setWrap(true);
    sheet.getRange(1, 1, rows, columns).setVerticalAlignment("middle").setFontFamily("Arial");
    sheet.setRowHeight(1, 34);
    if (sheet.getName() === "Private Dashboard") {
      sheet.getRange("A1:C1").setFontSize(18).setBackground("#671e2b");
      sheet.getRange("A2:C2").setBackground("#f0dfdc").setFontColor("#671e2b").setWrap(true);
      sheet.getRange("A3:C3").setBackground("#ead8c5").setFontColor("#332b29");
      sheet.getRange("A15:C15").setBackground("#f7f0e5").setFontColor("#671e2b");
    } else if (rows > 1) {
      sheet.getRange(2, 1, rows - 1, columns).setBackground("#fffcf6");
    }
  });
}

function sha256_(value) {
  return Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    value,
    Utilities.Charset.UTF_8
  ).map(byte => ("0" + ((byte + 256) % 256).toString(16)).slice(-2)).join("");
}

function constantTimeEqual_(left, right) {
  let mismatch = left.length ^ right.length;
  const length = Math.max(left.length, right.length);
  for (let i = 0; i < length; i++) mismatch |= (left.charCodeAt(i) || 0) ^ (right.charCodeAt(i) || 0);
  return mismatch === 0;
}

function requireSession_(token) {
  if (typeof token !== "string" || token.length < 30 ||
      CacheService.getScriptCache().get("ledger-session-" + sha256_(token)) !== "ok") {
    throw new Error("Your ledger session has expired. Enter the password again.");
  }
}

function getOrCreateSheet_(spreadsheet, name, headers) {
  const sheet = spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name);
  if (sheet.getLastRow() === 0) sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  return sheet;
}
