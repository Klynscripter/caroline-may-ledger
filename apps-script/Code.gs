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
  types: ["Sale", "Purchase", "Expense", "Transaction fee", "Capital contribution", "Notebook entry - verify"],
  inventoryHeaders: [
    "SKU", "Item", "Category", "Size", "Colour", "Opening Qty",
    "Selling Price (KSh)", "Purchased Qty", "Sold Qty", "Qty Available", "Status"
  ],
  ledgerHeaders: [
    "Date", "Type", "SKU", "Description", "Supplier", "Clothing Category",
    "Quantity", "Amount (KSh)", "Cost of Goods Sold (KSh)", "Partner",
    "Payment Method", "Reference", "Fee (KSh)", "Notes", "Recorded By", "Entry Status", "Source"
  ]
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("MaCar Outfits")
    .addItem("Set authorized partner accounts", "setPartnerAccounts_")
    .addItem("Set / change ledger password", "setLedgerPassword_")
    .addItem("Set up / refresh workbook", "setupMaCarOutfits_")
    .addToUi();
}

function setupMaCarOutfits_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("Open this script from the MaCar Outfits Google Sheet.");
  PropertiesService.getScriptProperties().setProperty("MACAR_SPREADSHEET_ID", ss.getId());

  const inventory = getOrCreateSheet_(ss, "Inventory", MACAR.inventoryHeaders);
  const ledger = getOrCreateSheet_(ss, "Ledger", MACAR.ledgerHeaders);
  const dashboard = getOrCreateSheet_(ss, "Private Dashboard", ["MaCar Outfits · Partner finances"]);
  const notes = getOrCreateSheet_(ss, "Photo Notes", ["Figures transcribed from the notebook photos"]);
  const guide = getOrCreateSheet_(ss, "Read Me", ["Welcome to MaCar Outfits"]);

  setupInventory_(inventory);
  setupLedger_(ledger);
  seedNotebookEntries_(ledger);
  setupDashboard_(dashboard);
  setupPhotoNotes_(notes);
  setupGuide_(guide);
  styleSheets_([inventory, ledger, dashboard, notes, guide]);

  const sample = ss.getSheetByName("Sheet1");
  if (sample && sample.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sample);
  ss.setActiveSheet(dashboard);
  SpreadsheetApp.getUi().alert(
    "Workbook ready. The notebook figures were loaded as Review entries. Share the Sheet only with the three authorized accounts, then set the allow-list and password before deploying the portal."
  );
}

function setPartnerAccounts_() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(
    "Authorize the three partner accounts",
    "Enter the three Google account email addresses for you, Caroline Atieno and May Maloba, separated by commas. Only these accounts can open the private ledger. The allow-list is stored in private Apps Script properties.",
    ui.ButtonSet.OK_CANCEL
  );
  if (response.getSelectedButton() !== ui.Button.OK) return;
  const emails = response.getResponseText()
    .split(/[,\s;]+/)
    .map(value => value.replace(/^<|>$/g, "").trim().toLowerCase())
    .filter(Boolean);
  const validEmail = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  if (emails.length !== 3) {
    ui.alert(`I found ${emails.length} email addresses. Enter exactly three, separated by commas, semicolons, or spaces. No access settings were changed.`);
    return;
  }
  if (new Set(emails).size !== 3) {
    ui.alert("At least two entries are the same email address. Enter three different accounts. No access settings were changed.");
    return;
  }
  if (emails.some(email => !validEmail.test(email))) {
    ui.alert("At least one entry is not a valid email address. Check the spelling and try again. No access settings were changed.");
    return;
  }
  PropertiesService.getScriptProperties().setProperty("MACAR_ALLOWED_USERS", emails.join(","));
  ui.alert("The private ledger is now restricted to the three authorized Google accounts.");
}

function setLedgerPassword_() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(
    "Set a private ledger password",
    "Enter the agreed private ledger password (at least 10 characters). It is saved in this spreadsheet's private Apps Script settings, not in the website or source code.",
    ui.ButtonSet.OK_CANCEL
  );
  if (response.getSelectedButton() !== ui.Button.OK) return;
  const password = response.getResponseText();
  if (password.length < 10) {
    ui.alert("Use a password with at least 10 characters. Nothing was saved.");
    return;
  }
  PropertiesService.getScriptProperties().setProperty("MACAR_LEDGER_PASSWORD_SHA256", sha256_(password));
  ui.alert("Ledger password saved privately. Share it only with the three authorized partners.");
}

function doGet() {
  if (!isAllowedPartner_()) {
    return HtmlService.createHtmlOutput(
      "<!doctype html><meta name=\"viewport\" content=\"width=device-width,initial-scale=1\"><title>Page unavailable</title><p>This page is unavailable.</p>"
    )
      .setTitle("MaCar Outfits · Access restricted")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return HtmlService.createHtmlOutputFromFile("Ledger")
    .setTitle("MaCar Outfits · Partner ledger")
    .addMetaTag("viewport", "width=device-width, initial-scale=1")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function loginLedger(password) {
  requireAllowedPartner_();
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
  const ss = getWorkbook_();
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
    fee: Number(row[12]) || 0,
    notes: String(row[13] || ""),
    recordedBy: String(row[14] || ""),
    status: String(row[15] || "Review"),
    source: String(row[16] || "")
  })).reverse();
  const totals = entries.reduce((sum, item) => {
    if (item.status !== "Verified") return sum;
    if (item.type === "Sale") { sum.sales += item.amount; sum.costOfSales += item.cost; }
    if (item.type === "Purchase") sum.purchases += item.amount;
    if (item.type === "Expense") sum.expenses += item.amount;
    if (item.type === "Transaction fee") sum.fees += item.amount;
    sum.fees += item.fee;
    if (item.type === "Capital contribution") sum.contributions += item.amount;
    return sum;
  }, { sales: 0, costOfSales: 0, purchases: 0, expenses: 0, fees: 0, contributions: 0 });
  totals.profit = totals.sales - totals.costOfSales - totals.expenses - totals.fees;
  const notebookFigures = getNotebookFigures_(entries);
  const products = inventory.getLastRow() < 2 ? [] : inventory.getRange(2, 1, inventory.getLastRow() - 1, MACAR.inventoryHeaders.length).getValues()
    .filter(row => row[0] && row[1])
    .map(row => ({
      sku: String(row[0]), item: String(row[1]), category: String(row[2] || ""),
      size: String(row[3] || ""), colour: String(row[4] || ""),
      openingQty: Number(row[5]) || 0, price: Number(row[6]) || 0,
      purchased: Number(row[7]) || 0, sold: Number(row[8]) || 0,
      available: Number(row[9]) || 0
    }));
  const categories = Array.from(new Set(MACAR.categories.concat(
    products.map(item => item.category),
    entries.map(item => item.category)
  ).map(value => String(value || "").trim()).filter(Boolean)));
  return { entries: entries.slice(0, 100), totals: totals, products: products, categories: categories, notebookFigures: notebookFigures };
}

function saveLedgerEntry(token, input) {
  requireSession_(token);
  if (!input || !MACAR.types.includes(input.type)) throw new Error("Choose a valid transaction type.");
  const amount = Number(input.amount);
  if (!Number.isFinite(amount) || amount <= 0) throw new Error("Enter an amount greater than zero.");
  const fee = Number(input.fee || 0);
  if (!Number.isFinite(fee) || fee < 0) throw new Error("Enter a zero or positive transaction fee.");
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
  const category = String(input.category || "").trim();
  if (category.length > 60 || /[\r\n]/.test(category)) throw new Error("Enter a category name of 60 characters or fewer.");
  const ss = getWorkbook_();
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
    String(input.supplier || "").trim(), category,
    quantity, amount, cost, String(input.partner || ""), String(input.payment || ""),
    String(input.reference || "").trim(), fee, String(input.notes || "").trim(),
    String(input.recordedBy || ""), "Verified", "Partner interface"
  ]);
  return getLedgerData(token);
}

function saveInventoryItem(token, input) {
  requireSession_(token);
  if (!input) throw new Error("Enter item details.");
  const sku = String(input.sku || "").trim();
  const name = String(input.item || "").trim();
  const category = String(input.category || "").trim();
  const openingQty = Number(input.openingQty || 0);
  const price = Number(input.price || 0);
  if (!sku || !name || !category || category.length > 60 || /[\r\n]/.test(category)) {
    throw new Error("Enter an item, a unique SKU, and a category name of 60 characters or fewer.");
  }
  if (!Number.isInteger(openingQty) || openingQty < 0 || !Number.isFinite(price) || price < 0) throw new Error("Opening quantity and selling price must be zero or more.");
  const sheet = getWorkbook_().getSheetByName("Inventory");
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
    `=SUMIFS(Ledger!$G:$G,Ledger!$C:$C,A${row},Ledger!$B:$B,"Purchase",Ledger!$P:$P,"Verified")`,
    `=SUMIFS(Ledger!$G:$G,Ledger!$C:$C,A${row},Ledger!$B:$B,"Sale",Ledger!$P:$P,"Verified")`,
    `=F${row}+H${row}-I${row}`,
    `=IF(J${row}>0,"Available","Sold out")`
  ]]);
  return getLedgerData(token);
}

function setupInventory_(sheet) {
  const formulaRows = [];
  for (let row = 2; row <= 501; row++) {
    formulaRows.push([
      `=IF(A${row}="","",SUMIFS(Ledger!$G:$G,Ledger!$C:$C,A${row},Ledger!$B:$B,"Purchase",Ledger!$P:$P,"Verified"))`,
      `=IF(A${row}="","",SUMIFS(Ledger!$G:$G,Ledger!$C:$C,A${row},Ledger!$B:$B,"Sale",Ledger!$P:$P,"Verified"))`,
      `=IF(A${row}="","",F${row}+H${row}-I${row})`,
      `=IF(A${row}="","",IF(J${row}>0,"Available","Sold out"))`
    ]);
  }
  sheet.getRange(2, 8, formulaRows.length, 4).setFormulas(formulaRows);
  sheet.getRange(2, 3, 500, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(MACAR.categories, true).setAllowInvalid(true).build()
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
    SpreadsheetApp.newDataValidation().requireValueInList(MACAR.categories, true).setAllowInvalid(true).build()
  );
  sheet.getRange(2, 1, 1000, 1).setNumberFormat("dd mmm yyyy");
  sheet.getRange(2, 7, 1000, 1).setNumberFormat("0");
  sheet.getRange(2, 8, 1000, 2).setNumberFormat('"KSh" #,##0');
  sheet.getRange(2, 13, 1000, 1).setNumberFormat('"KSh" #,##0');
  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, MACAR.ledgerHeaders.length, 140);
  sheet.setColumnWidth(4, 220);
  sheet.setColumnWidth(14, 320);
  sheet.setColumnWidth(17, 200);
}

function seedNotebookEntries_(ledger) {
  const entries = [
    ["", "Opening funds received from May", 200000, 0, "", "Photo 1 says KSh 200,000 received from May. Confirm whether this is capital and when it was received.", "May Maloba", "Photo 1"],
    ["", "M-Pesa amount noted at the start", 4200, 0, "", "A separate KSh 4,200 is mentioned in the opening note; account and relationship to capital need checking.", "", "Photo 1"],
    ["", "Cash at hand noted", 30000, 0, "", "The handwriting appears to say KSh 30,000 at hand; confirm the amount.", "", "Photo 1"],
    ["", "Opening amount arithmetic (summary only)", 204200, 0, "", "Written as KSh 200,000 + KSh 4,200 = KSh 204,200. Summary duplicates the two preceding references; do not add twice.", "", "Photo 1"],
    ["", "Transfer 1 — recipient handwriting unclear", 25200, 108, "M-Pesa balance written: 178,902", "Appears to say KSh 25,200 sent to Osman Mohamed. Confirm recipient and purpose.", "", "Photo 1"],
    ["", "Transfer 2 — recipient handwriting unclear", 7200, 76, "M-Pesa balance written: 171,624", "Appears to say KSh 7,200 sent to Mohammed Bungo. Confirm recipient and purpose.", "", "Photo 1"],
    ["", "Withdrawal 3 — reference unclear", 6600, 87, "M-Pesa balance written: 164,937", "KSh 6,600 withdrawal; payee/reference is not clear.", "", "Photo 1"],
    ["", "Withdrawal 4 — reference unclear", 11000, 167, "M-Pesa balance written: 153,770", "KSh 11,000 withdrawal; payee/reference is not clear.", "", "Photo 1"],
    ["", "Withdrawal 5 — reference unclear", 24100, 197, "M-Pesa balance written: 129,433", "Appears to say KSh 24,100. Confirm amount and recipient.", "", "Photo 1"],
    ["", "Transaction 6 — amount unclear, Crown noted", 0, 0, "M-Pesa balance written: 128,863", "The page mentions a transaction to “Crown” but the amount is not legible.", "", "Photo 2"],
    ["", "Loader payment — Oscar Mageto", 600, 13, "M-Pesa balance written: 128,250", "Appears to say KSh 600 sent to loader Oscar Mageto; verify that this was a business cost.", "", "Photo 2"],
    ["", "Taxi payment — Christopher Mutu", 0, 13, "M-Pesa balance written: 127,337", "Recipient and transaction cost are noted, but the amount is not legible.", "", "Photo 2"],
    ["", "Transfer 7 — Mohammed Sheikh", 5400, 78, "M-Pesa balance written: 80,972", "Appears to say KSh 5,400 sent to Mohammed Sheikh. Verify purpose.", "", "Photo 4"],
    ["", "Transfer 8 — Mohammed Sharif", 4200, 57, "M-Pesa balance written: 76,715", "Appears to say KSh 4,200 sent to Mohammed Sharif. Verify purpose.", "", "Photo 4"],
    ["", "Transfer 9 — Equity bank account", 19800, 62, "M-Pesa balance written: 56,873", "Appears to say KSh 19,800 sent to an Equity bank account. Balance arithmetic differs by KSh 20; verify.", "", "Photo 4"],
    ["", "Withdrawal 10 — account name unclear", 7200, 87, "M-Pesa balance written: 49,586", "KSh 7,200 withdrawal. Confirm the account name and purpose.", "", "Photo 4"],
    ["", "Withdrawal 11 — account name unclear", 40000, 278, "M-Pesa balance written: 9,300", "KSh 40,000 withdrawal. Written balance appears to differ by KSh 8; verify.", "", "Photo 4"],
    ["", "Transfer 12 — recipient unclear", 9000, 0, "M-Pesa balance may read: 260", "Appears to say KSh 9,000 sent to a recipient whose name is unclear. Confirm amount, fee and ending balance.", "", "Photo 4"],
    ["", "Taxi fare noted on 8 Nov — year unclear", 280, 0, "", "Notebook expense list appears to include a KSh 280 taxi fare. Verify route, date and currency.", "", "Photo 2"],
    ["", "Lunch noted on 8 Nov — year unclear", 500, 0, "", "Notebook expense list appears to include KSh 500 lunch. Verify date and purpose.", "", "Photo 2"],
    ["", "Taxi fare noted on 8 Nov — year unclear", 310, 0, "", "Notebook expense list appears to include a KSh 310 taxi fare. Verify route and date.", "", "Photo 2"],
    ["", "Transport cost noted on 9 Nov — year unclear", 70, 0, "", "Appears in transport notes dated 9 Nov; year, route and vehicle purpose are unclear.", "", "Photo 2"],
    ["", "Transport cost noted on 9 Nov — year unclear", 100, 0, "", "Appears in transport notes dated 9 Nov; year, route and vehicle purpose are unclear.", "", "Photo 2"],
    ["", "Transport cost noted on 9 Nov — year unclear", 50, 0, "", "Appears in transport notes dated 9 Nov; year, route and vehicle purpose are unclear.", "", "Photo 2"],
    ["", "Physical stock/home tally — category breakdown unclear", 238135, 0, "", "Photo 5 gives a total of KSh 238,135, but item names, categories and the meaning of the total cannot be reconciled confidently.", "", "Photo 5"],
    ["", "Transaction fee total — summary only", 0, 1160, "", "Photo 5 gives transaction costs totalling KSh 1,160. This may overlap with individual fees above; summary is not included in totals.", "", "Photo 5"]
  ];
  const existing = ledger.getLastRow() < 2 ? [] : ledger.getRange(2, 1, ledger.getLastRow() - 1, MACAR.ledgerHeaders.length).getValues();
  const existingKeys = new Set(existing.map(row => `${row[3]}\u0000${row[16]}`));
  const rows = entries
    .filter(([, description, , , , , , source]) => !existingKeys.has(`${description}\u0000${source}`))
    .map(([date, description, amount, fee, reference, notes, partner, source]) => [
      date ? new Date(date + "T12:00:00") : "",
      "Notebook entry - verify", "", description, "", "", 0, amount, 0, partner,
      "M-Pesa / cash (unclear)", reference, fee, notes, "", "Review", source
    ]);
  if (rows.length) ledger.getRange(ledger.getLastRow() + 1, 1, rows.length, MACAR.ledgerHeaders.length).setValues(rows);
}

function setupDashboard_(sheet) {
  const rows = [
    ["Metric", "Amount (KSh)", "How to read this"],
    ["Verified sales entered", '=SUMIFS(Ledger!H:H,Ledger!B:B,"Sale",Ledger!P:P,"Verified")', "Only confirmed sales entered in the Ledger."],
    ["Verified cost of sold items", '=SUMIFS(Ledger!I:I,Ledger!B:B,"Sale",Ledger!P:P,"Verified")', "Enter cost of goods sold for each sale."],
    ["Gross profit from entered sales", "=B4-B5", "Sales less cost of goods sold."],
    ["Verified stock purchases", '=SUMIFS(Ledger!H:H,Ledger!B:B,"Purchase",Ledger!P:P,"Verified")', "Purchases are cash outflows, not automatically a profit expense."],
    ["Verified operating expenses", '=SUMIFS(Ledger!H:H,Ledger!B:B,"Expense",Ledger!P:P,"Verified")', "Confirmed business expenses."],
    ["Verified transaction fees", '=SUMIFS(Ledger!H:H,Ledger!B:B,"Transaction fee",Ledger!P:P,"Verified")+SUMIFS(Ledger!M:M,Ledger!P:P,"Verified")', "Confirmed fees, including fees recorded alongside transfers."],
    ["Net profit from verified entries", "=B6-B8-B9", "Sales less cost of sold items, operating expenses and fees."],
    ["Verified partner contributions", '=SUMIFS(Ledger!H:H,Ledger!B:B,"Capital contribution",Ledger!P:P,"Verified")', "Confirmed contributions entered in the Ledger."],
    ["Notebook entries to review", '=COUNTIF(Ledger!P:P,"Review")', "Imported figures are visible in Ledger but do not affect stock or financial totals until checked."],
    ["Opening capital noted · verify", 200000, "A handwritten note says KSh 200,000 received from May; related amounts and date are uncertain."],
    ["Physical tally noted · breakdown unclear", 238135, "Notebook total says KSh 238,135; item/category breakdown is not legible."],
    ["Transaction fee summary noted · verify", 1160, "Handwritten summary may overlap with individual fees and is not included in totals."]
  ];
  sheet.getRange(3, 1, rows.length, 3).setValues(rows);
  sheet.getRange("A1:C1").merge().setValue("MaCar Outfits · Private partner finances");
  sheet.getRange("A2:C2").merge().setValue("Private ledger. Review imported notebook entries before including them in confirmed financial totals.");
  sheet.getRange("B4:B11").setNumberFormat('"KSh" #,##0;[Red]-"KSh" #,##0');
  sheet.getRange("B12").setNumberFormat("0");
  sheet.getRange("B13:B15").setNumberFormat('"KSh" #,##0;[Red]-"KSh" #,##0');
  sheet.setFrozenRows(3);
  sheet.setColumnWidth(1, 290);
  sheet.setColumnWidth(2, 160);
  sheet.setColumnWidth(3, 480);
  sheet.getRange("A17:C17").merge().setValue("New partner-interface entries are marked Verified. Imported notebook rows remain Review until Caroline and May confirm them together.");
  sheet.getRange("A17:C17").setWrap(true);
}

function setupPhotoNotes_(sheet) {
  const rows = [
    ["Notebook reference", "Figures included in Ledger", "Reading / reconciliation note"],
    ["Opening note · Photo 1", "200,000; 4,200; 30,000; 204,200", "The arithmetic summary overlaps the separate amounts. The 30,000 at-hand figure is unclear. Review before recording opening balances."],
    ["Transfers · Photo 1", "25,200 + fee 108; 7,200 + fee 76; 6,600 + fee 87; 11,000 + fee 167; 24,100 + fee 197", "Recipient/reference and some M-Pesa balances need checking; rows remain Review."],
    ["Transfers / transport · Photo 2", "600 + fee 13; unclear taxi amount + fee 13; travel 280, 500, 310; travel 70, 100, 50", "Amounts and routes were entered as photographed where legible; confirm descriptions and dates."],
    ["Transfers · Photo 4", "5,400 + fee 78; 4,200 + fee 57; 19,800 + fee 62; 7,200 + fee 87; 40,000 + fee 278; 9,000", "Several recipient names and two running-balance calculations are unclear."],
    ["Physical tally · Photo 5", "238,135", "The item values are handwritten as a long sum, but do not reconcile clearly to the stated total or product categories. No stock quantities have been invented."],
    ["Fees · Photo 5", "1,160 summary", "Possible overlap with individual transaction fees in the same notes. It is stored as a Review-only fee, excluded from financial totals."],
    ["Review rows", "All imported notebook rows", "They appear in the ledger for the partners to reconcile but do not change stock, sales or profit until verified."]
  ];
  sheet.getRange(1, 1, rows.length, 3).setValues(rows);
  sheet.setColumnWidth(1, 235);
  sheet.setColumnWidth(2, 180);
  sheet.setColumnWidth(3, 680);
  sheet.getRange(1, 1, rows.length, 3).setWrap(true);
}

function setupGuide_(sheet) {
  const rows = [
    ["Step", "Instructions"],
    ["Share privately", "Share the spreadsheet only with the three authorized Google accounts as Editors. Do not publish the finance tabs."],
    ["Restrict portal", "Use MaCar Outfits → Set authorized partner accounts and enter the three Google account emails for the owners. The allow-list is stored privately in Apps Script properties."],
    ["Set password", "Use MaCar Outfits → Set / change ledger password. Choose a unique password of at least 10 characters and share it privately with the three partners."],
    ["Deploy ledger", "Deploy → New deployment → Web app. Set Execute as: User accessing the web app; set access to Anyone with Google account. The code then permits only the three allow-listed accounts. Share the web app URL privately with those three people; do not put it on the public website."],
    ["Enter records", "The private portal saves sales, stock purchases, expenses, fees and partner contributions to the workbook. The public website does not display or link to the portal or Sheet."],
    ["Update stock", "In the ledger's Inventory tab add each item, SKU, category, starting quantity and selling price. Purchases and sales update stock automatically."],
    ["Publish public availability", "File → Share → Publish to web. Select only Inventory and CSV. Never publish the whole spreadsheet or Private Dashboard."],
    ["Connect the public catalogue", "Set inventoryCsvUrl in website config.js to the published Inventory CSV URL. Keep the private portal URL out of the public website."],
    ["Notebook figures", "Readable notebook amounts are preloaded into the private portal as Review references. Ambiguous opening figures, transfer fees and stock tallies are shown separately and excluded from verified totals."]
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
      sheet.getRange("A17:C17").setBackground("#f7f0e5").setFontColor("#671e2b");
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
  requireAllowedPartner_();
  if (typeof token !== "string" || token.length < 30 ||
      CacheService.getScriptCache().get("ledger-session-" + sha256_(token)) !== "ok") {
    throw new Error("Your ledger session has expired. Enter the password again.");
  }
}

function isAllowedPartner_() {
  const email = Session.getActiveUser().getEmail().trim().toLowerCase();
  const allowedEmails = (PropertiesService.getScriptProperties().getProperty("MACAR_ALLOWED_USERS") || "")
    .split(",").map(value => value.trim().toLowerCase()).filter(Boolean);
  return Boolean(email) && allowedEmails.includes(email);
}

function requireAllowedPartner_() {
  if (!isAllowedPartner_()) {
    throw new Error("Access denied. Sign in with one of the two authorized partner Google accounts.");
  }
}

function getNotebookFigures_(entries) {
  const notes = entries.filter(item => item.source.startsWith("Photo"));
  const amountFor = text => Number(notes.find(item => item.description.includes(text))?.amount || 0);
  const sum = (predicate, field) => notes.reduce((total, item) => total + (predicate(item) ? item[field] : 0), 0);
  const transferOrWithdrawal = item => /^(transfer|withdrawal|loader payment|taxi payment)/i.test(item.description);
  return {
    openingCapital: amountFor("Opening funds received from May"),
    mpesaAtStart: amountFor("M-Pesa amount noted at the start"),
    cashAtHand: amountFor("Cash at hand noted"),
    openingSummary: amountFor("Opening amount arithmetic"),
    knownOutflows: sum(transferOrWithdrawal, "amount"),
    travelAndMeals: sum(item => /taxi fare|lunch|transport cost/i.test(item.description), "amount"),
    individualFees: sum(transferOrWithdrawal, "fee"),
    physicalTally: amountFor("Physical stock/home tally"),
    feeSummary: sum(item => item.description.includes("Transaction fee total"), "fee"),
    reviewCount: notes.filter(item => item.status === "Review").length
  };
}

function getWorkbook_() {
  const id = PropertiesService.getScriptProperties().getProperty("MACAR_SPREADSHEET_ID");
  if (id) return SpreadsheetApp.openById(id);
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  throw new Error("The shared workbook is not set up. Run MaCar Outfits → Set up / refresh workbook from the spreadsheet.");
}

function getOrCreateSheet_(spreadsheet, name, headers) {
  const sheet = spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    return sheet;
  }
  const currentHeaders = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getDisplayValues()[0];
  const legacyLedgerHeaders = [
    "Date", "Type", "SKU", "Description", "Supplier", "Clothing Category",
    "Quantity", "Amount (KSh)", "Cost of Goods Sold (KSh)", "Partner",
    "Payment Method", "Reference", "Notes", "Recorded By"
  ];
  if (name === "Ledger" && currentHeaders.length === legacyLedgerHeaders.length &&
      legacyLedgerHeaders.every((header, index) => currentHeaders[index] === header)) {
    sheet.insertColumnBefore(13);
    sheet.getRange(1, 13, 1, 5).setValues([["Fee (KSh)", "Notes", "Recorded By", "Entry Status", "Source"]]);
    if (sheet.getLastRow() > 1) {
      const existingRows = sheet.getLastRow() - 1;
      sheet.getRange(2, 16, existingRows, 1).setValues(Array.from({ length: existingRows }, () => ["Review"]));
      sheet.getRange(2, 17, existingRows, 1).setValues(Array.from({ length: existingRows }, () => ["Existing ledger — confirm"]));
    }
    return sheet;
  }
  const sharedLength = Math.min(currentHeaders.length, headers.length);
  const compatible = headers.slice(0, sharedLength).every((header, index) => currentHeaders[index] === header);
  if (!compatible) throw new Error(`The ${name} tab has unexpected column names. Back it up and check row 1 before setup.`);
  if (currentHeaders.length < headers.length) {
    sheet.getRange(1, currentHeaders.length + 1, 1, headers.length - currentHeaders.length).setValues([headers.slice(currentHeaders.length)]);
  }
  return sheet;
}
