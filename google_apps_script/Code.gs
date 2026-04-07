const SHEETS = {
  clients: "Clients",
  items: "Items",
  invoices: "Invoices",
  invoiceLines: "Invoice_Lines",
  payments: "Payments",
  followUps: "FollowUps",
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("FreelanceFlow")
    .addItem("Add Client", "addClientPopup")
    .addItem("Add Item", "addItemPopup")
    .addItem("Add Invoice", "addInvoicePopup")
    .addItem("Add Invoice Line", "addInvoiceLinePopup")
    .addItem("Add Payment", "addPaymentPopup")
    .addItem("Add Follow-up", "addFollowUpPopup")
    .addToUi();
}

function nextEmptyRow_(sheet, col, startRow) {
  const last = Math.max(sheet.getLastRow(), startRow - 1);
  if (last < startRow) return startRow;
  const values = sheet.getRange(startRow, col, last - startRow + 1, 1).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0] || "").trim() === "") return startRow + i;
  }
  return last + 1;
}

function prompt_(ui, title, label, defaultValue) {
  const res = ui.prompt(title, label, ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return null;
  const text = (res.getResponseText() || "").trim();
  if (!text && defaultValue !== undefined) return defaultValue;
  return text;
}

function addClientPopup() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.clients);
  const clientId = prompt_(ui, "Add Client", "ClientID (e.g. CLT-006):");
  if (!clientId) return;
  const clientName = prompt_(ui, "Add Client", "Client name:");
  if (!clientName) return;
  const contact = prompt_(ui, "Add Client", "Contact name (optional):", "");
  const email = prompt_(ui, "Add Client", "Email (optional):", "");
  const status = prompt_(ui, "Add Client", "Status (Active/Inactive):", "Active");

  const r = nextEmptyRow_(sh, 1, 2);
  sh.getRange(r, 1, 1, 13).setValues([[
    clientId, clientName, contact, email, "", "", "", "", "", "", "", "", status || "Active"
  ]]);
}

function addItemPopup() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.items);
  const itemId = prompt_(ui, "Add Item", "ItemID (e.g. ITM-011):");
  if (!itemId) return;
  const itemName = prompt_(ui, "Add Item", "Item name:");
  if (!itemName) return;
  const descr = prompt_(ui, "Add Item", "Description (optional):", "");
  const rate = Number(prompt_(ui, "Add Item", "Default rate:", "0")) || 0;
  const unit = prompt_(ui, "Add Item", "UnitType:", "Hour") || "Hour";
  const tax = Number(prompt_(ui, "Add Item", "Default tax rate %:", "0")) || 0;
  const status = prompt_(ui, "Add Item", "Status (Active/Inactive):", "Active") || "Active";

  const r = nextEmptyRow_(sh, 1, 2);
  sh.getRange(r, 1, 1, 7).setValues([[itemId, itemName, descr, rate, unit, tax, status]]);
}

function addInvoicePopup() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.invoices);
  const invoiceId = prompt_(ui, "Add Invoice", "InvoiceID (e.g. INV-008):");
  if (!invoiceId) return;
  const docType = prompt_(ui, "Add Invoice", "DocType (Invoice/Estimate):", "Invoice") || "Invoice";
  const clientId = prompt_(ui, "Add Invoice", "ClientID (e.g. CLT-001):");
  if (!clientId) return;
  const issueDate = prompt_(ui, "Add Invoice", "Issue date (YYYY-MM-DD):");
  if (!issueDate) return;
  const dueDate = prompt_(ui, "Add Invoice", "Due date (YYYY-MM-DD, optional):", "");
  const terms = prompt_(ui, "Add Invoice", "Payment terms:", "Net 30") || "Net 30";

  const r = nextEmptyRow_(sh, 1, 4);
  sh.getRange(r, 1, 1, 14).setValues([[
    invoiceId, docType, clientId, issueDate, "", dueDate, terms, "", "", "", "", "", "", ""
  ]]);
}

function addInvoiceLinePopup() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.invoiceLines);
  const invoiceId = prompt_(ui, "Add Invoice Line", "InvoiceID:");
  if (!invoiceId) return;
  const sortOrder = Number(prompt_(ui, "Add Invoice Line", "SortOrder (1,2,3...):", "1")) || 1;
  const descr = prompt_(ui, "Add Invoice Line", "Description:");
  if (!descr) return;
  const qty = Number(prompt_(ui, "Add Invoice Line", "Quantity:", "1")) || 1;
  const unitType = prompt_(ui, "Add Invoice Line", "UnitType:", "Hour") || "Hour";
  const rate = Number(prompt_(ui, "Add Invoice Line", "UnitRate:", "0")) || 0;
  const discount = Number(prompt_(ui, "Add Invoice Line", "Discount %:", "0")) || 0;
  const tax = Number(prompt_(ui, "Add Invoice Line", "Tax %:", "0")) || 0;
  const itemId = prompt_(ui, "Add Invoice Line", "ItemID (optional):", "");

  const r = nextEmptyRow_(sh, 1, 2);
  sh.getRange(r, 1, 1, 9).setValues([[
    invoiceId, sortOrder, itemId, descr, qty, unitType, rate, discount, tax
  ]]);
}

function addPaymentPopup() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.payments);
  const paymentId = prompt_(ui, "Add Payment", "PaymentID (e.g. PAY-005):");
  if (!paymentId) return;
  const invoiceId = prompt_(ui, "Add Payment", "InvoiceID:");
  if (!invoiceId) return;
  const pDate = prompt_(ui, "Add Payment", "Payment date (YYYY-MM-DD):");
  if (!pDate) return;
  const amount = Number(prompt_(ui, "Add Payment", "Amount:", "0")) || 0;
  const method = prompt_(ui, "Add Payment", "Method:", "Bank Transfer") || "Bank Transfer";
  const ref = prompt_(ui, "Add Payment", "Reference (optional):", "");

  const r = nextEmptyRow_(sh, 1, 2);
  sh.getRange(r, 1, 1, 7).setValues([[paymentId, invoiceId, pDate, amount, method, ref, ""]]);
}

function addFollowUpPopup() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.followUps);
  const id = prompt_(ui, "Add Follow-up", "FollowUpID (e.g. FU-009):");
  if (!id) return;
  const invoiceId = prompt_(ui, "Add Follow-up", "InvoiceID:");
  if (!invoiceId) return;
  const fDate = prompt_(ui, "Add Follow-up", "Follow-up date (YYYY-MM-DD):");
  if (!fDate) return;
  const channel = prompt_(ui, "Add Follow-up", "Channel:", "Email") || "Email";
  const contacted = prompt_(ui, "Add Follow-up", "Contacted person (optional):", "");
  const notes = prompt_(ui, "Add Follow-up", "Notes (optional):", "");
  const outcome = prompt_(ui, "Add Follow-up", "Outcome:", "No Response") || "No Response";
  const nextDate = prompt_(ui, "Add Follow-up", "Next follow-up date (optional):", "");
  const resolved = prompt_(ui, "Add Follow-up", "Resolved? (Yes/blank):", "");

  const r = nextEmptyRow_(sh, 1, 2);
  sh.getRange(r, 1, 1, 9).setValues([[
    id, invoiceId, fDate, channel, contacted, notes, outcome, nextDate, resolved === "Yes" ? "Yes" : ""
  ]]);
}
