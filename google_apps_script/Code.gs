const SHEETS = {
  clients: "Clients",
  items: "Items",
  invoices: "Invoices",
  invoiceLines: "Invoice_Lines",
  payments: "Payments",
  followUps: "FollowUps",
};

const ID_PREFIX = {
  clients: "CLT",
  items: "ITM",
  invoices: "INV",
  payments: "PAY",
  followUps: "FU",
};

const START_ROWS = { clients: 2, items: 2, invoices: 4, invoiceLines: 2, payments: 2, followUps: 2 };
const UNIT_TYPES = ["Hour", "Day", "Project", "Item", "Word", "Page", "Session", "Other"];
const PAYMENT_METHODS = ["Bank Transfer", "Card", "PayPal", "Stripe", "Cash", "Check", "Venmo", "Zelle", "Other"];
const FOLLOW_UP_CHANNELS = ["Email", "Phone", "SMS", "Letter", "In-Person"];
const FOLLOW_UP_OUTCOMES = ["No Response", "Promise to Pay", "Disputed", "Payment Received", "Arrangement Made", "Other"];
const ACTIVE_STATUS = ["Active", "Inactive"];
const DOC_TYPES = ["Invoice", "Estimate"];
const PROTECTION_TAG = "FreelanceFlow:";

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("FreelanceFlow")
    .addItem("Open Action Sidebar", "showActionSidebar")
    .addSeparator()
    .addItem("Reapply Sheet Safeguards", "reapplySheetSafeguards")
    .addToUi();
  try {
    applyFreelanceFlowSafeguards_(false);
  } catch (_err) {}
  showActionSidebar();
}

function showActionSidebar() {
  const template = HtmlService.createTemplateFromFile("Sidebar");
  template.initialContext = JSON.stringify(getSidebarContext_());
  template.sheetNames = JSON.stringify(SHEETS);
  const html = template.evaluate().setTitle("FreelanceFlow");
  SpreadsheetApp.getUi().showSidebar(html);
}

function defaultPanelForSheet_(sheetName) {
  switch (sheetName) {
    case SHEETS.clients:
      return "client";
    case SHEETS.items:
      return "item";
    case SHEETS.invoices:
      return "invoice";
    case SHEETS.invoiceLines:
      return "line";
    case SHEETS.payments:
      return "payment";
    case SHEETS.followUps:
      return "followup";
    default:
      return "invoice";
  }
}

function getSidebarContext() {
  return getSidebarContext_();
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

function requireSheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('Required sheet missing: "' + name + '"');
  return sh;
}

function existingValues_(sheet, col, startRow) {
  const last = sheet.getLastRow();
  if (last < startRow) return new Set();
  const values = sheet.getRange(startRow, col, last - startRow + 1, 1).getValues();
  return new Set(
    values
      .map(row => String(row[0] || "").trim())
      .filter(Boolean)
  );
}

function nextId_(sheet, prefix, startRow) {
  const used = existingValues_(sheet, 1, startRow);
  let maxNum = 0;
  used.forEach(id => {
    const match = id.match(new RegExp("^" + prefix + "-(\\d+)$", "i"));
    if (match) maxNum = Math.max(maxNum, Number(match[1]));
  });
  return prefix + "-" + String(maxNum + 1).padStart(3, "0");
}

function cleanString_(value) {
  return String(value == null ? "" : value).trim();
}

function toNumber_(value) {
  const num = Number(value);
  return Number.isFinite(num) ? num : 0;
}

function numberString_(value) {
  return toNumber_(value).toFixed(2);
}

function dateDisplay_(value) {
  if (!(value instanceof Date) || Number.isNaN(value.getTime())) return "";
  return Utilities.formatDate(value, Session.getScriptTimeZone() || "UTC", "yyyy-MM-dd");
}

function option_(value, label) {
  return { value: String(value || ""), label: String(label || "") };
}

function arrayToMap_(rows, keyField, mapper) {
  return rows.reduce((acc, row) => {
    acc[row[keyField]] = mapper ? mapper(row) : row;
    return acc;
  }, {});
}

function settingsMap_() {
  const sheet = requireSheet_("Settings");
  const last = sheet.getLastRow();
  if (last < 2) return {};
  return sheet.getRange(2, 1, last - 1, 2).getValues().reduce((acc, row) => {
    const key = cleanString_(row[0]);
    if (key) acc[key] = row[1];
    return acc;
  }, {});
}

function clientRecords_() {
  const sheet = requireSheet_(SHEETS.clients);
  const last = sheet.getLastRow();
  if (last < START_ROWS.clients) return [];
  return sheet.getRange(START_ROWS.clients, 1, last - START_ROWS.clients + 1, 13).getValues()
    .map(row => {
      const id = cleanString_(row[0]);
      if (!id) return null;
      return {
        id: id,
        clientName: cleanString_(row[1]),
        contactName: cleanString_(row[2]),
        email: cleanString_(row[3]),
        phone: cleanString_(row[4]),
        addressLine1: cleanString_(row[5]),
        addressLine2: cleanString_(row[6]),
        city: cleanString_(row[7]),
        state: cleanString_(row[8]),
        postalCode: cleanString_(row[9]),
        country: cleanString_(row[10]),
        notes: cleanString_(row[11]),
        activeStatus: cleanString_(row[12]) || "Active",
        isActive: cleanString_(row[12]) !== "Inactive",
      };
    })
    .filter(Boolean);
}

function itemRecords_() {
  const sheet = requireSheet_(SHEETS.items);
  const last = sheet.getLastRow();
  if (last < START_ROWS.items) return [];
  return sheet.getRange(START_ROWS.items, 1, last - START_ROWS.items + 1, 7).getValues()
    .map(row => {
      const id = cleanString_(row[0]);
      if (!id) return null;
      return {
        id: id,
        itemName: cleanString_(row[1]),
        description: cleanString_(row[2]),
        rate: toNumber_(row[3]),
        unitType: cleanString_(row[4]) || "Hour",
        taxRate: toNumber_(row[5]),
        activeStatus: cleanString_(row[6]) || "Active",
        isActive: cleanString_(row[6]) !== "Inactive",
      };
    })
    .filter(Boolean);
}

function invoiceLineCounts_() {
  const sheet = requireSheet_(SHEETS.invoiceLines);
  const last = sheet.getLastRow();
  const counts = {};
  if (last < START_ROWS.invoiceLines) return counts;
  sheet.getRange(START_ROWS.invoiceLines, 1, last - START_ROWS.invoiceLines + 1, 1).getValues().forEach(row => {
    const invoiceId = cleanString_(row[0]);
    if (!invoiceId) return;
    counts[invoiceId] = (counts[invoiceId] || 0) + 1;
  });
  return counts;
}

function invoiceRecords_(clients) {
  const sheet = requireSheet_(SHEETS.invoices);
  const last = sheet.getLastRow();
  if (last < START_ROWS.invoices) return [];
  const clientMap = arrayToMap_(clients || clientRecords_(), "id");
  const lineCounts = invoiceLineCounts_();
  return sheet.getRange(START_ROWS.invoices, 1, last - START_ROWS.invoices + 1, 14).getValues()
    .map(row => {
      const id = cleanString_(row[0]);
      if (!id) return null;
      const clientId = cleanString_(row[2]);
      const client = clientMap[clientId] || null;
      const docType = cleanString_(row[1]) || "Invoice";
      const status = cleanString_(row[13]) || "Draft";
      const balance = toNumber_(row[12]);
      const lineCount = lineCounts[id] || 0;
      return {
        id: id,
        docType: docType,
        clientId: clientId,
        clientName: client ? client.clientName : clientId,
        clientIsActive: client ? client.isActive : false,
        total: toNumber_(row[10]),
        totalPaid: toNumber_(row[11]),
        balance: balance,
        status: status,
        issueDate: dateDisplay_(row[3]),
        dueDate: dateDisplay_(row[5]),
        lineCount: lineCount,
        voidFlag: cleanString_(row[9]) === "Yes",
        canAcceptPayment: docType === "Invoice" && status !== "Void" && balance > 0 && lineCount > 0,
        canFollowUp: docType === "Invoice" && status !== "Void" && balance > 0 && lineCount > 0,
      };
    })
    .filter(Boolean);
}

function invoiceLabel_(record, currencySymbol, includeBalance) {
  let label = record.id + " - " + (record.clientName || record.clientId || "Unknown client") + " - " + record.docType + " - " + record.status;
  if (includeBalance) label += " - Balance " + currencySymbol + numberString_(record.balance);
  return label;
}

function getSidebarContext_() {
  SpreadsheetApp.flush();
  const activeSheetName = SpreadsheetApp.getActive().getActiveSheet().getName();
  const settings = settingsMap_();
  const clients = clientRecords_();
  const items = itemRecords_();
  const invoices = invoiceRecords_(clients);
  const currencySymbol = cleanString_(settings.CurrencySymbol) || "$";
  return {
    activeSheetName: activeSheetName,
    defaultPanel: defaultPanelForSheet_(activeSheetName),
    options: {
      clients: clients.filter(r => r.isActive).map(r => option_(r.id, r.id + " - " + r.clientName)),
      items: [option_("", "Custom line (no catalog item)")].concat(items.filter(r => r.isActive).map(r => option_(r.id, r.id + " - " + r.itemName))),
      invoicesAll: invoices.map(r => option_(r.id, invoiceLabel_(r, currencySymbol, false))),
      invoicesForPayments: invoices.filter(r => r.canAcceptPayment).map(r => option_(r.id, invoiceLabel_(r, currencySymbol, true))),
      invoicesForFollowUps: invoices.filter(r => r.canFollowUp).map(r => option_(r.id, invoiceLabel_(r, currencySymbol, true))),
      unitTypes: UNIT_TYPES.map(v => option_(v, v)),
      paymentMethods: PAYMENT_METHODS.map(v => option_(v, v)),
      followUpChannels: FOLLOW_UP_CHANNELS.map(v => option_(v, v)),
      followUpOutcomes: FOLLOW_UP_OUTCOMES.map(v => option_(v, v)),
      activeStatus: ACTIVE_STATUS.map(v => option_(v, v)),
    },
    optionMaps: {
      itemsById: arrayToMap_(items, "id", item => ({
        id: item.id,
        itemName: item.itemName,
        description: item.description,
        unitType: item.unitType,
        rateDisplay: numberString_(item.rate),
        taxRateDisplay: numberString_(item.taxRate),
      })),
      invoicesById: arrayToMap_(invoices, "id", invoice => ({
        id: invoice.id,
        status: invoice.status,
        balanceDisplay: currencySymbol + numberString_(invoice.balance),
      })),
    },
  };
}

function normalizeDate_(input, label, required) {
  const value = cleanString_(input);
  if (!value) {
    if (required) throw new Error(label + " is required.");
    return "";
  }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) {
    throw new Error(label + " must use YYYY-MM-DD format.");
  }
  const date = new Date(value + "T00:00:00");
  if (Number.isNaN(date.getTime())) {
    throw new Error(label + " is not a valid date.");
  }
  return value;
}

function normalizeNumber_(input, label, defaultValue, allowZero) {
  const raw = cleanString_(input);
  if (!raw) return defaultValue;
  const num = Number(raw);
  if (!Number.isFinite(num)) {
    throw new Error(label + " must be a number.");
  }
  if (!allowZero && num <= 0) {
    throw new Error(label + " must be greater than 0.");
  }
  if (allowZero && num < 0) {
    throw new Error(label + " cannot be negative.");
  }
  return num;
}

function choiceOrThrow_(value, allowed, label, fallback) {
  const candidate = cleanString_(value) || fallback || "";
  if (!allowed.includes(candidate)) {
    throw new Error(label + " must be one of: " + allowed.join(", ") + ".");
  }
  return candidate;
}

function clientRecordOrThrow_(clientId) {
  const record = arrayToMap_(clientRecords_(), "id")[cleanString_(clientId)];
  if (!record) throw new Error("Client not found. Choose a client from the sidebar list.");
  if (!record.isActive) throw new Error("This client is marked Inactive. Reactivate the client first or choose another client.");
  return record;
}

function itemRecordOrThrow_(itemId) {
  const trimmed = cleanString_(itemId);
  if (!trimmed) return null;
  const record = arrayToMap_(itemRecords_(), "id")[trimmed];
  if (!record) throw new Error("Item not found. Choose an item from the list or leave the item blank for a custom line.");
  if (!record.isActive) throw new Error("This item is marked Inactive. Reactivate it first or use a custom line.");
  return record;
}

function invoiceRecordOrThrow_(invoiceId) {
  const record = arrayToMap_(invoiceRecords_(clientRecords_()), "id")[cleanString_(invoiceId)];
  if (!record) throw new Error("Invoice not found. Choose a valid invoice from the list.");
  return record;
}

function assertDueDateOrder_(issueDate, dueDate) {
  if (issueDate && dueDate && dueDate < issueDate) {
    throw new Error("Due date cannot be earlier than the issue date.");
  }
}

function assertInvoiceCanAcceptPayment_(invoice, amount) {
  if (invoice.docType !== "Invoice") throw new Error("Payments can only be recorded against invoices, not estimates.");
  if (invoice.status === "Void" || invoice.voidFlag) throw new Error("You cannot record a payment on a void invoice.");
  if (invoice.lineCount <= 0) throw new Error("This invoice has no invoice lines yet. Add at least one line before recording payment.");
  if (invoice.balance <= 0) throw new Error("This invoice already has no remaining balance.");
  if (amount > invoice.balance + 0.000001) throw new Error("Payment amount is greater than the remaining balance. Reduce the amount or check the invoice.");
}

function assertInvoiceCanAcceptFollowUp_(invoice) {
  if (invoice.docType !== "Invoice") throw new Error("Follow-ups are only available for invoices, not estimates.");
  if (invoice.status === "Void" || invoice.voidFlag) throw new Error("You cannot create a follow-up for a void invoice.");
  if (invoice.lineCount <= 0) throw new Error("This invoice has no invoice lines yet. Add at least one line before logging follow-up activity.");
  if (invoice.balance <= 0) throw new Error("This invoice is already fully paid. A follow-up is not needed.");
}

function sortOrderExists_(sheet, invoiceId, sortOrder, excludeRow) {
  const last = sheet.getLastRow();
  if (last < START_ROWS.invoiceLines) return false;
  const values = sheet.getRange(START_ROWS.invoiceLines, 1, last - START_ROWS.invoiceLines + 1, 2).getValues();
  for (let i = 0; i < values.length; i++) {
    const actualRow = START_ROWS.invoiceLines + i;
    if (actualRow === excludeRow) continue;
    if (cleanString_(values[i][0]) !== invoiceId) continue;
    if (Number(values[i][1]) === Number(sortOrder)) return true;
  }
  return false;
}

function invoiceFormulaMap_(row) {
  return {
    11: '=IF(A' + row + '="";"";SUMIF(Invoice_Lines!$A$2:$A$2000;A' + row + ';Invoice_Lines!$N$2:$N$2000))',
    12: '=IF(A' + row + '="";"";SUMIF(Payments!$B$2:$B$1000;A' + row + ';Payments!$D$2:$D$1000))',
    13: '=IF(A' + row + '="";"";K' + row + '-L' + row + ')',
    14: '=IF(A' + row + '="";"";IF(J' + row + '="Yes";"Void";IF(AND(K' + row + '>0;M' + row + '<=0);"Paid";IF(AND(L' + row + '>0;M' + row + '>0);"Partial";IF(AND(B' + row + '="Invoice";E' + row + '<>"";F' + row + '<>"";F' + row + '<TODAY());"Overdue";IF(E' + row + '<>"";"Sent";"Draft"))))))',
    15: '=IFERROR(VALUE(RIGHT(A' + row + ';3));0)',
  };
}

function invoiceLineFormulaMap_(row) {
  return {
    10: '=IF(A' + row + '="";"";E' + row + '*G' + row + ')',
    11: '=IF(A' + row + '="";"";J' + row + '*IF(H' + row + '="";0;H' + row + ')/100)',
    12: '=IF(A' + row + '="";"";J' + row + '-K' + row + ')',
    13: '=IF(A' + row + '="";"";L' + row + '*IF(I' + row + '="";0;I' + row + ')/100)',
    14: '=IF(A' + row + '="";"";L' + row + '+M' + row + ')',
    15: '=IF(A' + row + '="";"";A' + row + '&"|"&TEXT(B' + row + ';"000000"))',
    16: '=D' + row,
    17: '=E' + row,
    18: '=F' + row,
    19: '=G' + row,
    20: '=H' + row,
    21: '=I' + row,
    22: '=N' + row,
  };
}

function copyRowFormat_(sheet, sourceRow, targetRow, lastCol) {
  if (sourceRow < 1 || targetRow < 1 || sourceRow === targetRow) return;
  const src = sheet.getRange(sourceRow, 1, 1, lastCol);
  const dst = sheet.getRange(targetRow, 1, 1, lastCol);
  src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
  sheet.setRowHeight(targetRow, sheet.getRowHeight(sourceRow));
}

function applyFormulaMap_(sheet, row, formulaMap) {
  Object.keys(formulaMap).forEach(col => {
    sheet.getRange(row, Number(col)).setFormula(formulaMap[col]);
  });
}

function hasAnyValue_(sheet, row, cols) {
  return cols.some(col => String(sheet.getRange(row, col).getValue() || "").trim() !== "");
}

function itemDefaults_(itemId) {
  const item = itemRecordOrThrow_(itemId);
  if (!item) return null;
  return {
    itemName: item.itemName,
    description: item.description,
    rate: item.rate,
    unitType: item.unitType,
    taxRate: item.taxRate,
  };
}

function nextSortOrder_(sheet, invoiceId, excludeRow) {
  const last = sheet.getLastRow();
  if (last < START_ROWS.invoiceLines) return 1;
  const values = sheet.getRange(START_ROWS.invoiceLines, 1, last - START_ROWS.invoiceLines + 1, 2).getValues();
  let max = 0;
  values.forEach((row, idx) => {
    const actualRow = idx + START_ROWS.invoiceLines;
    if (actualRow === excludeRow) return;
    if (cleanString_(row[0]) !== invoiceId) return;
    max = Math.max(max, Number(row[1]) || 0);
  });
  return max + 1;
}

function prepareInvoiceRow_(sheet, row) {
  copyRowFormat_(sheet, Math.max(START_ROWS.invoices, row - 1), row, 21);
  applyFormulaMap_(sheet, row, invoiceFormulaMap_(row));
  if (!cleanString_(sheet.getRange(row, 1).getValue()) && hasAnyValue_(sheet, row, [2, 3, 4, 5, 6, 7, 8, 9, 10])) {
    sheet.getRange(row, 1).setValue(nextId_(sheet, ID_PREFIX.invoices, START_ROWS.invoices));
  }
}

function prepareInvoiceLineRow_(sheet, row) {
  copyRowFormat_(sheet, Math.max(START_ROWS.invoiceLines, row - 1), row, 22);
  applyFormulaMap_(sheet, row, invoiceLineFormulaMap_(row));
  const invoiceId = cleanString_(sheet.getRange(row, 1).getValue());
  if (invoiceId && !cleanString_(sheet.getRange(row, 2).getValue())) {
    sheet.getRange(row, 2).setValue(nextSortOrder_(sheet, invoiceId, row));
  }
  const itemId = cleanString_(sheet.getRange(row, 3).getValue());
  if (!itemId) return;
  let item;
  try {
    item = itemDefaults_(itemId);
  } catch (_err) {
    return;
  }
  if (!item) return;
  if (!cleanString_(sheet.getRange(row, 4).getValue())) sheet.getRange(row, 4).setValue(item.description || item.itemName || "");
  if (!cleanString_(sheet.getRange(row, 5).getValue())) sheet.getRange(row, 5).setValue(1);
  if (!cleanString_(sheet.getRange(row, 6).getValue())) sheet.getRange(row, 6).setValue(item.unitType);
  if (!cleanString_(sheet.getRange(row, 7).getValue())) sheet.getRange(row, 7).setValue(item.rate);
  if (!cleanString_(sheet.getRange(row, 9).getValue())) sheet.getRange(row, 9).setValue(item.taxRate);
}

function prepareSimpleEntryRow_(sheet, row, startRow, lastCol) {
  if (row < startRow) return;
  copyRowFormat_(sheet, Math.max(startRow, row - 1), row, lastCol);
}

function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const row = e.range.getRow();
  if (sheet.getName() === SHEETS.invoices && row >= START_ROWS.invoices) prepareInvoiceRow_(sheet, row);
  if (sheet.getName() === SHEETS.invoiceLines && row >= START_ROWS.invoiceLines) prepareInvoiceLineRow_(sheet, row);
  if (sheet.getName() === SHEETS.clients && row >= START_ROWS.clients) prepareSimpleEntryRow_(sheet, row, START_ROWS.clients, 13);
  if (sheet.getName() === SHEETS.items && row >= START_ROWS.items) prepareSimpleEntryRow_(sheet, row, START_ROWS.items, 7);
  if (sheet.getName() === SHEETS.payments && row >= START_ROWS.payments) prepareSimpleEntryRow_(sheet, row, START_ROWS.payments, 13);
  if (sheet.getName() === SHEETS.followUps && row >= START_ROWS.followUps) prepareSimpleEntryRow_(sheet, row, START_ROWS.followUps, 15);
}

function createClient_(data) {
  const sh = requireSheet_(SHEETS.clients);
  const clientId = nextId_(sh, ID_PREFIX.clients, START_ROWS.clients);
  if (!cleanString_(data.clientName)) throw new Error("Client name is required.");
  const r = nextEmptyRow_(sh, 1, START_ROWS.clients);
  prepareSimpleEntryRow_(sh, r, START_ROWS.clients, 13);
  sh.getRange(r, 1, 1, 13).setValues([[
    clientId,
    cleanString_(data.clientName),
    cleanString_(data.contact),
    cleanString_(data.email),
    cleanString_(data.phone),
    cleanString_(data.line1),
    cleanString_(data.line2),
    cleanString_(data.city),
    cleanString_(data.state),
    cleanString_(data.postalCode),
    cleanString_(data.country) || "USA",
    cleanString_(data.notes),
    choiceOrThrow_(data.status, ACTIVE_STATUS, "Client status", "Active")
  ]]);
  return "Client saved: " + clientId;
}

function createItem_(data) {
  const sh = requireSheet_(SHEETS.items);
  const itemId = nextId_(sh, ID_PREFIX.items, START_ROWS.items);
  if (!cleanString_(data.itemName)) throw new Error("Item name is required.");
  const r = nextEmptyRow_(sh, 1, START_ROWS.items);
  prepareSimpleEntryRow_(sh, r, START_ROWS.items, 7);
  sh.getRange(r, 1, 1, 7).setValues([[
    itemId,
    cleanString_(data.itemName),
    cleanString_(data.descr),
    normalizeNumber_(data.rate, "Default rate", 0, true),
    choiceOrThrow_(data.unitType, UNIT_TYPES, "Unit type", "Hour"),
    normalizeNumber_(data.tax, "Default tax rate %", 0, true),
    choiceOrThrow_(data.status, ACTIVE_STATUS, "Item status", "Active")
  ]]);
  return "Item saved: " + itemId;
}

function createInvoice_(data) {
  const sh = requireSheet_(SHEETS.invoices);
  const client = clientRecordOrThrow_(data.clientId);
  const invoiceId = nextId_(sh, ID_PREFIX.invoices, START_ROWS.invoices);
  const issueDate = normalizeDate_(data.issueDate, "Issue date", true);
  const dueDate = normalizeDate_(data.dueDate, "Due date", false);
  assertDueDateOrder_(issueDate, dueDate);
  const r = nextEmptyRow_(sh, 1, START_ROWS.invoices);
  sh.getRange(r, 1, 1, 14).setValues([[
    invoiceId,
    choiceOrThrow_(data.docType, DOC_TYPES, "Document type", "Invoice"),
    client.id,
    issueDate,
    "",
    dueDate,
    cleanString_(data.terms) || "Net 30",
    cleanString_(data.clientNote),
    cleanString_(data.internalNote),
    "",
    "",
    "",
    "",
    ""
  ]]);
  prepareInvoiceRow_(sh, r);
  SpreadsheetApp.flush();
  return "Invoice saved: " + invoiceId + ". Next step: add at least one invoice line before sending or recording payment.";
}

function createInvoiceLine_(data) {
  const sh = requireSheet_(SHEETS.invoiceLines);
  const invoice = invoiceRecordOrThrow_(data.invoiceId);
  const item = itemRecordOrThrow_(data.itemId);
  const suggestedSortOrder = nextSortOrder_(sh, invoice.id, -1);
  const sortOrder = normalizeNumber_(data.sortOrder, "Sort order", suggestedSortOrder, false);
  if (sortOrderExists_(sh, invoice.id, sortOrder, -1)) {
    throw new Error("Sort order " + sortOrder + " is already used on " + invoice.id + ". Choose a different line order.");
  }
  const descr = cleanString_(data.descr || (item ? (item.description || item.itemName || "") : ""));
  if (!descr) throw new Error("Description is required.");
  const r = nextEmptyRow_(sh, 1, START_ROWS.invoiceLines);
  sh.getRange(r, 1, 1, 9).setValues([[
    invoice.id,
    sortOrder,
    item ? item.id : "",
    descr,
    normalizeNumber_(data.qty, "Quantity", 1, false),
    choiceOrThrow_(data.unitType || (item ? item.unitType : "Hour"), UNIT_TYPES, "Unit type", "Hour"),
    normalizeNumber_(data.rate, "Unit rate", item ? item.rate : 0, true),
    normalizeNumber_(data.discount, "Discount %", 0, true),
    normalizeNumber_(data.tax, "Tax %", item ? item.taxRate : 0, true)
  ]]);
  prepareInvoiceLineRow_(sh, r);
  SpreadsheetApp.flush();
  return "Invoice line saved for " + invoice.id + " at sort order " + sortOrder + ".";
}

function createPayment_(data) {
  const sh = requireSheet_(SHEETS.payments);
  SpreadsheetApp.flush();
  const paymentId = nextId_(sh, ID_PREFIX.payments, START_ROWS.payments);
  const invoice = invoiceRecordOrThrow_(data.invoiceId);
  const amount = normalizeNumber_(data.amount, "Amount", 0, false);
  assertInvoiceCanAcceptPayment_(invoice, amount);
  const r = nextEmptyRow_(sh, 1, START_ROWS.payments);
  prepareSimpleEntryRow_(sh, r, START_ROWS.payments, 13);
  sh.getRange(r, 1, 1, 7).setValues([[
    paymentId,
    invoice.id,
    normalizeDate_(data.paymentDate, "Payment date", true),
    amount,
    choiceOrThrow_(data.method, PAYMENT_METHODS, "Payment method", "Bank Transfer"),
    cleanString_(data.reference),
    cleanString_(data.notes)
  ]]);
  SpreadsheetApp.flush();
  return "Payment saved: " + paymentId;
}

function createFollowUp_(data) {
  const sh = requireSheet_(SHEETS.followUps);
  SpreadsheetApp.flush();
  const id = nextId_(sh, ID_PREFIX.followUps, START_ROWS.followUps);
  const invoice = invoiceRecordOrThrow_(data.invoiceId);
  assertInvoiceCanAcceptFollowUp_(invoice);
  const r = nextEmptyRow_(sh, 1, START_ROWS.followUps);
  prepareSimpleEntryRow_(sh, r, START_ROWS.followUps, 15);
  sh.getRange(r, 1, 1, 9).setValues([[
    id,
    invoice.id,
    normalizeDate_(data.followUpDate, "Follow-up date", true),
    choiceOrThrow_(data.channel, FOLLOW_UP_CHANNELS, "Follow-up channel", "Email"),
    cleanString_(data.contacted),
    cleanString_(data.notes),
    choiceOrThrow_(data.outcome, FOLLOW_UP_OUTCOMES, "Follow-up outcome", "No Response"),
    normalizeDate_(data.nextDate, "Next follow-up date", false),
    cleanString_(data.resolved) === "Yes" ? "Yes" : ""
  ]]);
  SpreadsheetApp.flush();
  return "Follow-up saved: " + id;
}

function submitClientForm(data) { return createClient_(data || {}); }
function submitItemForm(data) { return createItem_(data || {}); }
function submitInvoiceForm(data) { return createInvoice_(data || {}); }
function submitInvoiceLineForm(data) { return createInvoiceLine_(data || {}); }
function submitPaymentForm(data) { return createPayment_(data || {}); }
function submitFollowUpForm(data) { return createFollowUp_(data || {}); }

function applyFreelanceFlowSafeguards_(showToast) {
  const spreadsheet = SpreadsheetApp.getActive();
  clearManagedProtections_(spreadsheet);
  protectWholeSheet_(requireSheet_("Dashboard"), "Dashboard");
  protectWholeSheet_(requireSheet_("ReadMe"), "ReadMe");
  protectWholeSheet_(requireSheet_("Invoice_Print"), "Invoice Print", ["B2"]);
  protectWholeSheet_(requireSheet_("Estimate_Print"), "Estimate Print", ["B2"]);
  protectWholeSheet_(requireSheet_("Reminder_Print"), "Reminder Print", ["B2"]);
  protectRanges_(requireSheet_("Settings"), ["A1:B1", "A2:A200"], "Settings");
  protectRanges_(requireSheet_(SHEETS.clients), ["A1:M1"], "Clients");
  protectRanges_(requireSheet_(SHEETS.items), ["A1:G1"], "Items");
  protectRanges_(requireSheet_(SHEETS.invoices), ["A1:U3", "K4:U1000"], "Invoices");
  protectRanges_(requireSheet_(SHEETS.invoiceLines), ["A1:V1", "J2:V2000"], "Invoice Lines");
  protectRanges_(requireSheet_(SHEETS.payments), ["A1:M1", "H2:M1000"], "Payments");
  protectRanges_(requireSheet_(SHEETS.followUps), ["A1:O1", "J2:O1000"], "FollowUps");
  if (showToast) {
    spreadsheet.toast("Sheet safeguards reapplied. Data-entry areas stay editable; formulas, dashboard, and print sheets are protected.", "FreelanceFlow", 6);
  }
}

function clearManagedProtections_(spreadsheet) {
  spreadsheet.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(protection => {
    if (String(protection.getDescription() || "").indexOf(PROTECTION_TAG) !== 0) return;
    try {
      protection.remove();
    } catch (_err) {}
  });
  spreadsheet.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(protection => {
    if (String(protection.getDescription() || "").indexOf(PROTECTION_TAG) !== 0) return;
    try {
      protection.remove();
    } catch (_err) {}
  });
}

function protectWholeSheet_(sheet, label, unprotectedA1s) {
  const protection = sheet.protect();
  protection.setDescription(PROTECTION_TAG + label + " sheet");
  if (unprotectedA1s && unprotectedA1s.length) {
    protection.setUnprotectedRanges(unprotectedA1s.map(a1 => sheet.getRange(a1)));
  }
}

function protectRanges_(sheet, a1Ranges, label) {
  a1Ranges.forEach(a1 => {
    const protection = sheet.getRange(a1).protect();
    protection.setDescription(PROTECTION_TAG + label + " " + a1);
  });
}
