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

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("FreelanceFlow")
    .addItem("Show Action Panel", "showActionSidebar")
    .addSeparator()
    .addItem("Add Client", "addClientPopup")
    .addItem("Add Item", "addItemPopup")
    .addItem("Add Invoice", "addInvoicePopup")
    .addItem("Add Invoice Line", "addInvoiceLinePopup")
    .addItem("Add Payment", "addPaymentPopup")
    .addItem("Add Follow-up", "addFollowUpPopup")
    .addToUi();
  showActionSidebar();
}

function showActionSidebar() {
  const defaultPanel = defaultPanelForSheet_(SpreadsheetApp.getActive().getActiveSheet().getName());
  const html = HtmlService.createHtmlOutput(`
    <div style="font-family:Arial,sans-serif;padding:12px;background:#f7fafc;color:#243447;">
      <style>
        .ff-actions { display:grid; gap:8px; margin:12px 0; }
        .ff-actions button { padding:10px; border:none; border-radius:8px; color:#fff; cursor:pointer; text-align:left; }
        .ff-panel { display:none; background:#fff; border:1px solid #d9e2ea; border-radius:10px; padding:10px; margin-bottom:10px; }
        .ff-panel.active { display:block; }
        .ff-grid { display:grid; grid-template-columns:1fr 1fr; gap:8px; }
        .ff-grid.full { grid-template-columns:1fr; }
        label { display:block; font-size:11px; color:#5b6b79; margin-bottom:2px; }
        input, select, textarea { width:100%; box-sizing:border-box; padding:8px; border:1px solid #cfd8e3; border-radius:6px; font-size:12px; }
        textarea { min-height:64px; resize:vertical; }
        .ff-submit { margin-top:10px; background:#355a74; color:#fff; border:none; border-radius:8px; padding:10px; width:100%; cursor:pointer; }
        #status { margin-top:10px; font-size:12px; color:#5b6b79; }
      </style>
      <div style="font-size:18px;font-weight:700;margin-bottom:6px;">FreelanceFlow</div>
      <div style="font-size:12px;color:#5b6b79;">Multi-field actions for Google Sheets</div>
      <div id="sheetHint" style="font-size:11px;color:#7a8793;margin-top:4px;"></div>
      <div class="ff-actions">
        <button style="background:#355a74" onclick="showPanel('invoice')">Invoice</button>
        <button style="background:#4d7a94" onclick="showPanel('line')">Invoice Line</button>
        <button style="background:#5d8f72" onclick="showPanel('payment')">Payment</button>
        <button style="background:#64748b" onclick="showPanel('client')">Client</button>
        <button style="background:#7b8794" onclick="showPanel('item')">Item</button>
        <button style="background:#9a6b53" onclick="showPanel('followup')">Follow-up</button>
      </div>

      <form id="panel-invoice" class="ff-panel" onsubmit="submitForm(event, 'submitInvoiceForm')">
        <div class="ff-grid">
          <div><label>InvoiceID</label><input name="invoiceId" placeholder="Leer = auto" /></div>
          <div><label>DocType</label><select name="docType"><option>Invoice</option><option>Estimate</option></select></div>
          <div><label>ClientID</label><input name="clientId" placeholder="CLT-001" required /></div>
          <div><label>IssueDate</label><input type="date" name="issueDate" required /></div>
          <div><label>DueDate</label><input type="date" name="dueDate" /></div>
          <div><label>PaymentTerms</label><input name="terms" value="Net 30" /></div>
        </div>
        <div class="ff-grid full">
          <div><label>ClientNote</label><textarea name="clientNote"></textarea></div>
          <div><label>InternalNote</label><textarea name="internalNote"></textarea></div>
        </div>
        <button class="ff-submit" type="submit">Save Invoice</button>
      </form>

      <form id="panel-line" class="ff-panel" onsubmit="submitForm(event, 'submitInvoiceLineForm')">
        <div class="ff-grid">
          <div><label>InvoiceID</label><input name="invoiceId" placeholder="INV-008" required /></div>
          <div><label>SortOrder</label><input name="sortOrder" placeholder="Leer = auto" /></div>
          <div><label>ItemID</label><input name="itemId" placeholder="ITM-001" /></div>
          <div><label>Quantity</label><input name="qty" value="1" /></div>
          <div><label>Discount %</label><input name="discount" value="0" /></div>
          <div><label>Tax %</label><input name="tax" placeholder="Leer = aus Item" /></div>
          <div><label>UnitType</label><input name="unitType" placeholder="Leer = aus Item" /></div>
          <div><label>UnitRate</label><input name="rate" placeholder="Leer = aus Item" /></div>
        </div>
        <div class="ff-grid full">
          <div><label>Description</label><textarea name="descr" placeholder="Leer = aus Item"></textarea></div>
        </div>
        <button class="ff-submit" type="submit">Save Invoice Line</button>
      </form>

      <form id="panel-payment" class="ff-panel" onsubmit="submitForm(event, 'submitPaymentForm')">
        <div class="ff-grid">
          <div><label>PaymentID</label><input name="paymentId" placeholder="Leer = auto" /></div>
          <div><label>InvoiceID</label><input name="invoiceId" placeholder="INV-008" required /></div>
          <div><label>PaymentDate</label><input type="date" name="paymentDate" required /></div>
          <div><label>Amount</label><input name="amount" value="0" required /></div>
          <div><label>Method</label><select name="method"><option>Bank Transfer</option><option>Card</option><option>PayPal</option><option>Stripe</option><option>Cash</option><option>Check</option><option>Venmo</option><option>Zelle</option><option>Other</option></select></div>
          <div><label>Reference</label><input name="reference" /></div>
        </div>
        <div class="ff-grid full">
          <div><label>Notes</label><textarea name="notes"></textarea></div>
        </div>
        <button class="ff-submit" type="submit">Save Payment</button>
      </form>

      <form id="panel-client" class="ff-panel" onsubmit="submitForm(event, 'submitClientForm')">
        <div class="ff-grid">
          <div><label>ClientID</label><input name="clientId" placeholder="Leer = auto" /></div>
          <div><label>ClientName</label><input name="clientName" required /></div>
          <div><label>ContactName</label><input name="contact" /></div>
          <div><label>Email</label><input name="email" /></div>
          <div><label>Phone</label><input name="phone" /></div>
          <div><label>Status</label><select name="status"><option>Active</option><option>Inactive</option></select></div>
        </div>
        <div class="ff-grid full">
          <div><label>Notes</label><textarea name="notes"></textarea></div>
        </div>
        <button class="ff-submit" type="submit">Save Client</button>
      </form>

      <form id="panel-item" class="ff-panel" onsubmit="submitForm(event, 'submitItemForm')">
        <div class="ff-grid">
          <div><label>ItemID</label><input name="itemId" placeholder="Leer = auto" /></div>
          <div><label>ItemName</label><input name="itemName" required /></div>
          <div><label>DefaultRate</label><input name="rate" value="0" /></div>
          <div><label>UnitType</label><input name="unitType" value="Hour" /></div>
          <div><label>DefaultTaxRate %</label><input name="tax" value="0" /></div>
          <div><label>Status</label><select name="status"><option>Active</option><option>Inactive</option></select></div>
        </div>
        <div class="ff-grid full">
          <div><label>Description</label><textarea name="descr"></textarea></div>
        </div>
        <button class="ff-submit" type="submit">Save Item</button>
      </form>

      <form id="panel-followup" class="ff-panel" onsubmit="submitForm(event, 'submitFollowUpForm')">
        <div class="ff-grid">
          <div><label>FollowUpID</label><input name="id" placeholder="Leer = auto" /></div>
          <div><label>InvoiceID</label><input name="invoiceId" placeholder="INV-008" required /></div>
          <div><label>FollowUpDate</label><input type="date" name="followUpDate" required /></div>
          <div><label>Channel</label><input name="channel" value="Email" /></div>
          <div><label>ContactedPerson</label><input name="contacted" /></div>
          <div><label>Outcome</label><input name="outcome" value="No Response" /></div>
          <div><label>NextFollowUpDate</label><input type="date" name="nextDate" /></div>
          <div><label>Resolved</label><select name="resolved"><option value=""></option><option value="Yes">Yes</option></select></div>
        </div>
        <div class="ff-grid full">
          <div><label>Notes</label><textarea name="notes"></textarea></div>
        </div>
        <button class="ff-submit" type="submit">Save Follow-up</button>
      </form>

      <div id="status"></div>
    </div>
    <script>
      const defaultPanel = ${JSON.stringify(defaultPanel)};
      let currentPanel = defaultPanel;
      function panelForSheet(sheetName) {
        switch (sheetName) {
          case ${JSON.stringify(SHEETS.clients)}: return 'client';
          case ${JSON.stringify(SHEETS.items)}: return 'item';
          case ${JSON.stringify(SHEETS.invoices)}: return 'invoice';
          case ${JSON.stringify(SHEETS.invoiceLines)}: return 'line';
          case ${JSON.stringify(SHEETS.payments)}: return 'payment';
          case ${JSON.stringify(SHEETS.followUps)}: return 'followup';
          default: return 'invoice';
        }
      }
      function showPanel(name) {
        document.querySelectorAll('.ff-panel').forEach(el => el.classList.remove('active'));
        document.getElementById('panel-' + name).classList.add('active');
        currentPanel = name;
      }
      function submitForm(event, fnName) {
        event.preventDefault();
        const form = event.target;
        const data = Object.fromEntries(new FormData(form).entries());
        document.getElementById('status').textContent = 'Saving...';
        google.script.run
          .withSuccessHandler(msg => {
            document.getElementById('status').textContent = msg || 'Saved.';
          })
          .withFailureHandler(err => {
            document.getElementById('status').textContent = err.message || String(err);
          })[fnName](data);
      }
      function syncPanelToSheet() {
        google.script.run
          .withSuccessHandler(sheetName => {
            document.getElementById('sheetHint').textContent = sheetName ? ('Active sheet: ' + sheetName) : '';
            const targetPanel = panelForSheet(sheetName || '');
            if (targetPanel !== currentPanel) showPanel(targetPanel);
          })
          .withFailureHandler(err => {
            document.getElementById('sheetHint').textContent = 'Sync error: ' + (err.message || String(err));
          })
          .getActiveSheetName();
      }
      showPanel(defaultPanel);
      syncPanelToSheet();
      setInterval(syncPanelToSheet, 1200);
    </script>
  `).setTitle("FreelanceFlow");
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

function getActiveSheetName() {
  return SpreadsheetApp.getActive().getActiveSheet().getName();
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

function alert_(message) {
  SpreadsheetApp.getUi().alert(message);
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

function promptId_(ui, title, label, sheet, prefix, startRow) {
  const suggested = nextId_(sheet, prefix, startRow);
  const value = prompt_(ui, title, label + " Leave blank for " + suggested + ".", "");
  if (value === null) return null;
  const id = value || suggested;
  if (existingValues_(sheet, 1, startRow).has(id)) {
    alert_("ID already exists: " + id);
    return null;
  }
  return id;
}

function requireExisting_(sheet, value, label, col, startRow) {
  const trimmed = String(value || "").trim();
  if (!trimmed) {
    alert_(label + " is required.");
    return false;
  }
  if (!existingValues_(sheet, col, startRow).has(trimmed)) {
    alert_(label + ' not found: "' + trimmed + '"');
    return false;
  }
  return true;
}

function normalizeDate_(input, label, required) {
  const value = String(input || "").trim();
  if (!value) {
    if (required) alert_(label + " is required in YYYY-MM-DD format.");
    return required ? null : "";
  }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) {
    alert_(label + " must use YYYY-MM-DD format.");
    return null;
  }
  const date = new Date(value + "T00:00:00");
  if (Number.isNaN(date.getTime())) {
    alert_("Invalid date: " + value);
    return null;
  }
  return value;
}

function normalizeNumber_(input, label, defaultValue, allowZero) {
  const raw = String(input || "").trim();
  if (!raw) return defaultValue;
  const num = Number(raw);
  if (!Number.isFinite(num)) {
    alert_(label + " must be a number.");
    return null;
  }
  if (!allowZero && num <= 0) {
    alert_(label + " must be greater than 0.");
    return null;
  }
  if (allowZero && num < 0) {
    alert_(label + " cannot be negative.");
    return null;
  }
  return num;
}

function strictExisting_(sheet, value, label, col, startRow) {
  if (!requireExisting_(sheet, value, label, col, startRow)) {
    throw new Error(label + " is invalid.");
  }
  return true;
}

function strictDate_(input, label, required) {
  const value = normalizeDate_(input, label, required);
  if (value === null) throw new Error(label + " is invalid.");
  return value;
}

function strictNumber_(input, label, defaultValue, allowZero) {
  const value = normalizeNumber_(input, label, defaultValue, allowZero);
  if (value === null) throw new Error(label + " is invalid.");
  return value;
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
  const sh = requireSheet_(SHEETS.items);
  const last = sh.getLastRow();
  if (last < 2) return null;
  const values = sh.getRange(2, 1, last - 1, 7).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0] || "").trim() === itemId) {
      return {
        itemName: values[i][1] || "",
        description: values[i][2] || "",
        rate: values[i][3] || 0,
        unitType: values[i][4] || "",
        taxRate: values[i][5] || 0,
      };
    }
  }
  return null;
}

function nextSortOrder_(sheet, invoiceId, excludeRow) {
  const last = sheet.getLastRow();
  if (last < 2) return 1;
  const values = sheet.getRange(2, 1, last - 1, 2).getValues();
  let max = 0;
  values.forEach((row, idx) => {
    const actualRow = idx + 2;
    if (actualRow === excludeRow) return;
    if (String(row[0] || "").trim() !== invoiceId) return;
    max = Math.max(max, Number(row[1]) || 0);
  });
  return max + 1;
}

function prepareInvoiceRow_(sheet, row) {
  copyRowFormat_(sheet, Math.max(4, row - 1), row, 15);
  applyFormulaMap_(sheet, row, invoiceFormulaMap_(row));
  if (!String(sheet.getRange(row, 1).getValue() || "").trim() && hasAnyValue_(sheet, row, [2, 3, 4, 5, 6, 7, 8, 9, 10])) {
    sheet.getRange(row, 1).setValue(nextId_(sheet, ID_PREFIX.invoices, 4));
  }
}

function prepareInvoiceLineRow_(sheet, row) {
  copyRowFormat_(sheet, Math.max(2, row - 1), row, 22);
  applyFormulaMap_(sheet, row, invoiceLineFormulaMap_(row));
  const invoiceId = String(sheet.getRange(row, 1).getValue() || "").trim();
  if (invoiceId && !String(sheet.getRange(row, 2).getValue() || "").trim()) {
    sheet.getRange(row, 2).setValue(nextSortOrder_(sheet, invoiceId, row));
  }
  const itemId = String(sheet.getRange(row, 3).getValue() || "").trim();
  if (!itemId) return;
  const item = itemDefaults_(itemId);
  if (!item) return;
  if (!String(sheet.getRange(row, 4).getValue() || "").trim()) sheet.getRange(row, 4).setValue(item.itemName || item.description || "");
  if (!String(sheet.getRange(row, 5).getValue() || "").trim()) sheet.getRange(row, 5).setValue(1);
  if (!String(sheet.getRange(row, 6).getValue() || "").trim()) sheet.getRange(row, 6).setValue(item.unitType);
  if (!String(sheet.getRange(row, 7).getValue() || "").trim()) sheet.getRange(row, 7).setValue(item.rate);
  if (!String(sheet.getRange(row, 9).getValue() || "").trim()) sheet.getRange(row, 9).setValue(item.taxRate);
}

function prepareSimpleEntryRow_(sheet, row, startRow, lastCol) {
  if (row < startRow) return;
  copyRowFormat_(sheet, Math.max(startRow, row - 1), row, lastCol);
}

function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const row = e.range.getRow();
  if (sheet.getName() === SHEETS.invoices && row >= 4) prepareInvoiceRow_(sheet, row);
  if (sheet.getName() === SHEETS.invoiceLines && row >= 2) prepareInvoiceLineRow_(sheet, row);
  if (sheet.getName() === SHEETS.clients && row >= 2) prepareSimpleEntryRow_(sheet, row, 2, 13);
  if (sheet.getName() === SHEETS.items && row >= 2) prepareSimpleEntryRow_(sheet, row, 2, 7);
  if (sheet.getName() === SHEETS.payments && row >= 2) prepareSimpleEntryRow_(sheet, row, 2, 7);
  if (sheet.getName() === SHEETS.followUps && row >= 2) prepareSimpleEntryRow_(sheet, row, 2, 9);
}

function createClient_(data) {
  const sh = requireSheet_(SHEETS.clients);
  const clientId = String(data.clientId || "").trim() || nextId_(sh, ID_PREFIX.clients, 2);
  if (existingValues_(sh, 1, 2).has(clientId)) throw new Error("ID already exists: " + clientId);
  if (!String(data.clientName || "").trim()) throw new Error("Client name is required.");
  const r = nextEmptyRow_(sh, 1, 2);
  prepareSimpleEntryRow_(sh, r, 2, 13);
  sh.getRange(r, 1, 1, 13).setValues([[
    clientId, String(data.clientName || "").trim(), String(data.contact || "").trim(), String(data.email || "").trim(),
    String(data.phone || "").trim(), "", "", "", "", "", "", String(data.notes || "").trim(),
    String(data.status || "Active").trim() || "Active"
  ]]);
  return "Client saved: " + clientId;
}

function createItem_(data) {
  const sh = requireSheet_(SHEETS.items);
  const itemId = String(data.itemId || "").trim() || nextId_(sh, ID_PREFIX.items, 2);
  if (existingValues_(sh, 1, 2).has(itemId)) throw new Error("ID already exists: " + itemId);
  if (!String(data.itemName || "").trim()) throw new Error("Item name is required.");
  const r = nextEmptyRow_(sh, 1, 2);
  prepareSimpleEntryRow_(sh, r, 2, 7);
  sh.getRange(r, 1, 1, 7).setValues([[
    itemId, String(data.itemName || "").trim(), String(data.descr || "").trim(),
    strictNumber_(data.rate, "Default rate", 0, true), String(data.unitType || "Hour").trim() || "Hour",
    strictNumber_(data.tax, "Default tax rate %", 0, true), String(data.status || "Active").trim() || "Active"
  ]]);
  return "Item saved: " + itemId;
}

function createInvoice_(data) {
  const sh = requireSheet_(SHEETS.invoices);
  const clientsSh = requireSheet_(SHEETS.clients);
  const invoiceId = String(data.invoiceId || "").trim() || nextId_(sh, ID_PREFIX.invoices, 4);
  if (existingValues_(sh, 1, 4).has(invoiceId)) throw new Error("ID already exists: " + invoiceId);
  strictExisting_(clientsSh, data.clientId, "ClientID", 1, 2);
  const r = nextEmptyRow_(sh, 1, 4);
  sh.getRange(r, 1, 1, 14).setValues([[
    invoiceId, String(data.docType || "Invoice").trim() || "Invoice", String(data.clientId || "").trim(),
    strictDate_(data.issueDate, "Issue date", true), "", strictDate_(data.dueDate, "Due date", false),
    String(data.terms || "Net 30").trim() || "Net 30", String(data.clientNote || "").trim(),
    String(data.internalNote || "").trim(), "", "", "", "", ""
  ]]);
  prepareInvoiceRow_(sh, r);
  return "Invoice saved: " + invoiceId;
}

function createInvoiceLine_(data) {
  const sh = requireSheet_(SHEETS.invoiceLines);
  const invoicesSh = requireSheet_(SHEETS.invoices);
  const itemsSh = requireSheet_(SHEETS.items);
  const invoiceId = String(data.invoiceId || "").trim();
  strictExisting_(invoicesSh, invoiceId, "InvoiceID", 1, 4);
  const itemId = String(data.itemId || "").trim();
  if (itemId) strictExisting_(itemsSh, itemId, "ItemID", 1, 2);
  const item = itemId ? itemDefaults_(itemId) : null;
  const suggestedSortOrder = nextSortOrder_(sh, invoiceId, -1);
  const descr = String(data.descr || (item ? (item.itemName || item.description || "") : "")).trim();
  if (!descr) throw new Error("Description is required.");
  const r = nextEmptyRow_(sh, 1, 2);
  sh.getRange(r, 1, 1, 9).setValues([[
    invoiceId,
    strictNumber_(data.sortOrder, "SortOrder", suggestedSortOrder, false),
    itemId,
    descr,
    strictNumber_(data.qty, "Quantity", 1, false),
    String(data.unitType || (item ? item.unitType : "Hour")).trim() || "Hour",
    strictNumber_(data.rate, "UnitRate", item ? item.rate : 0, true),
    strictNumber_(data.discount, "Discount %", 0, true),
    strictNumber_(data.tax, "Tax %", item ? item.taxRate : 0, true)
  ]]);
  prepareInvoiceLineRow_(sh, r);
  return "Invoice line saved for " + invoiceId;
}

function createPayment_(data) {
  const sh = requireSheet_(SHEETS.payments);
  const invoicesSh = requireSheet_(SHEETS.invoices);
  const paymentId = String(data.paymentId || "").trim() || nextId_(sh, ID_PREFIX.payments, 2);
  if (existingValues_(sh, 1, 2).has(paymentId)) throw new Error("ID already exists: " + paymentId);
  strictExisting_(invoicesSh, data.invoiceId, "InvoiceID", 1, 4);
  const r = nextEmptyRow_(sh, 1, 2);
  prepareSimpleEntryRow_(sh, r, 2, 7);
  sh.getRange(r, 1, 1, 7).setValues([[
    paymentId, String(data.invoiceId || "").trim(), strictDate_(data.paymentDate, "Payment date", true),
    strictNumber_(data.amount, "Amount", 0, false), String(data.method || "Bank Transfer").trim() || "Bank Transfer",
    String(data.reference || "").trim(), String(data.notes || "").trim()
  ]]);
  return "Payment saved: " + paymentId;
}

function createFollowUp_(data) {
  const sh = requireSheet_(SHEETS.followUps);
  const invoicesSh = requireSheet_(SHEETS.invoices);
  const id = String(data.id || "").trim() || nextId_(sh, ID_PREFIX.followUps, 2);
  if (existingValues_(sh, 1, 2).has(id)) throw new Error("ID already exists: " + id);
  strictExisting_(invoicesSh, data.invoiceId, "InvoiceID", 1, 4);
  const r = nextEmptyRow_(sh, 1, 2);
  prepareSimpleEntryRow_(sh, r, 2, 9);
  sh.getRange(r, 1, 1, 9).setValues([[
    id, String(data.invoiceId || "").trim(), strictDate_(data.followUpDate, "Follow-up date", true),
    String(data.channel || "Email").trim() || "Email", String(data.contacted || "").trim(), String(data.notes || "").trim(),
    String(data.outcome || "No Response").trim() || "No Response", strictDate_(data.nextDate, "Next follow-up date", false),
    String(data.resolved || "").trim() === "Yes" ? "Yes" : ""
  ]]);
  return "Follow-up saved: " + id;
}

function submitClientForm(data) { return createClient_(data || {}); }
function submitItemForm(data) { return createItem_(data || {}); }
function submitInvoiceForm(data) { return createInvoice_(data || {}); }
function submitInvoiceLineForm(data) { return createInvoiceLine_(data || {}); }
function submitPaymentForm(data) { return createPayment_(data || {}); }
function submitFollowUpForm(data) { return createFollowUp_(data || {}); }

function addClientPopup() {
  const ui = SpreadsheetApp.getUi();
  const sh = requireSheet_(SHEETS.clients);
  const clientId = promptId_(ui, "Add Client", "ClientID (e.g. CLT-006).", sh, ID_PREFIX.clients, 2);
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
  const sh = requireSheet_(SHEETS.items);
  const itemId = promptId_(ui, "Add Item", "ItemID (e.g. ITM-011).", sh, ID_PREFIX.items, 2);
  if (!itemId) return;
  const itemName = prompt_(ui, "Add Item", "Item name:");
  if (!itemName) return;
  const descr = prompt_(ui, "Add Item", "Description (optional):", "");
  const rate = normalizeNumber_(prompt_(ui, "Add Item", "Default rate:", "0"), "Default rate", 0, true);
  if (rate === null) return;
  const unit = prompt_(ui, "Add Item", "UnitType:", "Hour") || "Hour";
  const tax = normalizeNumber_(prompt_(ui, "Add Item", "Default tax rate %:", "0"), "Default tax rate %", 0, true);
  if (tax === null) return;
  const status = prompt_(ui, "Add Item", "Status (Active/Inactive):", "Active") || "Active";

  const r = nextEmptyRow_(sh, 1, 2);
  sh.getRange(r, 1, 1, 7).setValues([[itemId, itemName, descr, rate, unit, tax, status]]);
}

function addInvoicePopup() {
  const ui = SpreadsheetApp.getUi();
  const sh = requireSheet_(SHEETS.invoices);
  const clientsSh = requireSheet_(SHEETS.clients);
  const invoiceId = promptId_(ui, "Add Invoice", "InvoiceID (e.g. INV-008).", sh, ID_PREFIX.invoices, 4);
  if (!invoiceId) return;
  const docType = prompt_(ui, "Add Invoice", "DocType (Invoice/Estimate):", "Invoice") || "Invoice";
  const clientId = prompt_(ui, "Add Invoice", "ClientID (e.g. CLT-001):");
  if (!clientId) return;
  if (!requireExisting_(clientsSh, clientId, "ClientID", 1, 2)) return;
  const issueDate = normalizeDate_(prompt_(ui, "Add Invoice", "Issue date (YYYY-MM-DD):"), "Issue date", true);
  if (!issueDate) return;
  const dueDate = normalizeDate_(prompt_(ui, "Add Invoice", "Due date (YYYY-MM-DD, optional):", ""), "Due date", false);
  if (dueDate === null) return;
  const terms = prompt_(ui, "Add Invoice", "Payment terms:", "Net 30") || "Net 30";

  const r = nextEmptyRow_(sh, 1, 4);
  sh.getRange(r, 1, 1, 14).setValues([[
    invoiceId, docType, clientId, issueDate, "", dueDate, terms, "", "", "", "", "", "", ""
  ]]);
  prepareInvoiceRow_(sh, r);
}

function addInvoiceLinePopup() {
  const ui = SpreadsheetApp.getUi();
  const sh = requireSheet_(SHEETS.invoiceLines);
  const invoicesSh = requireSheet_(SHEETS.invoices);
  const itemsSh = requireSheet_(SHEETS.items);
  const invoiceId = prompt_(ui, "Add Invoice Line", "InvoiceID:");
  if (!invoiceId) return;
  if (!requireExisting_(invoicesSh, invoiceId, "InvoiceID", 1, 4)) return;
  const suggestedSortOrder = nextSortOrder_(sh, invoiceId, -1);
  const sortOrder = normalizeNumber_(prompt_(ui, "Add Invoice Line", "SortOrder (1,2,3...):", String(suggestedSortOrder)), "SortOrder", suggestedSortOrder, false);
  if (sortOrder === null) return;
  const qty = normalizeNumber_(prompt_(ui, "Add Invoice Line", "Quantity:", "1"), "Quantity", 1, false);
  if (qty === null) return;
  const discount = normalizeNumber_(prompt_(ui, "Add Invoice Line", "Discount %:", "0"), "Discount %", 0, true);
  if (discount === null) return;
  const itemId = prompt_(ui, "Add Invoice Line", "ItemID (optional):", "");
  if (itemId && !requireExisting_(itemsSh, itemId, "ItemID", 1, 2)) return;
  const item = itemId ? itemDefaults_(itemId) : null;
  const descrDefault = item ? (item.itemName || item.description || "") : "";
  const descr = prompt_(ui, "Add Invoice Line", "Description:", descrDefault);
  if (!descr) return;
  const unitType = item ? item.unitType : (prompt_(ui, "Add Invoice Line", "UnitType:", "Hour") || "Hour");
  const rate = item ? item.rate : normalizeNumber_(prompt_(ui, "Add Invoice Line", "UnitRate:", "0"), "UnitRate", 0, true);
  if (rate === null) return;
  const tax = item ? item.taxRate : normalizeNumber_(prompt_(ui, "Add Invoice Line", "Tax %:", "0"), "Tax %", 0, true);
  if (tax === null) return;

  const r = nextEmptyRow_(sh, 1, 2);
  sh.getRange(r, 1, 1, 9).setValues([[
    invoiceId, sortOrder, itemId, descr, qty, unitType, rate, discount, tax
  ]]);
  prepareInvoiceLineRow_(sh, r);
}

function addPaymentPopup() {
  const ui = SpreadsheetApp.getUi();
  const sh = requireSheet_(SHEETS.payments);
  const invoicesSh = requireSheet_(SHEETS.invoices);
  const paymentId = promptId_(ui, "Add Payment", "PaymentID (e.g. PAY-005).", sh, ID_PREFIX.payments, 2);
  if (!paymentId) return;
  const invoiceId = prompt_(ui, "Add Payment", "InvoiceID:");
  if (!invoiceId) return;
  if (!requireExisting_(invoicesSh, invoiceId, "InvoiceID", 1, 4)) return;
  const pDate = normalizeDate_(prompt_(ui, "Add Payment", "Payment date (YYYY-MM-DD):"), "Payment date", true);
  if (!pDate) return;
  const amount = normalizeNumber_(prompt_(ui, "Add Payment", "Amount:", "0"), "Amount", 0, false);
  if (amount === null) return;
  const method = prompt_(ui, "Add Payment", "Method:", "Bank Transfer") || "Bank Transfer";
  const ref = prompt_(ui, "Add Payment", "Reference (optional):", "");

  const r = nextEmptyRow_(sh, 1, 2);
  sh.getRange(r, 1, 1, 7).setValues([[paymentId, invoiceId, pDate, amount, method, ref, ""]]);
}

function addFollowUpPopup() {
  const ui = SpreadsheetApp.getUi();
  const sh = requireSheet_(SHEETS.followUps);
  const invoicesSh = requireSheet_(SHEETS.invoices);
  const id = promptId_(ui, "Add Follow-up", "FollowUpID (e.g. FU-009).", sh, ID_PREFIX.followUps, 2);
  if (!id) return;
  const invoiceId = prompt_(ui, "Add Follow-up", "InvoiceID:");
  if (!invoiceId) return;
  if (!requireExisting_(invoicesSh, invoiceId, "InvoiceID", 1, 4)) return;
  const fDate = normalizeDate_(prompt_(ui, "Add Follow-up", "Follow-up date (YYYY-MM-DD):"), "Follow-up date", true);
  if (!fDate) return;
  const channel = prompt_(ui, "Add Follow-up", "Channel:", "Email") || "Email";
  const contacted = prompt_(ui, "Add Follow-up", "Contacted person (optional):", "");
  const notes = prompt_(ui, "Add Follow-up", "Notes (optional):", "");
  const outcome = prompt_(ui, "Add Follow-up", "Outcome:", "No Response") || "No Response";
  const nextDate = normalizeDate_(prompt_(ui, "Add Follow-up", "Next follow-up date (optional):", ""), "Next follow-up date", false);
  if (nextDate === null) return;
  const resolved = prompt_(ui, "Add Follow-up", "Resolved? (Yes/blank):", "");

  const r = nextEmptyRow_(sh, 1, 2);
  sh.getRange(r, 1, 1, 9).setValues([[
    id, invoiceId, fDate, channel, contacted, notes, outcome, nextDate, resolved === "Yes" ? "Yes" : ""
  ]]);
}
