# Release Checklist — FreelanceFlow Invoice & CRM System

Use this checklist before publishing any version. Every item must be checked before a version is considered complete.

---

## 1. Data Model Integrity

- [ ] Every table has a primary key column (ClientID, InvoiceID, etc.)
- [ ] All ID columns use correct prefix format (CLT-001, INV-001, etc.)
- [ ] No ID value is duplicated within its table
- [ ] All FK columns reference a valid record in the parent table
- [ ] No business data appears in more than one source table
- [ ] Invoice_Lines.InvoiceID matches a real InvoiceID on every row
- [ ] Payments.InvoiceID matches a real InvoiceID on every row
- [ ] FollowUps.InvoiceID matches a real InvoiceID on every row

## 2. Formula Correctness

- [ ] LineSubtotal = Quantity × UnitRate (spot-check 3 rows)
- [ ] LineDiscount = LineSubtotal × (DiscountPct / 100); returns 0 when DiscountPct is blank
- [ ] LineTaxBase = LineSubtotal - LineDiscount
- [ ] LineTax = LineTaxBase × (TaxRate / 100); returns 0 when TaxRate is blank
- [ ] LineTotal = LineTaxBase + LineTax
- [ ] InvoiceTotal = SUMIF across Invoice_Lines (test with 0, 1, and 3 lines)
- [ ] TotalPaid = SUMIF across Payments (test with 0, 1, and 2 payments)
- [ ] BalanceDue = InvoiceTotal - TotalPaid
- [ ] InvoiceStatus = "Draft" when SendDate is blank and no payments
- [ ] InvoiceStatus = "Sent" when SendDate is set and DueDate is in the future
- [ ] InvoiceStatus = "Overdue" when SendDate is set, DueDate is in the past, TotalPaid = 0
- [ ] InvoiceStatus = "Partial" when TotalPaid > 0 and BalanceDue > 0
- [ ] InvoiceStatus = "Paid" when BalanceDue <= 0 and InvoiceTotal > 0
- [ ] InvoiceStatus = "Void" when VoidFlag = "Yes" (overrides all other states)
- [ ] Estimate rows never show "Overdue" status
- [ ] Dashboard totals match manual cross-check against source tables
- [ ] FollowUp due-today count on Dashboard matches manual count
- [ ] ReadMe contains a note that Dashboard UNIQUE/FILTER formulas require Excel 365 or Google Sheets; older Excel needs the SUMPRODUCT alternative

## 3. Data Validation

- [ ] Clients.ActiveStatus only accepts "Active" or "Inactive"
- [ ] Items.UnitType only accepts values from the UnitType validation list
- [ ] Items.ActiveStatus only accepts "Active" or "Inactive"
- [ ] Invoices.DocType only accepts "Invoice" or "Estimate"
- [ ] Invoices.VoidFlag only accepts "Yes" or "No"
- [ ] Invoices.ClientID dropdown shows only active clients
- [ ] Invoice_Lines.UnitType dropdown matches Items.UnitType options
- [ ] Invoice_Lines.ItemID dropdown shows only active items (and allows blank)
- [ ] Payments.PaymentType only accepts values from the PaymentType list
- [ ] Payments.PaymentMethod only accepts values from the PaymentMethod list
- [ ] FollowUps.Channel only accepts values from the Channel list
- [ ] FollowUps.Outcome only accepts values from the Outcome list
- [ ] FollowUps.ResolvedFlag only accepts "Yes" or "No"
- [ ] All date fields reject non-date input

## 4. Cell Protection

- [ ] All derived/formula cells are locked
- [ ] All header rows are locked
- [ ] Dashboard sheet is fully locked
- [ ] Invoice_Print sheet is fully locked except PrintInvoiceID cell
- [ ] Estimate_Print sheet is fully locked except print ID cell
- [ ] Settings key column is locked
- [ ] Sheet protection password is documented in ReadMe
- [ ] Unlocking with password works and allows input cell editing

## 5. Print Sheets

- [ ] Invoice_Print loads correctly when a valid InvoiceID is entered
- [ ] Invoice_Print shows a placeholder message when ID cell is empty
- [ ] All client fields populate from Clients table (not manually entered)
- [ ] All line items appear in SortOrder sequence
- [ ] InvoiceTotal, TotalPaid, BalanceDue display correctly
- [ ] Business name and address pull from Settings
- [ ] Print area is correctly defined (no extra rows/columns printed)
- [ ] Gridlines and row/column headers are hidden in print preview
- [ ] Estimate_Print suppresses payment/balance section (DocType=Estimate)
- [ ] Both print sheets fit on one page (or break cleanly across pages for long invoices)

## 6. Sample Data

- [ ] At least 3 sample clients are present in Clients sheet
- [ ] At least 4 sample items are present in Items sheet
- [ ] At least 4 sample invoices are present (covering: Draft, Sent, Partial/Overdue, Paid)
- [ ] At least 1 invoice has multiple payment rows in Payments
- [ ] At least 1 invoice has multiple follow-up rows in FollowUps
- [ ] At least 1 Estimate (DocType=Estimate) is present
- [ ] Sample data passes all validation rules above
- [ ] All sample IDs follow the correct format

## 7. ReadMe

- [ ] Quick Start section is present and accurate
- [ ] Sheet guide lists all 11 sheets with descriptions
- [ ] Color key is present and matches actual cell colors
- [ ] Protection password is documented
- [ ] FAQ section has at least 5 questions answered
- [ ] Workflow diagram or step description is present

## 8. Settings Sheet

- [ ] All 16 Settings keys are present
- [ ] Default values are filled in (not blank)
- [ ] CurrencySymbol = "$" by default
- [ ] DefaultTaxRate = 0 by default
- [ ] DateFormat has a valid example value

## 9. File Hygiene

- [ ] No debug formulas left in cells (e.g. =TRUE, =1+1)
- [ ] No placeholder text left in cells (e.g. "TODO", "FIXME", "xxx")
- [ ] All sheets are visible (none accidentally hidden except intentional hidden helper sheets)
- [ ] File opens without errors or warnings
- [ ] File opens without broken links or missing external references
- [ ] File size is under 2MB (no embedded images beyond a simple logo placeholder)
- [ ] The active sheet on open is ReadMe
- [ ] Zoom level on ReadMe is set to 100%

## 10. Etsy Listing Readiness

- [ ] Product has a clear name (FreelanceFlow or chosen brand name)
- [ ] Version number is in ReadMe (e.g. v1.0)
- [ ] Feature summary is written (for Etsy description)
- [ ] Screenshots of Dashboard, Invoice_Print, and Clients sheets are taken
- [ ] Changelog entry is written for v1.0
- [ ] File is saved in both .xlsx and .ods formats (for Google Sheets import compatibility)
- [ ] File has been tested in both Excel and Google Sheets

---

## Sign-Off

| Item              | Owner    | Status   | Date       |
|-------------------|----------|----------|------------|
| Data model review |          |          |            |
| Formula testing   |          |          |            |
| UX review         |          |          |            |
| Sample data check |          |          |            |
| Print sheet test  |          |          |            |
| Etsy prep         |          |          |            |
