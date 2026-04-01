# Formula Specification — FreelanceFlow Invoice & CRM System

## Conventions

- All formulas use structured table references (Excel Table syntax: `TableName[ColumnName]`).
- `[@ColumnName]` refers to the current row's value within the same table.
- Google Sheets equivalent is shown where syntax differs.
- DERIVED columns are formula-only — cells must be locked/protected.
- Manual-input columns must never contain formulas.

---

## Invoice_Lines — Line Calculation Formulas

These five formulas appear in every row of the Invoice_Lines table.

### LineSubtotal
```
= [@Quantity] * [@UnitRate]
```
Gross amount before any discount or tax.

### LineDiscount
```
= [@LineSubtotal] * ([@DiscountPct] / 100)
```
Returns 0 when DiscountPct is 0 or blank.  
Handle blank: `= [@LineSubtotal] * (IF([@DiscountPct]="", 0, [@DiscountPct]) / 100)`

### LineTaxBase
```
= [@LineSubtotal] - [@LineDiscount]
```
The amount that tax is calculated on. Discount is applied before tax.

### LineTax
```
= [@LineTaxBase] * ([@TaxRate] / 100)
```
Returns 0 when TaxRate is 0 or blank.  
Handle blank: `= [@LineTaxBase] * (IF([@TaxRate]="", 0, [@TaxRate]) / 100)`

### LineTotal
```
= [@LineTaxBase] + [@LineTax]
```
Final billable amount for this line. This is what rolls up to InvoiceTotal.

**Note on external references:** LineSubtotal, LineDiscount, LineTaxBase, and LineTax are internal-only columns. No other table or formula reads them. Only LineTotal is consumed externally — by the SUMIF on Invoices.InvoiceTotal.

---

## Invoices — Aggregate Formulas

These three formulas appear in every row of the Invoices table.  
They reference other tables via SUMIF.

### InvoiceTotal
Sum all LineTotal values belonging to this invoice.

**Excel / Google Sheets:**
```
= SUMIF(Invoice_Lines[InvoiceID], [@InvoiceID], Invoice_Lines[LineTotal])
```

### TotalPaid
Sum all payment amounts recorded against this invoice.

**Excel / Google Sheets:**
```
= SUMIF(Payments[InvoiceID], [@InvoiceID], Payments[Amount])
```

### BalanceDue
```
= [@InvoiceTotal] - [@TotalPaid]
```

---

## Invoices — InvoiceStatus Derived Formula

This is the most complex formula in the system. It encodes the full status lifecycle.

### Status priority chain:
1. Void — manual override via VoidFlag
2. Paid — balance fully cleared
3. Partial — some payment made, balance remains
4. Overdue — sent to client, due date passed, unpaid (Invoices only, not Estimates)
5. Sent — sent to client, not yet due or due date not set
6. Draft — not yet sent

### Excel formula (nested IFs):
```
= IF([@VoidFlag]="Yes", "Void",
    IF(AND([@InvoiceTotal]>0, [@BalanceDue]<=0), "Paid",
      IF(AND([@TotalPaid]>0, [@BalanceDue]>0), "Partial",
        IF(AND([@DocType]="Invoice", [@SendDate]<>"", [@DueDate]<>"", [@DueDate]<TODAY()), "Overdue",
          IF([@SendDate]<>"", "Sent",
            "Draft")))))
```

### Google Sheets (IFS — cleaner):
```
= IFS(
    [@VoidFlag]="Yes",                                                          "Void",
    AND([@InvoiceTotal]>0, [@BalanceDue]<=0),                                   "Paid",
    AND([@TotalPaid]>0, [@BalanceDue]>0),                                       "Partial",
    AND([@DocType]="Invoice", [@SendDate]<>"", [@DueDate]<>"", [@DueDate]<TODAY()), "Overdue",
    [@SendDate]<>"",                                                             "Sent",
    TRUE,                                                                        "Draft"
  )
```

**Notes:**
- Estimates never become Overdue — the DocType="Invoice" guard prevents it.
- An invoice with InvoiceTotal=0 and no payments will not show as Paid.
- VoidFlag="Yes" wins over all other conditions — the only hard manual override.

---

## Dashboard — Summary Formulas

The Dashboard sheet contains no manual input. All cells are derived.

### Count of open invoices (Sent + Partial + Overdue)
```
= COUNTIFS(Invoices[InvoiceStatus], "Sent")
  + COUNTIFS(Invoices[InvoiceStatus], "Partial")
  + COUNTIFS(Invoices[InvoiceStatus], "Overdue")
```

### Total outstanding balance (unpaid invoices)
```
= SUMPRODUCT(
    (Invoices[InvoiceStatus]<>"Paid") *
    (Invoices[InvoiceStatus]<>"Void") *
    (Invoices[InvoiceStatus]<>"Draft") *
    Invoices[BalanceDue]
  )
```

### Total collected this month
```
= SUMPRODUCT(
    (MONTH(Payments[PaymentDate])=MONTH(TODAY())) *
    (YEAR(Payments[PaymentDate])=YEAR(TODAY())) *
    Payments[Amount]
  )
```

### Overdue invoice count
```
= COUNTIF(Invoices[InvoiceStatus], "Overdue")
```

### Overdue total balance
```
= SUMIF(Invoices[InvoiceStatus], "Overdue", Invoices[BalanceDue])
```

### Follow-ups due today or past due (unresolved)
```
= COUNTIFS(
    FollowUps[NextFollowUpDate], "<="&TODAY(),
    FollowUps[ResolvedFlag], "<>Yes"
  )
```
**Why `<>Yes` not `="No"`:** ResolvedFlag defaults to blank. A blank cell does not equal "No", so `="No"` would silently exclude all open rows where the user left the field empty. Testing for `<>Yes` correctly captures both blank and explicit "No".

### Count of active clients with invoices in period
```
= COUNTA(UNIQUE(FILTER(Invoices[ClientID], Invoices[IssueDate]>=DATE(YEAR(TODAY()),1,1))))
```
*Google Sheets / Excel 365 only. For older Excel, use SUMPRODUCT with a helper column.*

---

## Print Sheets — Lookup Formulas

These appear in Invoice_Print and Estimate_Print. They read from source tables — never written to.

### Pull client name onto print sheet (given InvoiceID in a named cell `PrintInvoiceID`)
```
= XLOOKUP(PrintInvoiceID, Invoices[InvoiceID], Invoices[ClientID])
  → then:
= XLOOKUP(above_result, Clients[ClientID], Clients[ClientName])
```

Or combined:
```
= XLOOKUP(
    XLOOKUP(PrintInvoiceID, Invoices[InvoiceID], Invoices[ClientID]),
    Clients[ClientID], Clients[ClientName]
  )
```

**Fallback for Excel 2016 and older (VLOOKUP):**
```
= VLOOKUP(
    VLOOKUP(PrintInvoiceID, Invoices[[InvoiceID]:[ClientID]], 2, 0),
    Clients[[ClientID]:[ClientName]], 2, 0
  )
```

### Pull invoice lines for print — sorted by SortOrder

FILTER alone returns rows in table storage order, not SortOrder sequence. Always wrap with SORT/SORTBY.

**Google Sheets (SORT + FILTER):**
```
= SORT(
    FILTER(
      Invoice_Lines[[SortOrder]:[LineTotal]],
      Invoice_Lines[InvoiceID] = print_invoice_id
    ),
    1, TRUE
  )
```
The `1` refers to the first column of the filtered result (SortOrder). Ascending sort (TRUE).  
If SortOrder should not appear on the printed page, hide column A of the output range.

**Excel 365 (SORTBY + FILTER):**
```
= SORTBY(
    FILTER(
      Invoice_Lines[[SortOrder]:[LineTotal]],
      Invoice_Lines[InvoiceID] = print_invoice_id
    ),
    FILTER(Invoice_Lines[SortOrder], Invoice_Lines[InvoiceID] = print_invoice_id),
    1
  )
```

**Excel pre-365 / compatibility fallback:**  
Use a helper table approach: copy lines to a staging area sorted by SortOrder using a manual sort, or use SMALL()+INDEX() to extract lines in order. Document this limitation in ReadMe.

**Critical:** Never use unsorted FILTER for print output. Out-of-order rows silently produce misprinted invoices.

---

## Settings — Helper Formulas (Print Sheets Only)

These are display-only lookups used in print sheet headers.

### Pull business name:
```
= VLOOKUP("BusinessName", Settings[Key:Value], 2, 0)
```

### Format a currency amount for display

CurrencySymbol is always prepended as a string — it is never embedded in the TEXT format pattern.  
All amounts are stored as plain numbers. The symbol is display-only.

```
= VLOOKUP("CurrencySymbol", Settings[[Key]:[Value]], 2, 0) & TEXT(amount, "#,##0.00")
```

Concrete example for BalanceDue on a print sheet:
```
= VLOOKUP("CurrencySymbol", Settings[[Key]:[Value]], 2, 0) & TEXT([@BalanceDue], "#,##0.00")
```

**Locale note:** The `#,##0.00` format pattern uses the user's system locale for thousands and decimal separators automatically. No locale-specific adjustments are needed in the format string.

**V1 constraint:** CurrencySymbol is a prefix only. Suffix currencies (e.g. "kr" in Scandinavian usage) are not supported in v1. The user may type any symbol; it will always appear before the number.

---

## Document Numbering — Helper Cell Formula

A single read-only helper cell at the top of the Invoices sheet shows the next available InvoiceID.  
The user copies this value, pastes it as plain text into the InvoiceID column, then manually increments `NextInvoiceNumber` in Settings.

### Next Invoice ID display cell (read-only, not part of the Invoices table):
```
= "INV-" & TEXT(VLOOKUP("NextInvoiceNumber", Settings[[Key]:[Value]], 2, 0), "000")
```

Example output: `INV-043`

**Rules:**
- This cell is locked. The user reads from it; they never type into it.
- After creating a new invoice row, the user opens Settings and increments `NextInvoiceNumber` by 1.
- The formula extends naturally beyond 999 (INV-1000 is valid text — zero-padding only applies up to 3 digits by convention; the ID is not truncated).
- `NextInvoiceNumber` covers invoices only. ClientIDs, ItemIDs, PaymentIDs, and FollowUpIDs are entered manually without a helper. Those entities are created infrequently enough that manual entry is acceptable.
- Estimates use the same INV- sequence and the same `NextInvoiceNumber` counter. There is no separate EST- prefix. An Estimate is an Invoice document with DocType = Estimate.

---

## Formula Maintenance Notes

1. **All SUMIF references** — If the table name changes, update all SUMIF/SUMPRODUCT references.
2. **TODAY() in status formulas** — This recalculates on every file open. Status will change automatically as due dates pass.
3. **Blank-handling** — All formulas that reference DiscountPct or TaxRate must handle blank cells as 0.
4. **InvoiceTotal=0 edge case** — A newly created invoice with no lines yet will show BalanceDue=0 and could falsely show as Paid. The `[@InvoiceTotal]>0` guard in the status formula prevents this.
5. **Estimate_Print** — Estimates share the Invoice_Lines table. The same line formulas apply. The print layout suppresses payment/balance fields when DocType = Estimate.
