# Data Model — FreelanceFlow Invoice & CRM System

## Overview

This document defines every entity, field, data type, and relationship in the system.  
Source-of-truth sheets: Settings, Clients, Items, Invoices, Invoice_Lines, Payments, FollowUps.  
Render-only sheets: Dashboard, Invoice_Print, Estimate_Print, ReadMe.

---

## ID Conventions

| Entity        | Format       | Example      |
|---------------|--------------|--------------|
| Client        | CLT-001      | CLT-007      |
| Item          | ITM-001      | ITM-003      |
| Invoice       | INV-001      | INV-042      |
| Payment       | PAY-001      | PAY-018      |
| FollowUp      | FU-001       | FU-009       |

IDs are manually entered or auto-generated via a helper formula. They must never be reused, even after deletion.

---

## Entity: Settings

Single key-value table. One row per setting. No IDs needed.

| Key                  | Example Value        | Notes                                      |
|----------------------|----------------------|--------------------------------------------|
| BusinessName         | Studio Volta         | Appears on all print sheets                |
| BusinessTagline      | Design & Consulting  | Optional subtitle on print                 |
| AddressLine1         | 12 Maple Street      |                                            |
| AddressLine2         | Suite 4B             | Optional                                   |
| City                 | Portland             |                                            |
| State                | OR                   |                                            |
| PostalCode           | 97201                |                                            |
| Country              | USA                  |                                            |
| Email                | hello@studiovolta.co |                                            |
| Phone                | 503-555-0142         |                                            |
| CurrencySymbol       | $                    | Display prefix only. Never affects calculations. V1: prefix position only; suffix currencies not supported. |
| DateFormat           | MM/DD/YYYY           | MM/DD/YYYY or DD/MM/YYYY                   |
| TaxLabel             | Sales Tax            | e.g. VAT, GST, HST, Sales Tax              |
| DefaultTaxRate       | 0                    | Percentage (0–100); 0 = tax-exempt default |
| DefaultPaymentTerms  | Net 30               | Label only; DueDate is the true due date   |
| NextInvoiceNumber    | 43                   | Counter for invoice ID generation. Increment manually after each new invoice or estimate. |

**Rules:**
- No formulas in Settings except display helpers on print sheets.
- NextInvoiceNumber is the only field that changes regularly.
- NextInvoiceNumber applies to invoices and estimates only (they share one sequence). ClientIDs, ItemIDs, PaymentIDs, and FollowUpIDs are entered manually without a counter.
- A helper cell on the Invoices sheet displays the formatted next ID: `"INV-" & TEXT(NextInvoiceNumber, "000")`. See formula_spec.md for the exact formula.

---

## Entity: Clients

One row per client. Master record for all customer data.

| Column        | Type    | Required | Notes                                    |
|---------------|---------|----------|------------------------------------------|
| ClientID      | Text    | Yes      | Format: CLT-001. Unique, never reused.   |
| ClientName    | Text    | Yes      | Company or individual name               |
| ContactName   | Text    | No       | Primary contact person                   |
| Email         | Text    | No       | Used for follow-up tracking              |
| Phone         | Text    | No       |                                          |
| AddressLine1  | Text    | No       | Billing/mailing address                  |
| AddressLine2  | Text    | No       |                                          |
| City          | Text    | No       |                                          |
| State         | Text    | No       |                                          |
| PostalCode    | Text    | No       |                                          |
| Country       | Text    | No       |                                          |
| Notes         | Text    | No       | Internal notes only; not printed         |
| ActiveStatus  | List    | Yes      | Active / Inactive. Manual. Default: Active |

**Rules:**
- ClientID is the only FK used in Invoices.
- All client address fields are pulled via VLOOKUP/XLOOKUP into print sheets.
- Inactive clients are hidden from dropdowns but their historical records are preserved.

---

## Entity: Items

One row per product or service. Provides default values for Invoice_Lines.

| Column          | Type    | Required | Notes                                          |
|-----------------|---------|----------|------------------------------------------------|
| ItemID          | Text    | Yes      | Format: ITM-001. Unique, never reused.         |
| ItemName        | Text    | Yes      | Short display name                             |
| Description     | Text    | No       | Default line description; can be overridden    |
| DefaultRate     | Number  | Yes      | Default unit price                             |
| UnitType        | List    | Yes      | Hour / Day / Project / Item / Word / Page / Other |
| DefaultTaxRate  | Number  | No       | Overrides Settings.DefaultTaxRate for this item |
| ActiveStatus    | List    | Yes      | Active / Inactive. Default: Active             |

**Rules:**
- Items are optional on Invoice_Lines. A line can be a custom free-text entry.
- DefaultRate and Description are copied into Invoice_Lines at entry time (not live-linked).
- Changing an item's DefaultRate does not retroactively change existing invoices.

---

## Entity: Invoices

One row per invoice or estimate. Document-level data only.

| Column          | Type    | Required | Derived | Notes                                                        |
|-----------------|---------|----------|---------|--------------------------------------------------------------|
| InvoiceID       | Text    | Yes      | No      | Format: INV-001. Unique, never reused.                       |
| DocType         | List    | Yes      | No      | Invoice / Estimate                                           |
| ClientID        | Text    | Yes      | No      | FK → Clients.ClientID                                        |
| IssueDate       | Date    | Yes      | No      | Date document was created                                    |
| SendDate        | Date    | No       | No      | Date document was sent to client. Blank = not yet sent.      |
| DueDate         | Date    | No       | No      | Payment due date. Required for Invoice type.                 |
| PaymentTerms    | Text    | No       | No      | Label only (e.g. "Net 30"). Does not calculate DueDate.      |
| ClientNote      | Text    | No       | No      | Visible on printed invoice. e.g. "Thank you for your business." |
| InternalNote    | Text    | No       | No      | Internal only. Not printed.                                  |
| VoidFlag        | List    | No       | No      | Leave blank (= not voided) or enter Yes to void. Only manual override in the system. |
| InvoiceTotal    | Number  | Yes      | Yes     | SUMIF(Invoice_Lines[LineTotal], InvoiceID)                   |
| TotalPaid       | Number  | Yes      | Yes     | SUMIF(Payments[Amount], InvoiceID)                           |
| BalanceDue      | Number  | Yes      | Yes     | InvoiceTotal - TotalPaid                                     |
| InvoiceStatus   | Text    | Yes      | Yes     | Draft / Sent / Partial / Paid / Overdue / Void (see rules)   |

**InvoiceStatus derivation logic (priority order):**

1. If VoidFlag = "Yes" → **Void**
2. Else if BalanceDue <= 0 AND InvoiceTotal > 0 → **Paid**
3. Else if TotalPaid > 0 AND BalanceDue > 0 → **Partial**
4. Else if DocType = "Invoice" AND SendDate ≠ blank AND DueDate ≠ blank AND DueDate < TODAY() → **Overdue**
5. Else if SendDate ≠ blank → **Sent**
6. Else → **Draft**

**Design decisions — record these explicitly:**

- **Partial takes priority over Overdue.** An invoice with TotalPaid > 0 always shows "Partial" even if its DueDate is in the past. This is intentional: a partial payment is more actionable information than the overdue flag. The Dashboard can show both conditions simultaneously if needed (filter for Partial where DueDate < TODAY()).
- **Sent invoice with no DueDate stays "Sent" permanently.** Step 4 requires DueDate ≠ blank. A sent Invoice with no DueDate will never become Overdue — it will remain "Sent" until paid or voided. This is correct. You cannot be overdue without a due date.
- **Estimates cannot become Overdue.** The DocType = "Invoice" guard in step 4 prevents it. An Estimate can only be Draft, Sent, Partial, Paid, or Void — never Overdue.
- **Estimates can receive payments.** Nothing prevents a user from adding a Payment row for an Estimate's InvoiceID. If they do, the Estimate will advance to "Partial" or "Paid." This is an out-of-scope user action and is not prevented. It is not considered a system error.
- **Overpayment:** If TotalPaid > InvoiceTotal, BalanceDue becomes negative. The Paid condition (`BalanceDue <= 0`) still fires correctly. Status shows "Paid."

**Rules:**
- InvoiceTotal, TotalPaid, BalanceDue, InvoiceStatus are all derived — never manually entered.
- VoidFlag = "Yes" is the only way to override the derived status chain.
- All other status changes are automatic and recalculate on every file open.

---

## Entity: Invoice_Lines

One row per line item on an invoice. Pricing is stored here; not on Invoices.

**Primary key:** Composite — (InvoiceID, SortOrder). No single-column primary key exists on this table. The combination of InvoiceID + SortOrder must be unique within the table.

| Column        | Type    | Required | Derived | Notes                                                     |
|---------------|---------|----------|---------|-----------------------------------------------------------|
| InvoiceID     | Text    | Yes      | No      | FK → Invoices.InvoiceID                                   |
| SortOrder     | Number  | Yes      | No      | Controls line display order on print (1, 2, 3…)           |
| ItemID        | Text    | No       | No      | FK → Items.ItemID. Optional — blank for custom lines.     |
| Description   | Text    | Yes      | No      | Line description. Copy from Item or enter custom.         |
| Quantity      | Number  | Yes      | No      | Can be decimal (e.g. 2.5 hours)                           |
| UnitType      | List    | Yes      | No      | Hour / Day / Project / Item / Word / Page / Other         |
| UnitRate      | Number  | Yes      | No      | Price per unit                                            |
| DiscountPct   | Number  | No       | No      | Percentage discount 0–100. Default: 0                     |
| TaxRate       | Number  | No       | No      | Percentage tax 0–100. Copied from Item or Settings.       |
| LineSubtotal  | Number  | Yes      | Yes     | Quantity × UnitRate                                       |
| LineDiscount  | Number  | Yes      | Yes     | LineSubtotal × (DiscountPct / 100)                        |
| LineTaxBase   | Number  | Yes      | Yes     | LineSubtotal - LineDiscount                               |
| LineTax       | Number  | Yes      | Yes     | LineTaxBase × (TaxRate / 100)                             |
| LineTotal     | Number  | Yes      | Yes     | LineTaxBase + LineTax                                     |

**Rules:**
- SortOrder must be unique per InvoiceID. No two lines on the same invoice may share a SortOrder value. Uniqueness is not enforced by formula — it is the user's responsibility.
- SortOrder is a positive integer. Gaps are allowed (1, 5, 10 is valid as well as 1, 2, 3). Convention is 1-based sequential, but any distinct positive integers work.
- The print sheet must sort lines by SortOrder explicitly. FILTER alone returns rows in table entry order, not SortOrder sequence. See formula_spec.md for the correct SORT(FILTER()) approach.
- All five derived columns (LineSubtotal through LineTotal) are formula-only — never manually entered.
- Discount applies before tax. Tax is always calculated on the discounted amount.
- **Only LineTotal is referenced externally.** LineSubtotal, LineDiscount, LineTaxBase, and LineTax are internal calculation columns used for transparency. The SUMIF on Invoices.InvoiceTotal reads LineTotal only.

---

## Entity: Payments

One row per payment event. Supports multiple partial payments per invoice.

| Column         | Type    | Required | Notes                                                          |
|----------------|---------|----------|----------------------------------------------------------------|
| PaymentID      | Text    | Yes      | Format: PAY-001. Unique, never reused.                         |
| InvoiceID      | Text    | Yes      | FK → Invoices.InvoiceID                                        |
| PaymentDate    | Date    | Yes      | Date payment was received                                      |
| Amount         | Number  | Yes      | Amount received in this payment event                          |
| PaymentMethod  | List    | Yes      | Cash / Bank Transfer / Card / PayPal / Stripe / Check / Other  |
| Reference      | Text    | No       | Check number, transaction ID, receipt number, etc.             |
| Notes          | Text    | No       | Internal notes about this payment                              |

**Rules:**
- A single invoice can have unlimited payment rows.
- TotalPaid on Invoices is always the live SUMIF — editing here instantly updates invoice status.
- Whether a payment is a deposit, partial, or final is visible from BalanceDue — no separate label needed.
- Deposits recorded before an invoice is created should reference the eventual InvoiceID once it exists.

---

## Entity: FollowUps

One row per follow-up or collection event. Manual tracking log.

| Column           | Type    | Required | Notes                                                            |
|------------------|---------|----------|------------------------------------------------------------------|
| FollowUpID       | Text    | Yes      | Format: FU-001. Unique, never reused.                            |
| InvoiceID        | Text    | Yes      | FK → Invoices.InvoiceID                                          |
| FollowUpDate     | Date    | Yes      | Date the follow-up was performed                                 |
| Channel          | List    | Yes      | Email / Phone / SMS / Letter / In-Person                         |
| ContactedPerson  | Text    | No       | Name of person contacted (may differ from ClientName)            |
| Notes            | Text    | No       | What was communicated or agreed                                  |
| Outcome          | List    | Yes      | No Response / Promise to Pay / Disputed / Payment Received / Other |
| NextFollowUpDate | Date    | No       | When to follow up again. Drives Dashboard reminders.             |
| ResolvedFlag     | List    | No       | Leave blank (= open) or enter Yes to mark resolved.              |

**Rules:**
- Multiple FollowUp rows per invoice are expected and normal.
- ResolvedFlag = Yes removes the row from open-items views but does not delete it.
- NextFollowUpDate is the only forward-looking field in the system.
- Dashboard highlights rows where NextFollowUpDate <= TODAY() and ResolvedFlag = No.

---

## Relationships Summary

```
Settings         (no FK)
Clients          (no FK)
Items            (no FK)
Invoices         → Clients.ClientID
Invoice_Lines    → Invoices.InvoiceID, Items.ItemID (optional)
Payments         → Invoices.InvoiceID
FollowUps        → Invoices.InvoiceID
```

All FK references are text-match based (no relational enforcement in spreadsheet).  
Validation dropdowns enforce referential integrity at entry time.

---

## What Is Never Stored Twice

| Truth                    | Source Table   | Never in…                          |
|--------------------------|----------------|------------------------------------|
| Client address           | Clients        | Invoices, Invoice_Print            |
| Item default rate        | Items          | Invoices                           |
| Invoice total            | Invoice_Lines  | Manual entry on Invoices           |
| Amount paid              | Payments       | Manual entry on Invoices           |
| Invoice status           | Derived        | Manual entry on Invoices           |
| Business name/address    | Settings       | Clients, Invoices                  |
