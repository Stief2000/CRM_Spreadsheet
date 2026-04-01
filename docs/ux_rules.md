# UX Rules — FreelanceFlow Invoice & CRM System

## Sheet Order (Tab Order)

| Position | Sheet Name     | Type        | User Input? |
|----------|----------------|-------------|-------------|
| 1        | ReadMe         | Guide       | No          |
| 2        | Settings       | Source data | Yes         |
| 3        | Clients        | Source data | Yes         |
| 4        | Items          | Source data | Yes         |
| 5        | Invoices       | Source data | Yes (partial) |
| 6        | Invoice_Lines  | Source data | Yes         |
| 7        | Payments       | Source data | Yes         |
| 8        | FollowUps      | Source data | Yes         |
| 9        | Dashboard      | Read-only   | No          |
| 10       | Invoice_Print  | Read-only   | No          |
| 11       | Estimate_Print | Read-only   | No          |

---

## Cell Color Coding

These rules must be applied consistently across all source data sheets.

| Cell Type             | Fill Color         | Notes                                         |
|-----------------------|--------------------|-----------------------------------------------|
| User input — required | Light yellow       | #FFFACD or similar warm pale yellow           |
| User input — optional | White              | No fill; distinguishable by absence of yellow |
| Derived / formula     | Light blue-gray    | #E8F0FE or similar; locked against editing    |
| Header row            | Dark slate         | #2D3748 or similar; white text                |
| Section divider       | Medium gray        | For visual grouping within Settings           |
| Warning / alert       | Light red-orange   | Used on Dashboard for overdue items           |

**Do not** use conditional formatting for required-field indication — it creates formula overhead.  
**Do** use a fixed yellow fill for known required cells set at build time.

---

## Cell Protection Rules

| Zone                       | Protection     | Rationale                                          |
|----------------------------|----------------|----------------------------------------------------|
| All derived formula cells  | Locked         | Prevent accidental overwrite of calculated values  |
| Header rows (all sheets)   | Locked         | Prevent column relabeling                          |
| Dashboard (all cells)      | Locked         | Entire sheet is read-only                          |
| Invoice_Print (all cells)  | Locked         | Render-only; no input here                         |
| Estimate_Print (all cells) | Locked         | Render-only; no input here                         |
| Settings key column        | Locked         | Prevent key name edits (values column stays open)  |
| User input cells           | Unlocked       | Must be editable without unprotecting sheet        |

Use a single sheet password (documented in ReadMe, e.g. "freelanceflow") so users can unlock if needed.

---

## Data Validation Rules

Apply dropdown validation to all List-type columns. No free-text in list fields.

| Sheet         | Column          | Validation Source              |
|---------------|-----------------|--------------------------------|
| Clients       | ActiveStatus    | validation_lists: active_status |
| Items         | UnitType        | validation_lists: unit_type     |
| Items         | ActiveStatus    | validation_lists: active_status |
| Invoices      | DocType         | validation_lists: doc_type      |
| Invoices      | VoidFlag        | validation_lists: yes_no        |
| Invoices      | InvoiceStatus   | (derived — no validation needed) |
| Invoices      | ClientID        | Dynamic: active Clients only    |
| Invoice_Lines | UnitType        | validation_lists: unit_type     |
| Invoice_Lines | ItemID          | Dynamic: active Items only (optional field) |
| Payments      | PaymentMethod   | validation_lists: payment_method |
| FollowUps     | Channel         | validation_lists: followup_channel |
| FollowUps     | Outcome         | validation_lists: followup_outcome |
| FollowUps     | ResolvedFlag    | validation_lists: yes_no        |

**Dynamic dropdowns** (ClientID, ItemID) use INDIRECT or a named range filtered to Active records only.  
Show a helpful error message when invalid input is entered: "Please select from the list."

---

## Default Workflow (Happy Path)

This is the expected user journey from first use to paid invoice.

```
1. Open ReadMe → follow Quick Start
2. Fill in Settings (business name, address, currency, tax label)
3. Add clients to Clients sheet (one row each)
4. Add services/products to Items sheet (one row each)
5. Create an invoice:
   a. Add a row to Invoices (DocType=Invoice, ClientID, IssueDate, DueDate)
   b. Add rows to Invoice_Lines for that InvoiceID (Description, Qty, Rate, Tax)
   c. InvoiceTotal calculates automatically
   d. Status shows "Draft"
6. Send invoice to client:
   a. Enter SendDate on the invoice row
   b. Status changes to "Sent"
   c. Open Invoice_Print, enter the InvoiceID, print or export to PDF
7. Record payment:
   a. Add a row to Payments (InvoiceID, Date, Amount)
   b. Status changes to "Partial" or "Paid" automatically
8. Follow up on unpaid invoices:
   a. Add a row to FollowUps (InvoiceID, Date, Channel, Outcome)
   b. Set NextFollowUpDate if needed
   c. Dashboard shows upcoming follow-ups
```

---

## Invoice_Print Sheet UX

- One cell (`PrintInvoiceID`) is the only user-editable cell on the sheet.
- Changing PrintInvoiceID instantly refreshes all pulled data via lookup formulas.
- Print area must be pre-set to the invoice boundary.
- If PrintInvoiceID is blank or not found, show a placeholder message: "Enter an Invoice ID above to preview."
- Page setup: A4 or Letter, portrait, no gridlines, no row/column headers in print.

---

## Dashboard UX

The Dashboard is a read-only summary view. It contains:

**Summary cards (key metrics):**
- Total open balance (Sent + Partial + Overdue)
- Total collected this month
- Overdue invoice count + total
- Follow-ups due today or overdue (unresolved)

**Tables (filtered views, read-only):**
- Overdue invoices — InvoiceID, Client, DueDate, BalanceDue
- Upcoming follow-ups — InvoiceID, Client, NextFollowUpDate
- Recent payments (last 10) — InvoiceID, Date, Amount

**No charts in MVP.** Charts add file size and formatting complexity without adding function. Add in a future version only if user research shows demand.

---

## ReadMe Sheet Content Requirements

The ReadMe is the first sheet the user sees. It must include:

1. **Product name and version** (e.g. "FreelanceFlow v1.0")
2. **Quick Start** — numbered steps from zero to first printed invoice (max 10 steps)
3. **Sheet guide** — one-sentence description of each sheet's purpose
4. **Color key** — what yellow, blue-gray, and white cells mean
5. **Password hint** — where to find the sheet protection password
6. **Workflow diagram** (text-based is fine): Settings → Clients → Items → Invoices → Lines → Payments → Print
7. **FAQ** — 5 most common questions:
   - How do I add a new client?
   - How do I mark an invoice as paid?
   - How do I create a partial payment?
   - How do I void an invoice?
   - How do I print an invoice?

---

## Naming Conventions (Internal)

| Object         | Convention     | Example                    |
|----------------|----------------|----------------------------|
| Sheet names    | TitleCase      | Invoice_Lines, FollowUps   |
| Table names    | TitleCase      | tbl_Clients, tbl_Invoices  |
| Named ranges   | snake_case     | print_invoice_id, settings_currency |
| Column headers | TitleCase      | ClientName, DueDate        |
| ID prefixes    | UPPER-nnn      | CLT-001, INV-042           |

---

## Accessibility Notes

- Minimum font size: 11pt in data sheets, 10pt acceptable in print-only sheets.
- All headers must have sufficient contrast (WCAG AA minimum against their background).
- Do not rely on color alone to convey required vs. optional — use column header markers (asterisk: `ClientName *`).
- Tab order on print sheets should follow top-to-bottom, left-to-right reading order.

---

## Things Explicitly Out of Scope (MVP)

- No charts or sparklines
- No macros or VBA/Apps Script
- No email automation or send-from-sheet features
- No multi-currency conversion
- No client portal or external sharing
- No custom invoice numbering logic beyond prefix + manual counter
- No recurring invoice templates (add in v2)
