# START HERE

## FreelanceFlow for Google Sheets

FreelanceFlow is a Google Sheets CRM and invoicing template for freelancers and small businesses.

This guide shows you the fastest way to get everything working.

---

## Files You Need

- `FreelanceFlow_v1_google_sheets.xlsx`
- `Code.gs`
- `Sidebar.html`

Important:

- In Apps Script, `Sidebar.html` must be created as a file named `Sidebar`
- not `Sidebar.html`

---

## Setup

### 1. Upload the spreadsheet

1. Upload `FreelanceFlow_v1_google_sheets.xlsx` to Google Drive.
2. Open it with Google Sheets.
3. Make sure these tabs exist:

- `Clients`
- `Items`
- `Invoices`
- `Invoice_Lines`
- `Payments`
- `FollowUps`
- `Dashboard`
- `Invoice_Print`
- `Estimate_Print`
- `Reminder_Print`

### 2. Add the Apps Script files

1. In the sheet, go to `Extensions > Apps Script`.
2. Replace the default `Code.gs` with the provided `Code.gs`.
3. Create a new HTML file.
4. Name it exactly `Sidebar`.
5. Paste in the contents of `Sidebar.html`.
6. Save the project.

### 3. Run the startup function

1. In Apps Script, choose `onOpen`.
2. Click `Run`.
3. Approve the Google permissions.
4. Go back to the spreadsheet and refresh the page.

If setup worked, you should now see:

- a `FreelanceFlow` menu
- a right-hand sidebar

If the sidebar does not open automatically, click:

- `FreelanceFlow > Open Action Sidebar`

### 4. Apply protections

After setup, run:

- `FreelanceFlow > Reapply Sheet Safeguards`

This protects print sheets, dashboard areas, and formula zones.

---

## How To Use It

Use the sidebar as your main workflow.

The sidebar automatically changes form based on the active sheet.

Recommended order:

1. Create a client
2. Create an item
3. Create an invoice or estimate
4. Add invoice lines
5. Record payments
6. Log follow-ups if needed

---

## What Each Sidebar Section Does

### Client

Create client records with contact and billing details.

### Item

Create reusable services or products with default pricing.

### Invoice

Create a new invoice or estimate.

### Invoice Line

Add line items to an invoice or estimate.

### Payment

Record incoming payments against open invoices.

### Follow-up

Track reminder and collections activity for unpaid invoices.

---

## Important Rules

- Use the sidebar for new records
- Do not use print sheets for data entry
- Do not edit dashboard formulas
- IDs are created automatically

Editable source sheets:

- `Clients`
- `Items`
- `Invoices`
- `Invoice_Lines`
- `Payments`
- `FollowUps`

Output sheets:

- `Dashboard`
- `Invoice_Print`
- `Estimate_Print`
- `Reminder_Print`

---

## Built-In Validation

FreelanceFlow blocks common mistakes such as:

- due date earlier than issue date
- duplicate sort order inside the same invoice
- payments on estimates
- payments on void invoices
- payments above remaining balance
- follow-ups on fully paid invoices
- inactive clients or items in new records

---

## Common Problems

### The sidebar does not appear

- refresh the spreadsheet
- run `onOpen` again
- open `FreelanceFlow > Open Action Sidebar`

### Error: `No HTML file named Sidebar was found`

- open Apps Script
- create an HTML file named exactly `Sidebar`
- paste in the provided `Sidebar.html`
- save and run `onOpen` again

### The `FreelanceFlow` menu is missing

- check that `Code.gs` was pasted correctly
- run `onOpen`
- reload the spreadsheet

---

## Quick Success Check

To confirm the template is working:

1. Create one test client
2. Create one test item
3. Create one test invoice
4. Add one invoice line
5. Open `Invoice_Print`
6. Record one payment
7. Check the dashboard

If those steps work, the setup is complete.
