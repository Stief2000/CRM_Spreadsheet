# Apps Script Setup (Google Sheets)

1. Open the imported Google Sheet.
2. Go to `Extensions > Apps Script`.
3. Replace default `Code.gs` with `google_apps_script/Code.gs` from this repo.
4. Save project.
5. Run `onOpen` once and grant permissions.
6. Reload the spreadsheet.
7. The `FreelanceFlow` action sidebar should open automatically on the right.
8. If the sidebar is closed, reopen it via `FreelanceFlow > Show Action Panel`.

Notes:

- These scripts are the Google replacement for Excel VBA popup macros.
- Core calculations remain spreadsheet formulas in the sheets themselves.
- IDs can be left blank in the popups; the script will suggest and assign the next sequential ID.
- The popups now validate linked IDs (`ClientID`, `InvoiceID`, `ItemID`) and basic date/number formats before writing rows.
- Manual edits in `Invoices` and `Invoice_Lines` also trigger formula carry-down, row formatting carry-down, and invoice-line item defaults.
- The sidebar forms now use browser date pickers for all date fields.
- Manual edits in `Clients`, `Items`, `Payments`, and `FollowUps` also inherit the previous row's formatting and validations.
