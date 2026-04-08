# Apps Script Setup (Google Sheets)

1. Open the imported Google Sheet.
2. Go to `Extensions > Apps Script`.
3. Replace default `Code.gs` with `google_apps_script/Code.gs` from this repo.
4. Add a new HTML file named `Sidebar` and paste in `google_apps_script/Sidebar.html`.
5. Save project.
6. Run `onOpen` once and grant permissions.
7. Reload the spreadsheet.
8. The `FreelanceFlow` action sidebar should open automatically on the right.
9. If protections were not applied yet, run `FreelanceFlow > Reapply Sheet Safeguards`.

Notes:

- These scripts are the Google replacement for Excel VBA macros.
- The sidebar is now the single supported data-entry workflow.
- Core calculations remain spreadsheet formulas in the sheets themselves.
- IDs are assigned automatically in the sidebar flows.
- The sidebar now uses readable dropdowns for clients, invoices, and items instead of raw ID entry.
- Business validation now blocks common mistakes such as overpayments, payments on estimates, follow-ups on paid invoices, inactive clients/items, and duplicate SortOrder values.
- Manual edits in `Invoices` and `Invoice_Lines` also trigger formula carry-down, row formatting carry-down, and invoice-line item defaults.
- The sidebar forms now use browser date pickers for all date fields.
- Manual edits in `Clients`, `Items`, `Payments`, and `FollowUps` also inherit the previous row's formatting and validations.
- Dashboard and print sheets should be treated as output-only tabs.
