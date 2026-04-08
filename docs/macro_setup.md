# Macro Setup (FreelanceFlow v1.0)

This project now includes a macro build script and ready VBA code files:

- `build_macro_workbook.py`
- `vba/modFreelanceFlow.bas`
- `vba/ThisWorkbook.code.vba`
- `vba/Invoice_Print.code.vba`
- `vba/Estimate_Print.code.vba`

## Option A: Automatic `.xlsm` build (recommended)

1. Open Excel Trust Center settings:
   - File -> Options -> Trust Center -> Trust Center Settings -> Macro Settings
2. Enable:
   - `Trust access to the VBA project object model`
3. Run:
   - `python build_workbook.py`
   - `python build_macro_workbook.py`
4. Output:
   - `FreelanceFlow_v1.xlsm`

## Option B: Manual VBA import (if Trust Center policy blocks automation)

1. Open `FreelanceFlow_v1.xlsx` in Excel and save as macro-enabled workbook (`.xlsm`).
2. Open VBA editor (`ALT+F11`).
3. Import module:
   - Right click project -> Import File... -> `vba/modFreelanceFlow.bas`
4. Paste event code:
   - `ThisWorkbook.code.vba` into `ThisWorkbook`
   - `Invoice_Print.code.vba` into worksheet code module `Invoice_Print`
   - `Estimate_Print.code.vba` into worksheet code module `Estimate_Print`
5. Save and reopen workbook with macros enabled.

## What the macros add

- Popup input helpers:
  - `AddClientPopup`
  - `AddItemPopup`
  - `AddInvoicePopup`
  - `AddInvoiceLinePopup`
  - `AddPaymentPopup`
  - `AddFollowUpPopup`
- View refresh helpers:
  - `LoadInvoicePrint`
  - `LoadEstimatePrint`
  - `RefreshDashboardTables`
  - `RefreshAllViews`
- Sheet buttons (auto-created on `.xlsm` build):
  - `Clients`, `Items`, `Invoices`, `Invoice_Lines`, `Payments`, `FollowUps`, `Dashboard`
