"""
Build a Google-Sheets-compatible edition from the Excel master workbook.

Run:
    python build_google_sheets_workbook.py

Input:
    FreelanceFlow_v1.xlsx

Output:
    FreelanceFlow_v1_google_sheets.xlsx
"""

from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parent
INPUT_XLSX = ROOT / "FreelanceFlow_v1.xlsx"
OUTPUT_XLSX = ROOT / "FreelanceFlow_v1_google_sheets.xlsx"

# Replace Excel table structured references with explicit A1 ranges so Google
# Sheets import does not depend on table semantics.
TABLE_REF_MAP = {
    "Settings[[Key]:[Value]]": "Settings!$A$2:$B$200",
    "Clients[ClientID]": "Clients!$A$2:$A$1000",
    "Clients[ClientName]": "Clients!$B$2:$B$1000",
    "Clients[ContactName]": "Clients!$C$2:$C$1000",
    "Clients[AddressLine1]": "Clients!$F$2:$F$1000",
    "Clients[AddressLine2]": "Clients!$G$2:$G$1000",
    "Clients[City]": "Clients!$H$2:$H$1000",
    "Clients[State]": "Clients!$I$2:$I$1000",
    "Clients[PostalCode]": "Clients!$J$2:$J$1000",
    "Invoices[InvoiceID]": "Invoices!$A$4:$A$1000",
    "Invoices[DocType]": "Invoices!$B$4:$B$1000",
    "Invoices[ClientID]": "Invoices!$C$4:$C$1000",
    "Invoices[IssueDate]": "Invoices!$D$4:$D$1000",
    "Invoices[DueDate]": "Invoices!$F$4:$F$1000",
    "Invoices[PaymentTerms]": "Invoices!$G$4:$G$1000",
    "Invoices[ClientNote]": "Invoices!$H$4:$H$1000",
    "Invoices[InvoiceTotal]": "Invoices!$K$4:$K$1000",
    "Invoices[TotalPaid]": "Invoices!$L$4:$L$1000",
    "Invoices[BalanceDue]": "Invoices!$M$4:$M$1000",
    "Invoices[InvoiceStatus]": "Invoices!$N$4:$N$1000",
    "Invoice_Lines[InvoiceID]": "Invoice_Lines!$A$2:$A$2000",
    "Invoice_Lines[LineTotal]": "Invoice_Lines!$N$2:$N$2000",
    "Payments[InvoiceID]": "Payments!$B$2:$B$1000",
    "Payments[PaymentDate]": "Payments!$C$2:$C$1000",
    "Payments[Amount]": "Payments!$D$2:$D$1000",
    "FollowUps[NextFollowUpDate]": "FollowUps!$H$2:$H$1000",
    "FollowUps[ResolvedFlag]": "FollowUps!$I$2:$I$1000",
}


def convert_formula(formula: str) -> str:
    out = formula
    for old in sorted(TABLE_REF_MAP.keys(), key=len, reverse=True):
        out = out.replace(old, TABLE_REF_MAP[old])
    return out


def localize_formula(formula: str) -> str:
    out = []
    in_string = False
    for ch in formula:
        if ch == '"':
            in_string = not in_string
            out.append(ch)
        elif ch == "," and not in_string:
            out.append(";")
        else:
            out.append(ch)
    return "".join(out)


def convert_all_formulas(wb) -> int:
    changed = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    nv = convert_formula(v)
                    if nv != v:
                        cell.value = nv
                        changed += 1
    return changed


def localize_all_formulas(wb) -> int:
    changed = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    nv = localize_formula(v)
                    if nv != v:
                        cell.value = nv
                        changed += 1
    return changed


def remove_tables(wb) -> int:
    removed = 0
    for ws in wb.worksheets:
        for tname in list(ws.tables.keys()):
            del ws.tables[tname]
            removed += 1
    return removed


def fill_google_friendly_derived_ranges(wb) -> None:
    ws_invoices = wb["Invoices"]
    ws_lines = wb["Invoice_Lines"]

    # Invoices derived columns K:N for rows 4..1000 (blank-safe formulas).
    for r in range(4, 1001):
        ws_invoices[f"K{r}"] = f'=IF(A{r}="","",SUMIF(Invoice_Lines!$A$2:$A$2000,A{r},Invoice_Lines!$N$2:$N$2000))'
        ws_invoices[f"L{r}"] = f'=IF(A{r}="","",SUMIF(Payments!$B$2:$B$1000,A{r},Payments!$D$2:$D$1000))'
        ws_invoices[f"M{r}"] = f'=IF(A{r}="","",K{r}-L{r})'
        ws_invoices[f"N{r}"] = (
            f'=IF(A{r}="","",IF(J{r}="Yes","Void",'
            f'IF(AND(K{r}>0,M{r}<=0),"Paid",'
            f'IF(AND(L{r}>0,M{r}>0),"Partial",'
            f'IF(AND(B{r}="Invoice",E{r}<>"",F{r}<>"",F{r}<TODAY()),"Overdue",'
            f'IF(E{r}<>"","Sent","Draft"))))))'
        )

    # Invoice_Lines derived columns J:N for rows 2..2000 (blank-safe formulas).
    for r in range(2, 2001):
        ws_lines[f"J{r}"] = f'=IF(A{r}="","",E{r}*G{r})'
        ws_lines[f"K{r}"] = f'=IF(A{r}="","",J{r}*IF(H{r}="",0,H{r})/100)'
        ws_lines[f"L{r}"] = f'=IF(A{r}="","",J{r}-K{r})'
        ws_lines[f"M{r}"] = f'=IF(A{r}="","",L{r}*IF(I{r}="",0,I{r})/100)'
        ws_lines[f"N{r}"] = f'=IF(A{r}="","",L{r}+M{r})'


def ensure_named_ranges_for_print(wb) -> None:
    # Keep existing named ranges if present; no-op placeholder for clarity.
    _ = wb.defined_names


def main() -> int:
    if not INPUT_XLSX.exists():
        print(f"Missing input workbook: {INPUT_XLSX}")
        return 1

    wb = load_workbook(INPUT_XLSX, data_only=False)
    formula_changes = convert_all_formulas(wb)
    removed_tables = remove_tables(wb)
    fill_google_friendly_derived_ranges(wb)
    localized_formulas = localize_all_formulas(wb)
    ensure_named_ranges_for_print(wb)
    wb.save(OUTPUT_XLSX)
    wb.close()

    print(f"Saved: {OUTPUT_XLSX}")
    print(f"Converted formulas: {formula_changes}")
    print(f"Localized formulas: {localized_formulas}")
    print(f"Removed Excel tables: {removed_tables}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
