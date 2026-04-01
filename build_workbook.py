"""
FreelanceFlow v1.0 — Workbook Build Script
Builds FreelanceFlow_v1.xlsx from finalized specification.

Run: python build_workbook.py
Output: FreelanceFlow_v1.xlsx in the same directory
"""

import os
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, Protection
)
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.formatting.rule import Rule
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.page import PageMargins

# ---------------------------------------------------------------------------
# Constants — colors and styles
# ---------------------------------------------------------------------------
C_HEADER_BG   = "1E293B"   # deep slate — header rows
C_HEADER_FG   = "FFFFFF"   # white text on header
C_REQUIRED    = "EFF6FF"   # ice blue — required input
C_DERIVED     = "F8FAFC"   # near-white gray — formula / derived
C_DIVIDER     = "E2E8F0"   # light gray — section dividers
C_WARNING     = "FEF2F2"   # light red — overdue / alerts
C_WHITE       = "FFFFFF"
C_HELPER      = "F8FAFC"   # light gray — helper cells (read-only prompts)

# Status badge colors: (background_hex, text_hex)
C_STATUS = {
    "Paid":    ("DCFCE7", "15803D"),
    "Overdue": ("FEE2E2", "DC2626"),
    "Partial": ("FEF9C3", "A16207"),
    "Sent":    ("DBEAFE", "1D4ED8"),
    "Draft":   ("F1F5F9", "475569"),
    "Void":    ("F3F4F6", "9CA3AF"),
}

FONT_DEFAULT  = "Calibri"
FONT_SIZE     = 11
PASSWORD      = "freelanceflow"

def hfill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def header_font():
    return Font(name=FONT_DEFAULT, bold=True, color=C_HEADER_FG, size=FONT_SIZE)

def body_font(bold=False):
    return Font(name=FONT_DEFAULT, bold=bold, size=FONT_SIZE)

def thin_border():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

def style_header(cell, text):
    cell.value = text
    cell.font = header_font()
    cell.fill = hfill(C_HEADER_BG)
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)

def style_required(cell):
    cell.fill = hfill(C_REQUIRED)
    cell.font = body_font()

def style_derived(cell):
    cell.fill = hfill(C_DERIVED)
    cell.font = body_font()
    cell.protection = Protection(locked=True)

def style_optional(cell):
    cell.fill = hfill(C_WHITE)
    cell.font = body_font()

def set_col_width(ws, col_letter, width):
    ws.column_dimensions[col_letter].width = width

def protect_sheet(ws, leave_unlocked=None):
    """Lock all cells, then unlock specified cells. leave_unlocked = list of cell addresses."""
    ws.protection.sheet = True
    ws.protection.password = PASSWORD
    ws.protection.enable()
    if leave_unlocked:
        for addr in leave_unlocked:
            ws[addr].protection = Protection(locked=False)

def add_table(ws, name, ref, style_name="TableStyleMedium2"):
    tbl = Table(displayName=name, ref=ref)
    tbl.tableStyleInfo = TableStyleInfo(
        name=style_name,
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False
    )
    ws.add_table(tbl)

def list_validation(formula1, allow_blank=True, error_msg="Please select from the list."):
    dv = DataValidation(
        type="list",
        formula1=formula1,
        allow_blank=allow_blank,
        showErrorMessage=True,
        error=error_msg,
        errorTitle="Invalid entry"
    )
    return dv

# ---------------------------------------------------------------------------
# Validation list values (from validation_lists.csv)
# ---------------------------------------------------------------------------
V_ACTIVE_STATUS    = '"Active,Inactive"'
V_DOC_TYPE         = '"Invoice,Estimate"'
V_YES_NO           = '"Yes"'
V_UNIT_TYPE        = '"Hour,Day,Project,Item,Word,Page,Session,Other"'
V_PAYMENT_METHOD   = '"Bank Transfer,Card,PayPal,Stripe,Cash,Check,Venmo,Zelle,Other"'
V_FOLLOWUP_CHANNEL = '"Email,Phone,SMS,Letter,In-Person"'
V_FOLLOWUP_OUTCOME = '"No Response,Promise to Pay,Disputed,Payment Received,Arrangement Made,Other"'

# ---------------------------------------------------------------------------
# Build helpers
# ---------------------------------------------------------------------------
def write_row(ws, row_num, values, start_col=1):
    for i, val in enumerate(values):
        ws.cell(row=row_num, column=start_col + i, value=val)

def write_header_row(ws, row_num, headers, start_col=1):
    for i, h in enumerate(headers):
        cell = ws.cell(row=row_num, column=start_col + i)
        style_header(cell, h)
    ws.row_dimensions[row_num].height = 18

# ---------------------------------------------------------------------------
# 1. BUILD WORKBOOK
# ---------------------------------------------------------------------------
wb = Workbook()

# Remove default sheet
wb.remove(wb.active)

# Create all 11 sheets in spec order
ws_readme    = wb.create_sheet("ReadMe")
ws_settings  = wb.create_sheet("Settings")
ws_clients   = wb.create_sheet("Clients")
ws_items     = wb.create_sheet("Items")
ws_invoices  = wb.create_sheet("Invoices")
ws_lines     = wb.create_sheet("Invoice_Lines")
ws_payments  = wb.create_sheet("Payments")
ws_followups = wb.create_sheet("FollowUps")
ws_dashboard = wb.create_sheet("Dashboard")
ws_invprint  = wb.create_sheet("Invoice_Print")
ws_estprint  = wb.create_sheet("Estimate_Print")

# ---------------------------------------------------------------------------
# 2. SETTINGS SHEET
# ---------------------------------------------------------------------------
settings_data = [
    ("BusinessName",        "Studio Volta"),
    ("BusinessTagline",     "Design & Consulting"),
    ("AddressLine1",        "12 Maple Street"),
    ("AddressLine2",        "Suite 4B"),
    ("City",                "Portland"),
    ("State",               "OR"),
    ("PostalCode",          "97201"),
    ("Country",             "USA"),
    ("Email",               "hello@studiovolta.co"),
    ("Phone",               "503-555-0142"),
    ("CurrencySymbol",      "$"),
    ("DateFormat",          "MM/DD/YYYY"),
    ("TaxLabel",            "Sales Tax"),
    ("DefaultTaxRate",      0),
    ("DefaultPaymentTerms", "Net 30"),
    ("NextInvoiceNumber",   8),   # sample has 7 invoices; next is 8
]

write_header_row(ws_settings, 1, ["Key", "Value"])
for i, (key, val) in enumerate(settings_data):
    r = i + 2
    k_cell = ws_settings.cell(row=r, column=1, value=key)
    v_cell = ws_settings.cell(row=r, column=2, value=val)
    k_cell.font = body_font(bold=True)
    k_cell.fill = hfill(C_DIVIDER)
    k_cell.protection = Protection(locked=True)
    style_required(v_cell)
    v_cell.protection = Protection(locked=False)

set_col_width(ws_settings, "A", 22)
set_col_width(ws_settings, "B", 35)

# Add table
last_row = 1 + len(settings_data)
add_table(ws_settings, "Settings", f"A1:B{last_row}", "TableStyleLight1")

# Protect: key column locked, value column unlocked (already set above)
ws_settings.protection.sheet = True
ws_settings.protection.password = PASSWORD
ws_settings.protection.enable()

# Unprotect value cells (already set locked=False above per-cell)

# ---------------------------------------------------------------------------
# 3. CLIENTS SHEET
# ---------------------------------------------------------------------------
clients_headers = [
    "ClientID", "ClientName", "ContactName", "Email", "Phone",
    "AddressLine1", "AddressLine2", "City", "State", "PostalCode",
    "Country", "Notes", "ActiveStatus"
]
# Internal column names (no asterisk) for table reference
clients_cols = [
    "ClientID", "ClientName", "ContactName", "Email", "Phone",
    "AddressLine1", "AddressLine2", "City", "State", "PostalCode",
    "Country", "Notes", "ActiveStatus"
]
# Required cols: ClientID(1), ClientName(2), ActiveStatus(13)
clients_required = {1, 2, 13}

write_header_row(ws_clients, 1, clients_headers)
# Set col widths
widths_clients = [12, 24, 20, 28, 16, 24, 16, 14, 8, 12, 10, 30, 14]
for i, w in enumerate(widths_clients):
    set_col_width(ws_clients, get_column_letter(i+1), w)

clients_data = [
    ("CLT-001","Meridian Roast Co.","Sofia Herrera","sofia@meridianroast.com","503-555-0198","840 Burnside Ave","","Portland","OR","97201","USA","Coffee shop chain. Net 30 preferred. Contact Sofia for billing.","Active"),
    ("CLT-002","Halverson & Beck Legal","Tom Beck","tom.beck@halvorsonbeck.com","212-555-0134","1450 Park Avenue","Suite 12B","New York","NY","10022","USA","Law firm. Requires formal invoice with hourly breakdown.","Active"),
    ("CLT-003","Willow Tree Wellness","Dana Marsh","dana@willowtreewellness.co","415-555-0177","302 Clement Street","","San Francisco","CA","94118","USA","Holistic therapy practice. Prefers email invoice. Slow payer.","Active"),
    ("CLT-004","Nova Brand Studio","Jess Okafor","jess@novabrandstudio.io","720-555-0163","5800 Leetsdale Drive","Unit 7","Denver","CO","80224","USA","Subcontract referrals. Good client. Check preferred.","Active"),
    ("CLT-005","Archfield Properties","Mike Archfield","mike@archfieldproperties.com","604-555-0122","1200 West Georgia St","Floor 18","Vancouver","BC","V6E 4R2","Canada","Property management co. Projects billed as fixed-fee.","Inactive"),
]

# Header row uses display names; table columns use clean names
# Rebuild header row with clean names for table (openpyxl table needs clean names)
# Use clean names in row 1 for the table to work, put asterisks in row 2 as a note — actually no.
# Better: use clean names for table columns. Asterisk indicators go in a separate note row or
# we rely on cell color (yellow) to indicate required. Per ux_rules: use asterisk in header.
# openpyxl tables can have any header text. Let's keep the asterisk in the display header.

for r_idx, row in enumerate(clients_data):
    r = r_idx + 2
    for c_idx, val in enumerate(row):
        cell = ws_clients.cell(row=r, column=c_idx+1, value=val if val != "" else None)
        if c_idx+1 in clients_required:
            style_required(cell)
            cell.protection = Protection(locked=False)
        else:
            style_optional(cell)
            cell.protection = Protection(locked=False)

# ActiveStatus validation
dv_active = list_validation(V_ACTIVE_STATUS)
ws_clients.add_data_validation(dv_active)
dv_active.sqref = f"M2:M1000"

last_row_clients = 1 + len(clients_data)
add_table(ws_clients, "Clients", f"A1:M{last_row_clients}", "TableStyleMedium9")

ws_clients.protection.sheet = True
ws_clients.protection.password = PASSWORD
ws_clients.protection.enable()
# Unlock all data rows
for r in range(2, 1002):
    for c in range(1, 14):
        ws_clients.cell(row=r, column=c).protection = Protection(locked=False)

# ---------------------------------------------------------------------------
# 4. ITEMS SHEET
# ---------------------------------------------------------------------------
items_headers = [
    "ItemID", "ItemName", "Description", "DefaultRate",
    "UnitType", "DefaultTaxRate", "ActiveStatus"
]
items_required = {1, 2, 4, 5, 7}
widths_items = [12, 26, 40, 14, 12, 16, 14]
for i, w in enumerate(widths_items):
    set_col_width(ws_items, get_column_letter(i+1), w)

write_header_row(ws_items, 1, items_headers)

items_data = [
    ("ITM-001","Brand Strategy Session","Initial discovery and brand strategy workshop",250.00,"Session",0,"Active"),
    ("ITM-002","Logo Design","Custom logo design including 3 concepts and 2 revision rounds",850.00,"Project",0,"Active"),
    ("ITM-003","Copywriting","Website or marketing copywriting",0.12,"Word",0,"Active"),
    ("ITM-004","Social Media Management","Monthly social media content planning and scheduling",600.00,"Project",0,"Active"),
    ("ITM-005","Web Design — Hourly","Hourly rate for web design and development work",95.00,"Hour",0,"Active"),
    ("ITM-006","Brand Style Guide","Comprehensive visual identity documentation",1200.00,"Project",0,"Active"),
    ("ITM-007","Consultation","General business or creative consultation",150.00,"Hour",0,"Active"),
    ("ITM-008","Rush Fee","Surcharge for expedited turnaround (under 72 hours)",200.00,"Item",0,"Active"),
    ("ITM-009","Print Layout","Brochure or print collateral layout and prep",75.00,"Hour",0,"Active"),
    ("ITM-010","Stock Photo License","Licensed stock imagery sourced and applied",45.00,"Item",0,"Inactive"),
]

for r_idx, row in enumerate(items_data):
    r = r_idx + 2
    for c_idx, val in enumerate(row):
        cell = ws_items.cell(row=r, column=c_idx+1, value=val)
        if c_idx+1 in items_required:
            style_required(cell)
        else:
            style_optional(cell)
        cell.protection = Protection(locked=False)

dv_unit_type = list_validation(V_UNIT_TYPE)
ws_items.add_data_validation(dv_unit_type)
dv_unit_type.sqref = "E2:E1000"

dv_active_items = list_validation(V_ACTIVE_STATUS)
ws_items.add_data_validation(dv_active_items)
dv_active_items.sqref = "G2:G1000"

last_row_items = 1 + len(items_data)
add_table(ws_items, "Items", f"A1:G{last_row_items}", "TableStyleMedium9")

ws_items.protection.sheet = True
ws_items.protection.password = PASSWORD
ws_items.protection.enable()
for r in range(2, 1002):
    for c in range(1, 8):
        ws_items.cell(row=r, column=c).protection = Protection(locked=False)

# ---------------------------------------------------------------------------
# 5. INVOICES SHEET
# ---------------------------------------------------------------------------
# Helper cell at A1 (above the table) shows next invoice ID
# Table starts at row 3 (row 2 is helper row)
# Row 1: helper label + formula
# Row 2: blank spacer
# Row 3: header row
# Row 4+: data

ws_invoices["A1"].value = "Next Invoice ID:"
ws_invoices["A1"].font = Font(name=FONT_DEFAULT, bold=True, size=FONT_SIZE)
ws_invoices["A1"].fill = hfill(C_HELPER)
ws_invoices["A1"].protection = Protection(locked=True)

ws_invoices["B1"].value = '="INV-"&TEXT(VLOOKUP("NextInvoiceNumber",Settings[[Key]:[Value]],2,0),"000")'
ws_invoices["B1"].font = Font(name=FONT_DEFAULT, bold=True, size=FONT_SIZE, color="1A6B3A")
ws_invoices["B1"].fill = hfill(C_HELPER)
ws_invoices["B1"].protection = Protection(locked=True)

ws_invoices["C1"].value = "← Copy this value, paste as text into InvoiceID column. Then go to Settings and add 1 to NextInvoiceNumber."
ws_invoices["C1"].font = Font(name=FONT_DEFAULT, italic=True, size=9, color="666666")
ws_invoices["C1"].fill = hfill(C_HELPER)
ws_invoices["C1"].protection = Protection(locked=True)
ws_invoices.merge_cells("C1:N1")
ws_invoices.row_dimensions[1].height = 16

# Row 2: Duplicate InvoiceID warning — fires automatically if any ID is reused
ws_invoices["A2"].value = "ID Check:"
ws_invoices["A2"].font = Font(name=FONT_DEFAULT, bold=True, size=9, color="2D3748")
ws_invoices["A2"].fill = hfill(C_HELPER)
ws_invoices["A2"].protection = Protection(locked=True)

ws_invoices["B2"].value = (
    '=IF(SUMPRODUCT((COUNTIF(Invoices[InvoiceID],Invoices[InvoiceID])>1)'
    '*(Invoices[InvoiceID]<>""))>0,'
    '"⚠ DUPLICATE InvoiceID detected — check column A immediately!",'
    '"✓ All InvoiceIDs are unique")'
)
ws_invoices["B2"].font = Font(name=FONT_DEFAULT, bold=True, size=9)
ws_invoices["B2"].fill = hfill(C_HELPER)
ws_invoices["B2"].protection = Protection(locked=True)
ws_invoices.merge_cells("B2:N2")
ws_invoices.row_dimensions[2].height = 14

invoices_headers = [
    "InvoiceID", "DocType", "ClientID", "IssueDate",
    "SendDate", "DueDate", "PaymentTerms",
    "ClientNote", "InternalNote", "VoidFlag",
    "InvoiceTotal", "TotalPaid", "BalanceDue", "InvoiceStatus"
]
# Header at row 3
INVOICES_HDR_ROW = 3
INVOICES_DATA_START = 4

write_header_row(ws_invoices, INVOICES_HDR_ROW, invoices_headers)

widths_inv = [12, 11, 12, 12, 12, 12, 12, 30, 30, 10, 14, 12, 12, 14]
for i, w in enumerate(widths_inv):
    set_col_width(ws_invoices, get_column_letter(i+1), w)

# Column index map (1-based)
# A=InvoiceID, B=DocType, C=ClientID, D=IssueDate, E=SendDate, F=DueDate,
# G=PaymentTerms, H=ClientNote, I=InternalNote, J=VoidFlag,
# K=InvoiceTotal, L=TotalPaid, M=BalanceDue, N=InvoiceStatus
inv_required_cols = {1, 2, 3, 4}   # InvoiceID, DocType, ClientID, IssueDate
inv_derived_cols  = {11, 12, 13, 14} # InvoiceTotal, TotalPaid, BalanceDue, InvoiceStatus

invoices_data = [
    # InvoiceID, DocType, ClientID, IssueDate, SendDate, DueDate, PaymentTerms, ClientNote, InternalNote, VoidFlag
    ("INV-001","Invoice","CLT-001",date(2026,1,10),date(2026,1,10),date(2026,2,9),"Net 30","Thank you for your business — we look forward to working with you again.","Meridian rebrand. Two payments received.",""),
    ("INV-002","Invoice","CLT-002",date(2026,1,20),date(2026,1,21),date(2026,2,20),"Net 30","Please reference invoice number on payment. Bank details on file.","Halverson Jan retainer. One partial payment.",""),
    ("INV-003","Estimate","CLT-003",date(2026,2,1),None,None,"","This estimate is valid for 30 days from the date of issue.","Willow Tree website scope. Not yet sent.",""),
    ("INV-004","Invoice","CLT-001",date(2026,2,14),None,None,"","Thank you — please let us know if you have any questions.","Meridian brand guidelines. Not yet sent.",""),
    ("INV-005","Invoice","CLT-004",date(2026,3,1),date(2026,3,2),date(2026,4,30),"Net 30","We appreciate the opportunity to work with your team.","Nova Brand logo package. Sent. Due date in future.",""),
    ("INV-006","Invoice","CLT-002",date(2025,11,15),date(2025,11,16),date(2025,12,16),"Net 30","Thank you for your continued business.","Halverson Nov retainer. Zero payments. Past due.",""),
    ("INV-007","Invoice","CLT-003",date(2026,1,5),date(2026,1,6),date(2026,2,5),"Net 30","Thank you for your business.","Willow Tree social media retainer. Voided — duplicate.","Yes"),
]

# InvoiceStatus formula (col N = column 14, relative to row r)
def invoice_status_formula(r):
    # Cols: J=VoidFlag(10), K=InvoiceTotal(11), M=BalanceDue(13),
    #       L=TotalPaid(12), B=DocType(2), E=SendDate(5), F=DueDate(6)
    return (
        f'=IF(J{r}="Yes","Void",'
        f'IF(AND(K{r}>0,M{r}<=0),"Paid",'
        f'IF(AND(L{r}>0,M{r}>0),"Partial",'
        f'IF(AND(B{r}="Invoice",E{r}<>"",F{r}<>"",F{r}<TODAY()),"Overdue",'
        f'IF(E{r}<>"","Sent","Draft")))))'
    )

for r_idx, row in enumerate(invoices_data):
    r = INVOICES_DATA_START + r_idx
    # Write input columns (1-10)
    for c_idx, val in enumerate(row):
        col = c_idx + 1
        cell = ws_invoices.cell(row=r, column=col, value=val if val != "" else None)
        if col in inv_required_cols:
            style_required(cell)
            cell.protection = Protection(locked=False)
        elif col in inv_derived_cols:
            style_derived(cell)
        else:
            style_optional(cell)
            cell.protection = Protection(locked=False)
        # Date formatting
        if col in (4, 5, 6) and val:
            cell.number_format = "YYYY-MM-DD"

    # Write derived formulas (cols K, L, M, N)
    cell_k = ws_invoices.cell(row=r, column=11)
    cell_k.value = f"=SUMIF(Invoice_Lines[InvoiceID],A{r},Invoice_Lines[LineTotal])"
    style_derived(cell_k)
    cell_k.number_format = '#,##0.00'

    cell_l = ws_invoices.cell(row=r, column=12)
    cell_l.value = f"=SUMIF(Payments[InvoiceID],A{r},Payments[Amount])"
    style_derived(cell_l)
    cell_l.number_format = '#,##0.00'

    cell_m = ws_invoices.cell(row=r, column=13)
    cell_m.value = f"=K{r}-L{r}"
    style_derived(cell_m)
    cell_m.number_format = '#,##0.00'

    cell_n = ws_invoices.cell(row=r, column=14)
    cell_n.value = invoice_status_formula(r)
    style_derived(cell_n)

# Data validations on Invoices
dv_doctype = list_validation(V_DOC_TYPE)
ws_invoices.add_data_validation(dv_doctype)
dv_doctype.sqref = f"B{INVOICES_DATA_START}:B1000"

dv_voidflag = list_validation(V_YES_NO)
ws_invoices.add_data_validation(dv_voidflag)
dv_voidflag.sqref = f"J{INVOICES_DATA_START}:J1000"

# ClientID dropdown: reference Clients column A (data rows)
dv_clientid = list_validation("Clients!$A$2:$A$1000")
ws_invoices.add_data_validation(dv_clientid)
dv_clientid.sqref = f"C{INVOICES_DATA_START}:C1000"

# Table covers rows 3 to data end
last_row_inv = INVOICES_DATA_START - 1 + len(invoices_data)
add_table(ws_invoices, "Invoices", f"A{INVOICES_HDR_ROW}:N{last_row_inv}", "TableStyleMedium2")

# Status badge conditional formatting on InvoiceStatus column (N)
_status_range = f"N{INVOICES_DATA_START}:N1000"
for _status, (_bg, _fg) in C_STATUS.items():
    _dxf = DifferentialStyle(
        font=Font(color="FF" + _fg, name=FONT_DEFAULT, size=FONT_SIZE, bold=True),
        fill=PatternFill(fgColor="FF" + _bg, fill_type="solid")
    )
    _rule = Rule(type="expression", dxf=_dxf, stopIfTrue=False)
    _rule.formula = [f'N{INVOICES_DATA_START}="{_status}"']
    ws_invoices.conditional_formatting.add(_status_range, _rule)

# Protect: lock derived cols, unlock input cols
ws_invoices.protection.sheet = True
ws_invoices.protection.password = PASSWORD
ws_invoices.protection.enable()
# Unlock helper cells row 1 (already locked=True default; they stay locked)
# Unlock input data cells
for r in range(INVOICES_DATA_START, 1001):
    for c in range(1, 15):
        if c not in inv_derived_cols:
            ws_invoices.cell(row=r, column=c).protection = Protection(locked=False)

# ---------------------------------------------------------------------------
# 6. INVOICE_LINES SHEET
# ---------------------------------------------------------------------------
lines_headers = [
    "InvoiceID", "SortOrder", "ItemID",
    "Description", "Quantity", "UnitType", "UnitRate",
    "DiscountPct", "TaxRate",
    "LineSubtotal", "LineDiscount", "LineTaxBase", "LineTax", "LineTotal"
]
lines_required_cols = {1, 2, 4, 5, 6, 7}
lines_derived_cols  = {10, 11, 12, 13, 14}

write_header_row(ws_lines, 1, lines_headers)

widths_lines = [12, 10, 10, 38, 9, 10, 10, 12, 10, 14, 14, 14, 10, 14]
for i, w in enumerate(widths_lines):
    set_col_width(ws_lines, get_column_letter(i+1), w)

lines_data = [
    # InvoiceID, SortOrder, ItemID, Description, Quantity, UnitType, UnitRate, DiscountPct, TaxRate
    ("INV-001",1,"ITM-001","Brand Strategy Session — Meridian Roast Co.",1,"Session",250.00,0,0),
    ("INV-001",2,"ITM-002","Custom Logo Design — Full Package",1,"Project",850.00,0,0),
    ("INV-001",3,"ITM-008","Rush Fee — Expedited logo delivery",1,"Item",200.00,0,0),
    ("INV-002",1,"ITM-007","Legal Marketing Consultation",3,"Hour",150.00,0,0),
    ("INV-002",2,"ITM-005","Website Copy Review and Edits",4,"Hour",95.00,10,0),
    ("INV-003",1,"ITM-005","Website Design — Discovery Phase",8,"Hour",95.00,0,0),
    ("INV-003",2,"ITM-003","Homepage Copywriting (approx. 1200 words)",1200,"Word",0.12,0,0),
    ("INV-003",3,"ITM-009","Print Brochure Layout",6,"Hour",75.00,0,0),
    ("INV-004",1,"ITM-006","Brand Style Guide — Full Document",1,"Project",1200.00,0,0),
    ("INV-004",2,"ITM-009","Print-ready export and file prep",2,"Hour",75.00,0,0),
    ("INV-005",1,"ITM-002","Logo Design — Nova Brand subcontract package",1,"Project",850.00,15,0),
    ("INV-006",1,"ITM-007","Strategic Marketing Consultation — November",2,"Hour",150.00,0,0),
    ("INV-006",2,"ITM-005","Website Updates — November hours",5,"Hour",95.00,0,0),
    ("INV-007",1,"ITM-004","Social Media Management — January",1,"Project",600.00,0,0),
]

# Column map: A=InvoiceID(1), B=SortOrder(2), C=ItemID(3), D=Description(4),
#             E=Quantity(5), F=UnitType(6), G=UnitRate(7), H=DiscountPct(8), I=TaxRate(9),
#             J=LineSubtotal(10), K=LineDiscount(11), L=LineTaxBase(12), M=LineTax(13), N=LineTotal(14)

def lines_formulas(r):
    """Return tuple of (LineSubtotal, LineDiscount, LineTaxBase, LineTax, LineTotal) formulas for row r."""
    sub   = f"=E{r}*G{r}"
    disc  = f'=J{r}*IF(H{r}="",0,H{r})/100'
    tbase = f"=J{r}-K{r}"
    tax   = f'=L{r}*IF(I{r}="",0,I{r})/100'
    total = f"=L{r}+M{r}"
    return sub, disc, tbase, tax, total

for r_idx, row in enumerate(lines_data):
    r = r_idx + 2
    for c_idx, val in enumerate(row):
        col = c_idx + 1
        cell = ws_lines.cell(row=r, column=col, value=val if val != "" else None)
        if col in lines_required_cols:
            style_required(cell)
        else:
            style_optional(cell)
        cell.protection = Protection(locked=False)
        if col in (7, 8, 9):
            cell.number_format = '#,##0.00' if col == 7 else '0.00'

    # Derived formula columns J-N
    sub, disc, tbase, tax, total_f = lines_formulas(r)
    formulas = [sub, disc, tbase, tax, total_f]
    for fi, formula in enumerate(formulas):
        col = 10 + fi
        cell = ws_lines.cell(row=r, column=col, value=formula)
        style_derived(cell)
        cell.number_format = '#,##0.00'

# Validations
dv_unit_lines = list_validation(V_UNIT_TYPE)
ws_lines.add_data_validation(dv_unit_lines)
dv_unit_lines.sqref = "F2:F2000"

dv_item_lines = list_validation("Items!$A$2:$A$1000")
ws_lines.add_data_validation(dv_item_lines)
dv_item_lines.sqref = "C2:C2000"

last_row_lines = 1 + len(lines_data)
add_table(ws_lines, "Invoice_Lines", f"A1:N{last_row_lines}", "TableStyleMedium2")

ws_lines.protection.sheet = True
ws_lines.protection.password = PASSWORD
ws_lines.protection.enable()
for r in range(2, 2001):
    for c in range(1, 15):
        if c not in lines_derived_cols:
            ws_lines.cell(row=r, column=c).protection = Protection(locked=False)

# ---------------------------------------------------------------------------
# 7. PAYMENTS SHEET
# ---------------------------------------------------------------------------
payments_headers = [
    "PaymentID", "InvoiceID", "PaymentDate",
    "Amount", "PaymentMethod", "Reference", "Notes"
]
payments_required = {1, 2, 3, 4, 5}

write_header_row(ws_payments, 1, payments_headers)

widths_pay = [12, 12, 14, 12, 16, 18, 35]
for i, w in enumerate(widths_pay):
    set_col_width(ws_payments, get_column_letter(i+1), w)

payments_data = [
    ("PAY-001","INV-001",date(2026,1,15),650.00,"Bank Transfer","TXN-88421","First payment received — deposit before delivery"),
    ("PAY-002","INV-001",date(2026,2,8),650.00,"Bank Transfer","TXN-91034","Second payment — balance cleared. INV-001 now Paid."),
    ("PAY-003","INV-002",date(2026,2,5),400.00,"Check","CHK-4471","Partial payment received. Balance 392.00 still outstanding."),
    ("PAY-004","INV-007",date(2026,1,20),600.00,"Bank Transfer","TXN-90011","Full payment received — invoice later voided as duplicate. VoidFlag overrides Paid."),
]

for r_idx, row in enumerate(payments_data):
    r = r_idx + 2
    for c_idx, val in enumerate(row):
        col = c_idx + 1
        cell = ws_payments.cell(row=r, column=col, value=val)
        if col in payments_required:
            style_required(cell)
        else:
            style_optional(cell)
        cell.protection = Protection(locked=False)
        if col == 3 and val:
            cell.number_format = "YYYY-MM-DD"
        if col == 4:
            cell.number_format = '#,##0.00'

dv_pay_method = list_validation(V_PAYMENT_METHOD)
ws_payments.add_data_validation(dv_pay_method)
dv_pay_method.sqref = "E2:E1000"

last_row_payments = 1 + len(payments_data)
add_table(ws_payments, "Payments", f"A1:G{last_row_payments}", "TableStyleMedium9")

ws_payments.protection.sheet = True
ws_payments.protection.password = PASSWORD
ws_payments.protection.enable()
for r in range(2, 1001):
    for c in range(1, 8):
        ws_payments.cell(row=r, column=c).protection = Protection(locked=False)

# ---------------------------------------------------------------------------
# 8. FOLLOWUPS SHEET
# ---------------------------------------------------------------------------
followups_headers = [
    "FollowUpID", "InvoiceID", "FollowUpDate", "Channel",
    "ContactedPerson", "Notes", "Outcome", "NextFollowUpDate", "ResolvedFlag"
]
followups_required = {1, 2, 3, 4, 7}

write_header_row(ws_followups, 1, followups_headers)

widths_fu = [13, 12, 14, 12, 18, 45, 20, 18, 14]
for i, w in enumerate(widths_fu):
    set_col_width(ws_followups, get_column_letter(i+1), w)

followups_data = [
    ("FU-001","INV-002",date(2026,2,22),"Email","Tom Beck","Sent polite reminder that $392 balance is still outstanding. Provided bank details again.","No Response",date(2026,3,1),"Yes"),
    ("FU-002","INV-002",date(2026,3,1),"Phone","Tom Beck","Reached Tom directly. He confirmed the oversight and said check would go out this week.","Promise to Pay",None,"Yes"),
    ("FU-003","INV-006",date(2026,1,5),"Email","Tom Beck","First reminder sent for overdue Nov invoice. Attached invoice copy.","No Response",date(2026,1,15),None),
    ("FU-004","INV-006",date(2026,1,15),"Email","Tom Beck","Second reminder — noted balance and late payment clause.","No Response",date(2026,1,28),None),
    ("FU-005","INV-006",date(2026,1,28),"Phone","Tom Beck","Left voicemail. No return call.","No Response",date(2026,2,7),None),
    ("FU-006","INV-006",date(2026,2,7),"Phone","Tom Beck","Reached Tom. He disputed one line item (web updates). Agreed to review and respond.","Disputed",date(2026,2,14),None),
    ("FU-007","INV-006",date(2026,2,14),"Email","Tom Beck","Sent itemized breakdown of Nov web hours. Awaiting resolution.","No Response",date(2026,3,1),None),
    ("FU-008","INV-006",date(2026,3,1),"Letter","Tom Beck","Sent formal demand letter. No payment or contact received.","No Response",date(2026,4,14),None),
]

for r_idx, row in enumerate(followups_data):
    r = r_idx + 2
    for c_idx, val in enumerate(row):
        col = c_idx + 1
        cell = ws_followups.cell(row=r, column=col, value=val if val is not None else None)
        if col in followups_required:
            style_required(cell)
        else:
            style_optional(cell)
        cell.protection = Protection(locked=False)
        if col in (3, 8) and val:
            cell.number_format = "YYYY-MM-DD"

dv_channel = list_validation(V_FOLLOWUP_CHANNEL)
ws_followups.add_data_validation(dv_channel)
dv_channel.sqref = "D2:D1000"

dv_outcome = list_validation(V_FOLLOWUP_OUTCOME)
ws_followups.add_data_validation(dv_outcome)
dv_outcome.sqref = "G2:G1000"

dv_resolved = list_validation(V_YES_NO)
ws_followups.add_data_validation(dv_resolved)
dv_resolved.sqref = "I2:I1000"

last_row_fu = 1 + len(followups_data)
add_table(ws_followups, "FollowUps", f"A1:I{last_row_fu}", "TableStyleMedium9")

ws_followups.protection.sheet = True
ws_followups.protection.password = PASSWORD
ws_followups.protection.enable()
for r in range(2, 1001):
    for c in range(1, 10):
        ws_followups.cell(row=r, column=c).protection = Protection(locked=False)

# ---------------------------------------------------------------------------
# 9. DASHBOARD SHEET
# ---------------------------------------------------------------------------
ws_dashboard.sheet_view.showGridLines = False

def dash_label(ws, row, col, text, bold=False):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(name=FONT_DEFAULT, bold=bold, size=FONT_SIZE)
    c.alignment = Alignment(horizontal="left", vertical="center")
    return c

def dash_metric(ws, row, col, formula):
    c = ws.cell(row=row, column=col, value=formula)
    c.font = Font(name=FONT_DEFAULT, bold=True, size=14)
    c.alignment = Alignment(horizontal="left", vertical="center")
    c.number_format = '#,##0.00'
    return c

def dash_count(ws, row, col, formula):
    c = ws.cell(row=row, column=col, value=formula)
    c.font = Font(name=FONT_DEFAULT, bold=True, size=14)
    c.alignment = Alignment(horizontal="left", vertical="center")
    c.number_format = '0'
    return c

# Title
ws_dashboard["A1"].value = "FreelanceFlow — Dashboard"
ws_dashboard["A1"].font = Font(name=FONT_DEFAULT, bold=True, size=16, color="2D3748")
ws_dashboard.merge_cells("A1:F1")
ws_dashboard.row_dimensions[1].height = 26

ws_dashboard["A2"].value = "All figures update automatically when source data changes."
ws_dashboard["A2"].font = Font(name=FONT_DEFAULT, italic=True, size=9, color="888888")
ws_dashboard.merge_cells("A2:F2")

# Section: Key Metrics (row 4-12)
ws_dashboard["A4"].value = "KEY METRICS"
ws_dashboard["A4"].font = Font(name=FONT_DEFAULT, bold=True, size=11, color="FFFFFF")
ws_dashboard["A4"].fill = hfill(C_HEADER_BG)
ws_dashboard.merge_cells("A4:F4")

metrics = [
    (5, "Total Open Balance",     '=SUMPRODUCT((Invoices[InvoiceStatus]<>"Paid")*(Invoices[InvoiceStatus]<>"Void")*(Invoices[InvoiceStatus]<>"Draft")*Invoices[BalanceDue])', True),
    (6, "Total Collected This Month", '=SUMPRODUCT((MONTH(Payments[PaymentDate])=MONTH(TODAY()))*(YEAR(Payments[PaymentDate])=YEAR(TODAY()))*Payments[Amount])', True),
    (7, "Overdue Balance",         '=SUMIF(Invoices[InvoiceStatus],"Overdue",Invoices[BalanceDue])', True),
    (8, "Overdue Invoice Count",   '=COUNTIF(Invoices[InvoiceStatus],"Overdue")', False),
    (9, "Open Invoice Count",      '=COUNTIFS(Invoices[InvoiceStatus],"Sent")+COUNTIFS(Invoices[InvoiceStatus],"Partial")+COUNTIFS(Invoices[InvoiceStatus],"Overdue")', False),
    (10,"Follow-ups Due / Overdue",'=COUNTIFS(FollowUps[NextFollowUpDate],"<="&TODAY(),FollowUps[ResolvedFlag],"<>Yes")', False),
]

for row, label, formula, is_currency in metrics:
    dash_label(ws_dashboard, row, 1, label, bold=True)
    c = ws_dashboard.cell(row=row, column=3, value=formula)
    c.font = Font(name=FONT_DEFAULT, bold=True, size=13, color="1A6B3A")
    c.number_format = '#,##0.00' if is_currency else '0'
    ws_dashboard.merge_cells(f"A{row}:B{row}")
    if row in (5, 6):
        ws_dashboard[f"A{row}"].fill = hfill("F0FDF4")
    if row == 7:
        ws_dashboard[f"A{row}"].fill = hfill("FFFBEB")
    if row == 8:
        ws_dashboard[f"A{row}"].fill = hfill(C_WARNING)

# Section: Overdue Invoices (row 13+)
ws_dashboard["A13"].value = "OVERDUE INVOICES"
ws_dashboard["A13"].font = Font(name=FONT_DEFAULT, bold=True, size=11, color="FFFFFF")
ws_dashboard["A13"].fill = hfill("DC2626")
ws_dashboard.merge_cells("A13:E13")

overdue_hdrs = ["InvoiceID", "Client", "DueDate", "Balance Due", "Status"]
for ci, h in enumerate(overdue_hdrs):
    cell = ws_dashboard.cell(row=14, column=ci+1)
    style_header(cell, h)

ws_dashboard["A15"].value = (
    '=IFERROR(CHOOSECOLS(FILTER(Invoices[[InvoiceID]:[InvoiceStatus]],'
    'Invoices[InvoiceStatus]="Overdue"),1,3,6,13,14),"No overdue invoices.")'
)
# CHOOSECOLS indices from [[InvoiceID]:[InvoiceStatus]] (14 cols):
# 1=InvoiceID, 3=ClientID, 6=DueDate, 13=BalanceDue, 14=InvoiceStatus — matches 5 headers
ws_dashboard["A15"].font = Font(name=FONT_DEFAULT, size=FONT_SIZE)

# Note about Excel 365 formula
ws_dashboard["A16"].value = "Note: FILTER/UNIQUE above require Excel 365 or Google Sheets. Older Excel: manually filter Invoices sheet."
ws_dashboard["A16"].font = Font(name=FONT_DEFAULT, italic=True, size=9, color="888888")
ws_dashboard.merge_cells("A16:E16")

# Section: Upcoming Follow-ups (row 19+)
ws_dashboard["A19"].value = "UPCOMING FOLLOW-UPS (unresolved, due today or earlier)"
ws_dashboard["A19"].font = Font(name=FONT_DEFAULT, bold=True, size=11, color="FFFFFF")
ws_dashboard["A19"].fill = hfill("1D4ED8")
ws_dashboard.merge_cells("A19:E19")

fu_hdrs = ["FollowUpID", "InvoiceID", "Next Follow-Up Date", "Channel", "Outcome"]
for ci, h in enumerate(fu_hdrs):
    cell = ws_dashboard.cell(row=20, column=ci+1)
    style_header(cell, h)

ws_dashboard["A21"].value = (
    '=IFERROR(CHOOSECOLS(FILTER(FollowUps[[FollowUpID]:[ResolvedFlag]],'
    '(FollowUps[NextFollowUpDate]<=TODAY())*(FollowUps[ResolvedFlag]<>"Yes")),'
    '1,2,8,4,7),"No follow-ups due.")'
)
# CHOOSECOLS from [[FollowUpID]:[ResolvedFlag]] (9 cols):
# 1=FollowUpID, 2=InvoiceID, 8=NextFollowUpDate, 4=Channel, 7=Outcome — matches 5 headers
# Previous formula used [[FollowUpID]:[Outcome]] which excluded NextFollowUpDate (col 8)
ws_dashboard["A21"].font = Font(name=FONT_DEFAULT, size=FONT_SIZE)

# Section: All Payments (row 25+) — "last 10" removed; limiting requires LARGE/INDEX; show all instead
ws_dashboard["A25"].value = "ALL PAYMENTS"
ws_dashboard["A25"].font = Font(name=FONT_DEFAULT, bold=True, size=11, color="FFFFFF")
ws_dashboard["A25"].fill = hfill("15803D")
ws_dashboard.merge_cells("A25:E25")

pay_hdrs = ["PaymentID", "InvoiceID", "Date", "Amount", "Method"]
for ci, h in enumerate(pay_hdrs):
    cell = ws_dashboard.cell(row=26, column=ci+1)
    style_header(cell, h)

# Payments[[PaymentID]:[PaymentMethod]] is already exactly 5 cols — no CHOOSECOLS needed
# (PaymentID, InvoiceID, PaymentDate, Amount, PaymentMethod)
ws_dashboard["A27"].value = (
    '=IFERROR(FILTER(Payments[[PaymentID]:[PaymentMethod]],'
    'Payments[PaymentDate]>0),"No payments recorded.")'
)
ws_dashboard["A27"].font = Font(name=FONT_DEFAULT, size=FONT_SIZE)

set_col_width(ws_dashboard, "A", 18)
set_col_width(ws_dashboard, "B", 18)
set_col_width(ws_dashboard, "C", 22)
set_col_width(ws_dashboard, "D", 16)
set_col_width(ws_dashboard, "E", 20)
set_col_width(ws_dashboard, "F", 16)
set_col_width(ws_dashboard, "G", 16)
set_col_width(ws_dashboard, "H", 16)

# ---------------------------------------------------------------------------
# DASHBOARD CHARTS  (placed to the right of the data tables, col G onward)
# ---------------------------------------------------------------------------
from openpyxl.chart import BarChart, PieChart, Reference, Series as ChartSeries
from openpyxl.chart.label import DataLabel

# --- Chart data area: rows 50-75 (hidden below visible content) ---
# Monthly revenue: sum of Payments[Amount] per month for the current year
CHART_DATA_ROW = 50
MONTHS = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]

ws_dashboard.cell(row=CHART_DATA_ROW, column=1, value="Month")
ws_dashboard.cell(row=CHART_DATA_ROW, column=2, value="Revenue")
for i, month in enumerate(MONTHS):
    r = CHART_DATA_ROW + 1 + i
    ws_dashboard.cell(row=r, column=1, value=month)
    m = i + 1
    ws_dashboard.cell(row=r, column=2,
        value=(f'=SUMPRODUCT((MONTH(Payments[PaymentDate])={m})'
               f'*(YEAR(Payments[PaymentDate])=YEAR(TODAY()))'
               f'*Payments[Amount])'))

# Status count data (rows 65-72)
STATUS_DATA_ROW = 65
statuses = ["Draft", "Sent", "Partial", "Paid", "Overdue", "Void"]
ws_dashboard.cell(row=STATUS_DATA_ROW, column=1, value="Status")
ws_dashboard.cell(row=STATUS_DATA_ROW, column=2, value="Count")
for i, st in enumerate(statuses):
    r = STATUS_DATA_ROW + 1 + i
    ws_dashboard.cell(row=r, column=1, value=st)
    ws_dashboard.cell(row=r, column=2,
        value=f'=COUNTIF(Invoices[InvoiceStatus],"{st}")')

# --- Bar chart: Monthly Revenue ---
bar = BarChart()
bar.type = "col"
bar.grouping = "clustered"
bar.title = "Monthly Revenue (Current Year)"
bar.y_axis.title = "Amount ($)"
bar.y_axis.numFmt = '#,##0'
bar.x_axis.title = ""
bar.style = 10
bar.width  = 22
bar.height = 12

bar_data = Reference(ws_dashboard,
                     min_col=2, max_col=2,
                     min_row=CHART_DATA_ROW,       # includes header for series label
                     max_row=CHART_DATA_ROW + 12)
bar_cats = Reference(ws_dashboard,
                     min_col=1,
                     min_row=CHART_DATA_ROW + 1,
                     max_row=CHART_DATA_ROW + 12)
bar.add_data(bar_data, titles_from_data=True)
bar.set_categories(bar_cats)
bar.series[0].graphicalProperties.solidFill = "0EA5E9"   # sky-blue bars
bar.series[0].graphicalProperties.line.solidFill = "0284C7"

ws_dashboard.add_chart(bar, "G4")

# --- Pie chart: Invoice Status Distribution ---
pie = PieChart()
pie.title = "Invoice Status Distribution"
pie.style = 10
pie.width  = 16
pie.height = 12

pie_data = Reference(ws_dashboard,
                     min_col=2,
                     min_row=STATUS_DATA_ROW,
                     max_row=STATUS_DATA_ROW + 6)
pie_cats = Reference(ws_dashboard,
                     min_col=1,
                     min_row=STATUS_DATA_ROW + 1,
                     max_row=STATUS_DATA_ROW + 6)
pie.add_data(pie_data, titles_from_data=True)
pie.set_categories(pie_cats)
# Status slice colors (same palette as status badges)
_pie_colors = ["F1F5F9","DBEAFE","FEF9C3","DCFCE7","FEE2E2","F3F4F6"]
for idx, hex_c in enumerate(_pie_colors):
    try:
        from openpyxl.chart.data_source import NumDataSource
        pie.series[0].dPt.append(
            __import__('openpyxl.chart.data_source', fromlist=['DataPoint']).DataPoint(idx=idx))
    except Exception:
        pass   # color customisation is best-effort; chart still renders

ws_dashboard.add_chart(pie, "G18")

# Hide the chart data rows so they don't clutter the visible Dashboard
for r in range(CHART_DATA_ROW, STATUS_DATA_ROW + 8):
    ws_dashboard.row_dimensions[r].hidden = True

# Full protection — no user input
ws_dashboard.protection.sheet = True
ws_dashboard.protection.password = PASSWORD
ws_dashboard.protection.enable()

# ---------------------------------------------------------------------------
# 10. INVOICE_PRINT SHEET
# ---------------------------------------------------------------------------
ws_invprint.sheet_view.showGridLines = False

# Input cell: B2 — print_invoice_id
# Named range set via workbook defined names (added after)
ws_invprint["A2"].value = "Enter Invoice ID:"
ws_invprint["A2"].font = Font(name=FONT_DEFAULT, bold=True, size=11)
ws_invprint["A2"].fill = hfill(C_HELPER)

ws_invprint["B2"].value = None   # user enters InvoiceID here
ws_invprint["B2"].font = Font(name=FONT_DEFAULT, bold=True, size=12, color="1A6B3A")
ws_invprint["B2"].fill = hfill(C_REQUIRED)
ws_invprint["B2"].protection = Protection(locked=False)

ws_invprint["C2"].value = "← Type an InvoiceID (e.g. INV-001) to load the invoice"
ws_invprint["C2"].font = Font(name=FONT_DEFAULT, italic=True, size=9, color="888888")
ws_invprint.merge_cells("C2:H2")

# Named range for the input cell
from openpyxl.workbook.defined_name import DefinedName
dn = DefinedName("print_invoice_id", attr_text="'Invoice_Print'!$B$2")
wb.defined_names["print_invoice_id"] = dn

# Print header — business info from Settings
ws_invprint["A5"].value = '=IFERROR(VLOOKUP("BusinessName",Settings[[Key]:[Value]],2,0),"")'
ws_invprint["A5"].font = Font(name=FONT_DEFAULT, bold=True, size=16)
ws_invprint.merge_cells("A5:D5")

ws_invprint["A6"].value = '=IFERROR(VLOOKUP("BusinessTagline",Settings[[Key]:[Value]],2,0),"")'
ws_invprint["A6"].font = Font(name=FONT_DEFAULT, italic=True, size=11, color="555555")
ws_invprint.merge_cells("A6:D6")

ws_invprint["A7"].value = '=IFERROR(VLOOKUP("AddressLine1",Settings[[Key]:[Value]],2,0),"")'
ws_invprint["A7"].font = Font(name=FONT_DEFAULT, size=10)
ws_invprint["A8"].value = '=IFERROR(VLOOKUP("AddressLine2",Settings[[Key]:[Value]],2,0),"")'
ws_invprint["A8"].font = Font(name=FONT_DEFAULT, size=10)
ws_invprint["A9"].value = '=IFERROR(VLOOKUP("City",Settings[[Key]:[Value]],2,0)&", "&VLOOKUP("State",Settings[[Key]:[Value]],2,0)&" "&VLOOKUP("PostalCode",Settings[[Key]:[Value]],2,0),"")'
ws_invprint["A9"].font = Font(name=FONT_DEFAULT, size=10)
ws_invprint["A10"].value = '=IFERROR(VLOOKUP("Email",Settings[[Key]:[Value]],2,0)&"  |  "&VLOOKUP("Phone",Settings[[Key]:[Value]],2,0),"")'
ws_invprint["A10"].font = Font(name=FONT_DEFAULT, size=10)

# Invoice type label + ID (right side)
ws_invprint["F5"].value = '=IFERROR(XLOOKUP(print_invoice_id,Invoices[InvoiceID],Invoices[DocType]),"INVOICE")'
ws_invprint["F5"].font = Font(name=FONT_DEFAULT, bold=True, size=18, color="2D3748")
ws_invprint["F5"].alignment = Alignment(horizontal="right")
ws_invprint.merge_cells("F5:H5")

ws_invprint["F6"].value = '=IF(print_invoice_id="","Enter Invoice ID above",print_invoice_id)'
ws_invprint["F6"].font = Font(name=FONT_DEFAULT, bold=True, size=13, color="1A6B3A")
ws_invprint["F6"].alignment = Alignment(horizontal="right")
ws_invprint.merge_cells("F6:H6")

ws_invprint["F7"].value = "Date:"
ws_invprint["F7"].font = Font(name=FONT_DEFAULT, size=10)
ws_invprint["F7"].alignment = Alignment(horizontal="right")
ws_invprint["G7"].value = '=IFERROR(XLOOKUP(print_invoice_id,Invoices[InvoiceID],Invoices[IssueDate]),"")'
ws_invprint["G7"].font = Font(name=FONT_DEFAULT, size=10)
ws_invprint["G7"].number_format = "YYYY-MM-DD"
ws_invprint.merge_cells("G7:H7")

ws_invprint["F8"].value = "Due:"
ws_invprint["F8"].font = Font(name=FONT_DEFAULT, size=10)
ws_invprint["F8"].alignment = Alignment(horizontal="right")
ws_invprint["G8"].value = '=IFERROR(XLOOKUP(print_invoice_id,Invoices[InvoiceID],Invoices[DueDate]),"")'
ws_invprint["G8"].font = Font(name=FONT_DEFAULT, size=10)
ws_invprint["G8"].number_format = "YYYY-MM-DD"
ws_invprint.merge_cells("G8:H8")

ws_invprint["F9"].value = "Terms:"
ws_invprint["F9"].font = Font(name=FONT_DEFAULT, size=10)
ws_invprint["F9"].alignment = Alignment(horizontal="right")
ws_invprint["G9"].value = '=IFERROR(XLOOKUP(print_invoice_id,Invoices[InvoiceID],Invoices[PaymentTerms]),"")'
ws_invprint["G9"].font = Font(name=FONT_DEFAULT, size=10)
ws_invprint.merge_cells("G9:H9")

# Divider
ws_invprint["A12"].value = ""
ws_invprint["A12"].fill = hfill(C_HEADER_BG)
ws_invprint.merge_cells("A12:H12")
ws_invprint.row_dimensions[12].height = 3

# Bill To section
ws_invprint["A14"].value = "BILL TO"
ws_invprint["A14"].font = Font(name=FONT_DEFAULT, bold=True, size=9, color="888888")

# Chain XLOOKUP: InvoiceID → ClientID → ClientName
ws_invprint["A15"].value = (
    '=IFERROR(XLOOKUP(XLOOKUP(print_invoice_id,Invoices[InvoiceID],Invoices[ClientID]),'
    'Clients[ClientID],Clients[ClientName]),"")'
)
ws_invprint["A15"].font = Font(name=FONT_DEFAULT, bold=True, size=12)
ws_invprint.merge_cells("A15:D15")

ws_invprint["A16"].value = (
    '=IFERROR(XLOOKUP(XLOOKUP(print_invoice_id,Invoices[InvoiceID],Invoices[ClientID]),'
    'Clients[ClientID],Clients[ContactName]),"")'
)
ws_invprint["A16"].font = Font(name=FONT_DEFAULT, size=10)
ws_invprint.merge_cells("A16:D16")

ws_invprint["A17"].value = (
    '=IFERROR(XLOOKUP(XLOOKUP(print_invoice_id,Invoices[InvoiceID],Invoices[ClientID]),'
    'Clients[ClientID],Clients[AddressLine1]),"")'
)
ws_invprint["A17"].font = Font(name=FONT_DEFAULT, size=10)
ws_invprint.merge_cells("A17:D17")

ws_invprint["A18"].value = (
    '=IFERROR(XLOOKUP(XLOOKUP(print_invoice_id,Invoices[InvoiceID],Invoices[ClientID]),'
    'Clients[ClientID],Clients[AddressLine2]),"")'
)
ws_invprint["A18"].font = Font(name=FONT_DEFAULT, size=10)
ws_invprint.merge_cells("A18:D18")

ws_invprint["A19"].value = (
    '=IFERROR(XLOOKUP(XLOOKUP(print_invoice_id,Invoices[InvoiceID],Invoices[ClientID]),'
    'Clients[ClientID],Clients[City])&", "'
    '&XLOOKUP(XLOOKUP(print_invoice_id,Invoices[InvoiceID],Invoices[ClientID]),'
    'Clients[ClientID],Clients[State])&"  "'
    '&XLOOKUP(XLOOKUP(print_invoice_id,Invoices[InvoiceID],Invoices[ClientID]),'
    'Clients[ClientID],Clients[PostalCode]),"")'
)
ws_invprint["A19"].font = Font(name=FONT_DEFAULT, size=10)
ws_invprint.merge_cells("A19:D19")

# Line items header (row 23) — headers in consecutive columns A-G to match 7-col CHOOSECOLS spill
LINE_HDR_ROW = 23
line_item_hdrs = ["Description", "Qty", "Unit", "Rate", "Discount %", "Tax %", "Line Total"]
hdr_cols = [1, 2, 3, 4, 5, 6, 7]   # A-G consecutive; no B skip
for i, h in enumerate(line_item_hdrs):
    c = ws_invprint.cell(row=LINE_HDR_ROW, column=hdr_cols[i])
    style_header(c, h)

ws_invprint.row_dimensions[LINE_HDR_ROW].height = 18

# Line items: SORTBY(CHOOSECOLS(FILTER(...))) — spill formula in A24
# FILTER returns all 11 cols from Description to LineTotal.
# CHOOSECOLS selects: Description(1), Qty(2), UnitType(3), UnitRate(4),
#   DiscountPct(5), TaxRate(6), LineTotal(11) — exactly 7 cols aligning with headers A-G.
# Requires Excel 365 (FILTER + SORTBY + CHOOSECOLS). Documented in ReadMe.
LINES_START_ROW = 24
ws_invprint[f"A{LINES_START_ROW}"].value = (
    '=IFERROR(SORTBY('
    'CHOOSECOLS(FILTER(Invoice_Lines[[Description]:[LineTotal]],Invoice_Lines[InvoiceID]=print_invoice_id),1,2,3,4,5,6,11),'
    'FILTER(Invoice_Lines[SortOrder],Invoice_Lines[InvoiceID]=print_invoice_id),1),'
    '"No line items found for this Invoice ID.")'
)
ws_invprint[f"A{LINES_START_ROW}"].font = Font(name=FONT_DEFAULT, size=FONT_SIZE)

# Totals section — values in column G (aligned with Line Total column header)
TOTALS_ROW = 42
ws_invprint[f"E{TOTALS_ROW}"].value = "Invoice Total:"
ws_invprint[f"E{TOTALS_ROW}"].font = Font(name=FONT_DEFAULT, bold=True, size=11)
ws_invprint[f"E{TOTALS_ROW}"].alignment = Alignment(horizontal="right")
ws_invprint.merge_cells(f"E{TOTALS_ROW}:F{TOTALS_ROW}")
ws_invprint[f"G{TOTALS_ROW}"].value = (
    '=IFERROR(VLOOKUP("CurrencySymbol",Settings[[Key]:[Value]],2,0)&'
    'TEXT(XLOOKUP(print_invoice_id,Invoices[InvoiceID],Invoices[InvoiceTotal]),"#,##0.00"),"")'
)
ws_invprint[f"G{TOTALS_ROW}"].font = Font(name=FONT_DEFAULT, bold=True, size=11)
ws_invprint[f"G{TOTALS_ROW}"].alignment = Alignment(horizontal="right")

ws_invprint[f"E{TOTALS_ROW+1}"].value = "Amount Paid:"
ws_invprint[f"E{TOTALS_ROW+1}"].font = Font(name=FONT_DEFAULT, size=11)
ws_invprint[f"E{TOTALS_ROW+1}"].alignment = Alignment(horizontal="right")
ws_invprint.merge_cells(f"E{TOTALS_ROW+1}:F{TOTALS_ROW+1}")
ws_invprint[f"G{TOTALS_ROW+1}"].value = (
    '=IFERROR(VLOOKUP("CurrencySymbol",Settings[[Key]:[Value]],2,0)&'
    'TEXT(XLOOKUP(print_invoice_id,Invoices[InvoiceID],Invoices[TotalPaid]),"#,##0.00"),"")'
)
ws_invprint[f"G{TOTALS_ROW+1}"].font = Font(name=FONT_DEFAULT, size=11)
ws_invprint[f"G{TOTALS_ROW+1}"].alignment = Alignment(horizontal="right")

ws_invprint[f"E{TOTALS_ROW+2}"].value = "Balance Due:"
ws_invprint[f"E{TOTALS_ROW+2}"].font = Font(name=FONT_DEFAULT, bold=True, size=13)
ws_invprint[f"E{TOTALS_ROW+2}"].alignment = Alignment(horizontal="right")
ws_invprint.merge_cells(f"E{TOTALS_ROW+2}:F{TOTALS_ROW+2}")
ws_invprint[f"G{TOTALS_ROW+2}"].value = (
    '=IFERROR(VLOOKUP("CurrencySymbol",Settings[[Key]:[Value]],2,0)&'
    'TEXT(XLOOKUP(print_invoice_id,Invoices[InvoiceID],Invoices[BalanceDue]),"#,##0.00"),"")'
)
ws_invprint[f"G{TOTALS_ROW+2}"].font = Font(name=FONT_DEFAULT, bold=True, size=13, color="B71C1C")
ws_invprint[f"G{TOTALS_ROW+2}"].alignment = Alignment(horizontal="right")

# Client note
ws_invprint[f"A{TOTALS_ROW+5}"].value = (
    '=IFERROR(XLOOKUP(print_invoice_id,Invoices[InvoiceID],Invoices[ClientNote]),"")'
)
ws_invprint[f"A{TOTALS_ROW+5}"].font = Font(name=FONT_DEFAULT, italic=True, size=10, color="555555")
ws_invprint.merge_cells(f"A{TOTALS_ROW+5}:H{TOTALS_ROW+5}")

# Column widths
set_col_width(ws_invprint, "A", 34)   # Description (wider)
set_col_width(ws_invprint, "B", 7)    # Qty
set_col_width(ws_invprint, "C", 8)    # Unit
set_col_width(ws_invprint, "D", 11)   # Rate
set_col_width(ws_invprint, "E", 11)   # Discount %
set_col_width(ws_invprint, "F", 9)    # Tax %
set_col_width(ws_invprint, "G", 14)   # Line Total
set_col_width(ws_invprint, "H", 14)   # right-panel (INVOICE label, ID, date meta)

# Print settings
ws_invprint.print_area = f"A1:H{TOTALS_ROW+7}"
ws_invprint.page_setup.paperSize = ws_invprint.PAPERSIZE_LETTER
ws_invprint.page_setup.orientation = "portrait"
ws_invprint.page_setup.fitToPage = True
ws_invprint.page_setup.fitToWidth = 1
ws_invprint.page_setup.fitToHeight = 0
ws_invprint.print_gridlines = False
ws_invprint.sheet_view.showGridLines = False

# Protect — only B2 (print_invoice_id) editable
ws_invprint.protection.sheet = True
ws_invprint.protection.password = PASSWORD
ws_invprint.protection.enable()
ws_invprint["B2"].protection = Protection(locked=False)

# ---------------------------------------------------------------------------
# 11. ESTIMATE_PRINT SHEET
# ---------------------------------------------------------------------------
# Identical structure to Invoice_Print but suppresses payment/balance section
ws_estprint.sheet_view.showGridLines = False

ws_estprint["A2"].value = "Enter Estimate ID:"
ws_estprint["A2"].font = Font(name=FONT_DEFAULT, bold=True, size=11)
ws_estprint["A2"].fill = hfill(C_HELPER)

ws_estprint["B2"].value = None
ws_estprint["B2"].font = Font(name=FONT_DEFAULT, bold=True, size=12, color="1A6B3A")
ws_estprint["B2"].fill = hfill(C_REQUIRED)
ws_estprint["B2"].protection = Protection(locked=False)

ws_estprint["C2"].value = "← Type an InvoiceID for an Estimate (DocType=Estimate) to load it"
ws_estprint["C2"].font = Font(name=FONT_DEFAULT, italic=True, size=9, color="888888")
ws_estprint.merge_cells("C2:H2")

dn_est = DefinedName("print_estimate_id", attr_text="'Estimate_Print'!$B$2")
wb.defined_names["print_estimate_id"] = dn_est

# Business header (same pattern as Invoice_Print)
for row_src, row_dst in [(5,5),(6,6),(7,7),(8,8),(9,9),(10,10)]:
    src_cell = ws_invprint.cell(row=row_src, column=1)
    dst_cell = ws_estprint.cell(row=row_dst, column=1)
    if src_cell.value:
        dst_cell.value = src_cell.value
        dst_cell.font = Font(name=FONT_DEFAULT, size=src_cell.font.size or 10)

ws_estprint["F5"].value = "ESTIMATE"
ws_estprint["F5"].font = Font(name=FONT_DEFAULT, bold=True, size=18, color="2D3748")
ws_estprint["F5"].alignment = Alignment(horizontal="right")
ws_estprint.merge_cells("F5:H5")

ws_estprint["F6"].value = '=IF(print_estimate_id="","Enter Estimate ID above",print_estimate_id)'
ws_estprint["F6"].font = Font(name=FONT_DEFAULT, bold=True, size=13, color="1A6B3A")
ws_estprint["F6"].alignment = Alignment(horizontal="right")
ws_estprint.merge_cells("F6:H6")

ws_estprint["F7"].value = "Date:"
ws_estprint["F7"].alignment = Alignment(horizontal="right")
ws_estprint["G7"].value = '=IFERROR(XLOOKUP(print_estimate_id,Invoices[InvoiceID],Invoices[IssueDate]),"")'
ws_estprint["G7"].number_format = "YYYY-MM-DD"
ws_estprint.merge_cells("G7:H7")

ws_estprint["F8"].value = "Valid Until:"
ws_estprint["F8"].alignment = Alignment(horizontal="right")
# Valid Until shows DueDate — user should enter DueDate as estimate expiry
ws_estprint["G8"].value = '=IFERROR(XLOOKUP(print_estimate_id,Invoices[InvoiceID],Invoices[DueDate]),"")'
ws_estprint["G8"].number_format = "YYYY-MM-DD"
ws_estprint.merge_cells("G8:H8")

# Divider
ws_estprint["A12"].fill = hfill(C_HEADER_BG)
ws_estprint.merge_cells("A12:H12")
ws_estprint.row_dimensions[12].height = 3

ws_estprint["A14"].value = "PREPARED FOR"
ws_estprint["A14"].font = Font(name=FONT_DEFAULT, bold=True, size=9, color="888888")

ws_estprint["A15"].value = (
    '=IFERROR(XLOOKUP(XLOOKUP(print_estimate_id,Invoices[InvoiceID],Invoices[ClientID]),'
    'Clients[ClientID],Clients[ClientName]),"")'
)
ws_estprint["A15"].font = Font(name=FONT_DEFAULT, bold=True, size=12)
ws_estprint.merge_cells("A15:D15")

ws_estprint["A16"].value = (
    '=IFERROR(XLOOKUP(XLOOKUP(print_estimate_id,Invoices[InvoiceID],Invoices[ClientID]),'
    'Clients[ClientID],Clients[ContactName]),"")'
)
ws_estprint.merge_cells("A16:D16")

# Line items header — consecutive A-G to match 7-col CHOOSECOLS spill
EST_LINE_HDR_ROW = 23
est_line_hdrs = ["Description", "Qty", "Unit", "Rate", "Discount %", "Tax %", "Estimated Total"]
est_hdr_cols = [1, 2, 3, 4, 5, 6, 7]   # A-G consecutive
for i, h in enumerate(est_line_hdrs):
    c = ws_estprint.cell(row=EST_LINE_HDR_ROW, column=est_hdr_cols[i])
    style_header(c, h)
ws_estprint.row_dimensions[EST_LINE_HDR_ROW].height = 18

# Line items — CHOOSECOLS selects Description(1),Qty(2),Unit(3),Rate(4),Disc%(5),Tax%(6),LineTotal(11)
EST_LINES_ROW = 24
ws_estprint[f"A{EST_LINES_ROW}"].value = (
    '=IFERROR(SORTBY('
    'CHOOSECOLS(FILTER(Invoice_Lines[[Description]:[LineTotal]],Invoice_Lines[InvoiceID]=print_estimate_id),1,2,3,4,5,6,11),'
    'FILTER(Invoice_Lines[SortOrder],Invoice_Lines[InvoiceID]=print_estimate_id),1),'
    '"No line items found for this Estimate ID.")'
)
ws_estprint[f"A{EST_LINES_ROW}"].font = Font(name=FONT_DEFAULT, size=FONT_SIZE)

# Estimate total — value in column G (aligned with Estimated Total column header)
EST_TOTALS_ROW = 42
ws_estprint[f"E{EST_TOTALS_ROW}"].value = "Estimate Total:"
ws_estprint[f"E{EST_TOTALS_ROW}"].font = Font(name=FONT_DEFAULT, bold=True, size=12)
ws_estprint[f"E{EST_TOTALS_ROW}"].alignment = Alignment(horizontal="right")
ws_estprint.merge_cells(f"E{EST_TOTALS_ROW}:F{EST_TOTALS_ROW}")
ws_estprint[f"G{EST_TOTALS_ROW}"].value = (
    '=IFERROR(VLOOKUP("CurrencySymbol",Settings[[Key]:[Value]],2,0)&'
    'TEXT(XLOOKUP(print_estimate_id,Invoices[InvoiceID],Invoices[InvoiceTotal]),"#,##0.00"),"")'
)
ws_estprint[f"G{EST_TOTALS_ROW}"].font = Font(name=FONT_DEFAULT, bold=True, size=12)
ws_estprint[f"G{EST_TOTALS_ROW}"].alignment = Alignment(horizontal="right")

ws_estprint[f"A{EST_TOTALS_ROW+3}"].value = (
    '=IFERROR(XLOOKUP(print_estimate_id,Invoices[InvoiceID],Invoices[ClientNote]),"")'
)
ws_estprint[f"A{EST_TOTALS_ROW+3}"].font = Font(name=FONT_DEFAULT, italic=True, size=10, color="555555")
ws_estprint.merge_cells(f"A{EST_TOTALS_ROW+3}:H{EST_TOTALS_ROW+3}")

for col_letter, width in zip("ABCDEFGH", [34,7,8,11,11,9,14,14]):
    set_col_width(ws_estprint, col_letter, width)

ws_estprint.print_area = f"A1:H{EST_TOTALS_ROW+5}"
ws_estprint.page_setup.paperSize = ws_estprint.PAPERSIZE_LETTER
ws_estprint.page_setup.orientation = "portrait"
ws_estprint.print_gridlines = False
ws_estprint.sheet_view.showGridLines = False

ws_estprint.protection.sheet = True
ws_estprint.protection.password = PASSWORD
ws_estprint.protection.enable()
ws_estprint["B2"].protection = Protection(locked=False)

# ---------------------------------------------------------------------------
# 11b. REPLACE NAMED RANGE TOKENS WITH DIRECT $B$2 REFERENCES
# ---------------------------------------------------------------------------
# Using workbook-level defined names (print_invoice_id, print_estimate_id) as
# formula tokens can fail on some Excel 365 builds when the sheet is protected.
# Safer: replace all occurrences with the direct absolute cell reference $B$2,
# which is unambiguous on both sheets.
for ws_print, token in [(ws_invprint, "print_invoice_id"),
                        (ws_estprint, "print_estimate_id")]:
    for row in ws_print.iter_rows():
        for cell in row:
            if (cell.value
                    and isinstance(cell.value, str)
                    and cell.value.startswith("=")
                    and token in cell.value):
                cell.value = cell.value.replace(token, "$B$2")

# ---------------------------------------------------------------------------
# 12. README SHEET
# ---------------------------------------------------------------------------
ws_readme.sheet_view.showGridLines = False

def readme_write(ws, row, col, text, bold=False, size=11, color="2D3748", italic=False):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(name=FONT_DEFAULT, bold=bold, size=size, color=color, italic=italic)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    return c

# Title
readme_write(ws_readme, 1, 1, "FreelanceFlow", bold=True, size=22, color="2D3748")
readme_write(ws_readme, 2, 1, "Invoice + Client + Payment + Follow-up System  |  v1.0", size=13, color="555555")
ws_readme.row_dimensions[1].height = 32
ws_readme.row_dimensions[2].height = 20

readme_write(ws_readme, 3, 1, "Sheet protection password: freelanceflow", bold=False, size=10, color="B71C1C")
ws_readme.row_dimensions[3].height = 16

# Quick Start
r = 5
readme_write(ws_readme, r, 1, "QUICK START", bold=True, size=13, color="FFFFFF")
ws_readme[f"A{r}"].fill = hfill(C_HEADER_BG)
ws_readme.merge_cells(f"A{r}:D{r}")
ws_readme.row_dimensions[r].height = 20
r += 1

qs_steps = [
    "1.  Go to the Settings sheet. Fill in your business name, address, currency symbol, and tax label.",
    "2.  Go to the Clients sheet. Add one row per client.",
    "3.  Go to the Items sheet. Add your standard services or products.",
    "4.  Go to the Invoices sheet. Note the Next Invoice ID helper cell at the top. Copy that value.",
    "5.  Add a new row in Invoices: paste the InvoiceID, choose DocType, pick your ClientID, enter dates. IMPORTANT: after adding the row, go to Settings and add 1 to NextInvoiceNumber — the ID Check cell in row 2 will warn you if any ID is duplicated.",
    "6.  Go to Invoice_Lines. Add rows for that InvoiceID (Description, Qty, Rate). Totals calculate automatically.",
    "7.  When you send the invoice: enter the SendDate. Status changes to Sent automatically.",
    "8.  Open Invoice_Print, type the InvoiceID in the green cell, then print or export to PDF.",
    "9.  When payment arrives: add a row to Payments (InvoiceID, Date, Amount). Status updates automatically.",
    "10. For unpaid invoices: add a row to FollowUps. Set NextFollowUpDate. Dashboard will remind you.",
]
for step in qs_steps:
    c = readme_write(ws_readme, r, 1, step, size=10)
    ws_readme.merge_cells(f"A{r}:D{r}")
    ws_readme.row_dimensions[r].height = 16
    r += 1

r += 1  # spacer

# Sheet guide
readme_write(ws_readme, r, 1, "SHEET GUIDE", bold=True, size=13, color="FFFFFF")
ws_readme[f"A{r}"].fill = hfill(C_HEADER_BG)
ws_readme.merge_cells(f"A{r}:D{r}")
ws_readme.row_dimensions[r].height = 20
r += 1

sheets_guide = [
    ("ReadMe",        "This guide. Start here."),
    ("Settings",      "Your business details and system defaults. Fill this in first."),
    ("Clients",       "One row per client. Master record for all customer data."),
    ("Items",         "Your products and services with default rates. Used to populate invoice lines."),
    ("Invoices",      "One row per invoice or estimate. Totals and status are calculated automatically."),
    ("Invoice_Lines", "One row per line item. All pricing lives here."),
    ("Payments",      "One row per payment received. Supports multiple payments per invoice."),
    ("FollowUps",     "Manual log of every follow-up action on unpaid invoices."),
    ("Dashboard",     "Read-only summary of open balances, overdue invoices, and upcoming follow-ups."),
    ("Invoice_Print", "Print view. Enter an InvoiceID to load and print any invoice."),
    ("Estimate_Print","Print view. Enter an InvoiceID (DocType=Estimate) to load and print any estimate."),
]
for sheet_name, desc in sheets_guide:
    ws_readme.cell(row=r, column=1, value=sheet_name).font = Font(name=FONT_DEFAULT, bold=True, size=10)
    ws_readme.cell(row=r, column=2, value=desc).font = Font(name=FONT_DEFAULT, size=10)
    ws_readme.merge_cells(f"B{r}:D{r}")
    ws_readme.row_dimensions[r].height = 16
    r += 1

r += 1  # spacer

# Color key
readme_write(ws_readme, r, 1, "COLOR KEY", bold=True, size=13, color="FFFFFF")
ws_readme[f"A{r}"].fill = hfill(C_HEADER_BG)
ws_readme.merge_cells(f"A{r}:D{r}")
ws_readme.row_dimensions[r].height = 20
r += 1

color_key = [
    (C_REQUIRED, "Ice blue  — Required input field. You must enter a value here."),
    (C_WHITE,    "White / no fill  — Optional input field. Leave blank if not needed."),
    (C_DERIVED,  "Light gray  — Calculated automatically. Do not type here."),
    (C_HELPER,   "Light gray  — Helper / instruction cell. Read-only."),
    (C_WARNING,  "Light red  — Alert or overdue indicator on Dashboard."),
]
for bg, desc in color_key:
    sample = ws_readme.cell(row=r, column=1, value="      ")
    sample.fill = hfill(bg)
    ws_readme.cell(row=r, column=2, value=desc).font = Font(name=FONT_DEFAULT, size=10)
    ws_readme.merge_cells(f"B{r}:D{r}")
    ws_readme.row_dimensions[r].height = 16
    r += 1

r += 1  # spacer

# FAQ
readme_write(ws_readme, r, 1, "FREQUENTLY ASKED QUESTIONS", bold=True, size=13, color="FFFFFF")
ws_readme[f"A{r}"].fill = hfill(C_HEADER_BG)
ws_readme.merge_cells(f"A{r}:D{r}")
ws_readme.row_dimensions[r].height = 20
r += 1

faqs = [
    ("How do I add a new client?",
     "Go to the Clients sheet. Add a new row at the bottom. Fill in ClientID (next CLT-###), ClientName, and set ActiveStatus to Active."),
    ("How do I mark an invoice as paid?",
     "Go to the Payments sheet. Add a row with the InvoiceID and the full amount. InvoiceStatus will update to Paid automatically."),
    ("How do I record a partial payment?",
     "Go to Payments and add a row with the partial amount. Status will show Partial until the full balance is covered."),
    ("How do I void an invoice?",
     "Go to the Invoices sheet. Find the invoice row. Set VoidFlag to Yes. Status will change to Void immediately."),
    ("How do I print an invoice?",
     "Go to Invoice_Print. Type the InvoiceID into the green cell (B2). The invoice loads automatically. Use File > Print."),
]
for q, a in faqs:
    ws_readme.cell(row=r, column=1, value=q).font = Font(name=FONT_DEFAULT, bold=True, size=10)
    ws_readme.merge_cells(f"A{r}:D{r}")
    ws_readme.row_dimensions[r].height = 16
    r += 1
    ws_readme.cell(row=r, column=1, value=a).font = Font(name=FONT_DEFAULT, size=10)
    ws_readme.cell(row=r, column=1).alignment = Alignment(wrap_text=True, vertical="top")
    ws_readme.merge_cells(f"A{r}:D{r}")
    ws_readme.row_dimensions[r].height = 28
    r += 1

r += 1

# Compatibility note
readme_write(ws_readme, r, 1, "COMPATIBILITY NOTE", bold=True, size=11, color="B71C1C")
ws_readme.merge_cells(f"A{r}:D{r}")
ws_readme.row_dimensions[r].height = 16
r += 1
compat_note = (
    "REQUIRED: Microsoft Excel 365 (Microsoft 365 subscription). "
    "This workbook uses FILTER, SORTBY, XLOOKUP, and CHOOSECOLS — all of which require Excel 365. "
    "On older Excel versions, the print sheets will not display line items and the Dashboard "
    "dynamic tables will show errors. Use File > Filter on Invoice_Lines as a manual workaround.\n\n"
    "GOOGLE SHEETS: Source data sheets (Settings, Clients, Items, Invoices, Invoice_Lines, "
    "Payments, FollowUps) will import and the core formulas (SUMIF, nested IF, VLOOKUP) will work. "
    "However, the print sheets (Invoice_Print, Estimate_Print) and Dashboard dynamic tables "
    "will NOT work reliably in Google Sheets because SORTBY and CHOOSECOLS are Excel-only functions. "
    "Google Sheets is not officially supported in v1."
)
ws_readme.cell(row=r, column=1, value=compat_note).font = Font(name=FONT_DEFAULT, size=10)
ws_readme.cell(row=r, column=1).alignment = Alignment(wrap_text=True, vertical="top")
ws_readme.merge_cells(f"A{r}:D{r}")
ws_readme.row_dimensions[r].height = 48

set_col_width(ws_readme, "A", 22)
set_col_width(ws_readme, "B", 60)
set_col_width(ws_readme, "C", 10)
set_col_width(ws_readme, "D", 10)

# ReadMe is fully locked (read-only)
ws_readme.protection.sheet = True
ws_readme.protection.password = PASSWORD
ws_readme.protection.enable()

# ---------------------------------------------------------------------------
# 13. SET ACTIVE SHEET TO README
# ---------------------------------------------------------------------------
wb.active = ws_readme

# ---------------------------------------------------------------------------
# 14. SAVE
# ---------------------------------------------------------------------------
output_path = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "FreelanceFlow_v1.xlsx"
)
wb.save(output_path)
print(f"Saved: {output_path}")

# ---------------------------------------------------------------------------
# 15. POST-PROCESS: add _xlfn. prefix to Excel 365 functions
# ---------------------------------------------------------------------------
# openpyxl writes FILTER, SORTBY, XLOOKUP, CHOOSECOLS without the _xlfn.
# prefix required in the xlsx XML for non-Microsoft-generated files.
# Without the prefix Excel shows a "repair needed" error on open.
# This step patches the worksheet XML inside the zip directly.

import zipfile, shutil, re

# Functions introduced after Excel 2016 that need the _xlfn. prefix
_XLFN_FUNCTIONS = [
    "XLOOKUP", "FILTER", "SORTBY", "CHOOSECOLS",
    "UNIQUE", "SEQUENCE", "XMATCH", "LET",
    "SORT",   # SORT (not SORTBY) also needs it
    "IFS", "SWITCH", "MAXIFS", "MINIFS",
    "CONCAT", "TEXTJOIN",
]

# Build a single regex that matches any of these function names
# followed by '(' and NOT already preceded by '_xlfn.'
_XLFN_PATTERN = re.compile(
    r'(?<![._a-zA-Z0-9])(' + '|'.join(_XLFN_FUNCTIONS) + r')(?=\s*\()'
)

def _add_xlfn(formula_text):
    """Add _xlfn. prefix to Excel 365 functions inside a formula string."""
    return _XLFN_PATTERN.sub(r'_xlfn.\1', formula_text)

def _patch_worksheet_xml(xml_bytes):
    """Patch all <f>...</f> blocks in a worksheet XML to add _xlfn. prefixes."""
    text = xml_bytes.decode("utf-8")

    def fix_f_element(m):
        attrs   = m.group(1)  # anything between <f and >
        formula = m.group(2)  # formula text
        return f"<f{attrs}>{_add_xlfn(formula)}</f>"

    # Match <f ...>formula</f> — attributes may be empty or non-empty
    patched = re.sub(r"<f([^>]*)>([^<]*)</f>", fix_f_element, text)
    return patched.encode("utf-8")

tmp_path = output_path + ".patching"
with zipfile.ZipFile(output_path, "r") as zin:
    with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if (item.filename.startswith("xl/worksheets/")
                    and item.filename.endswith(".xml")):
                data = _patch_worksheet_xml(data)
            zout.writestr(item, data)

os.replace(tmp_path, output_path)
print("Post-processed: _xlfn. prefixes applied to Excel 365 functions.")
print("Build complete.")
