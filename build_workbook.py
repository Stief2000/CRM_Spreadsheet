"""
FreelanceFlow v1.0  -  Workbook Build Script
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
from openpyxl.chart import DoughnutChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.cell.cell import MergedCell

# ---------------------------------------------------------------------------
# Constants  -  colors and styles
# ---------------------------------------------------------------------------
C_HEADER_BG   = "5B7284"   # deep slate blue  -  header rows
C_HEADER_FG   = "FFFFFF"   # white text on header
C_REQUIRED    = "FFF6DD"   # warm yellow  -  required input
C_DERIVED     = "ECF3F9"   # blue-gray  -  formula / derived
C_DIVIDER     = "D6E0E8"   # light gray  -  section dividers
C_WARNING     = "FFF0E5"   # warm alert  -  overdue / alerts
C_WHITE       = "FFFFFF"
C_HELPER      = "F3F7FA"   # light gray  -  helper cells (read-only prompts)
C_SURFACE     = "EDF3F7"   # workbook background
C_PANEL       = "FFFFFF"   # card surface
C_PANEL_ALT   = "F7FBFE"   # alternate card surface
C_ACCENT      = "7E9AAD"   # muted blue accent
C_ACCENT_SOFT = "DDE8F0"   # soft accent background
C_TEXT_MUTED  = "5F6F7D"   # muted text
C_HERO_BG     = "3F5668"   # dashboard hero top
C_HERO_BG_2   = "5C768B"   # dashboard hero subtitle
C_KPI_VALUE   = "E8F1F7"   # emphasized KPI number cell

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
FONT_DISPLAY  = "Cambria"
FONT_SIZE     = 11
PASSWORD      = "freelanceflow"

def hfill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def header_font():
    return Font(name=FONT_DEFAULT, bold=True, color=C_HEADER_FG, size=FONT_SIZE)

def body_font(bold=False):
    return Font(name=FONT_DEFAULT, bold=bold, size=FONT_SIZE)

def thin_border():
    s = Side(style="thin", color="CBD6DF")
    return Border(left=s, right=s, top=s, bottom=s)

def medium_border(color="C7D4DF"):
    s = Side(style="medium", color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def style_sheet_surface(ws, cell_range):
    for row in ws[cell_range]:
        for cell in row:
            cell.fill = hfill(C_SURFACE)

def style_card(ws, cell_range, alt=False):
    bg = C_PANEL_ALT if alt else C_PANEL
    rows = ws[cell_range]
    min_row = rows[0][0].row
    max_row = rows[-1][-1].row
    min_col = rows[0][0].column
    max_col = rows[-1][-1].column

    # Soft card surface without dense gridlines.
    for row in ws[cell_range]:
        for cell in row:
            cell.fill = hfill(bg)
            cell.border = Border()

    edge = Side(style="thin", color="C7D4DF")
    none = Side(style=None)
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            left = edge if c == min_col else none
            right = edge if c == max_col else none
            top = edge if r == min_row else none
            bottom = edge if r == max_row else none
            ws.cell(row=r, column=c).border = Border(left=left, right=right, top=top, bottom=bottom)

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

def auto_fit_columns(ws, min_width=8, max_width=40):
    for col_cells in ws.iter_cols(min_col=1, max_col=ws.max_column):
        letter = get_column_letter(col_cells[0].column)
        if ws.column_dimensions[letter].hidden:
            continue
        max_len = 0
        for cell in col_cells:
            if isinstance(cell, MergedCell):
                continue
            value = cell.value
            if value is None:
                continue
            if isinstance(value, str) and value.startswith("="):
                continue
            text = value.isoformat() if isinstance(value, date) else str(value)
            max_len = max(max_len, len(text.strip()))
        if max_len:
            ws.column_dimensions[letter].width = max(min_width, min(max_width, max_len + 2))

def protect_sheet(ws, leave_unlocked=None):
    """Lock all cells, then unlock specified cells. leave_unlocked = list of cell addresses."""
    ws.protection.sheet = True
    ws.protection.password = PASSWORD
    ws.protection.enable()
    if leave_unlocked:
        for addr in leave_unlocked:
            ws[addr].protection = Protection(locked=False)

def add_table(ws, name, ref, style_name="TableStyleLight9"):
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
wb.calculation.fullCalcOnLoad = True
wb.calculation.forceFullCalc = True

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
ws_remprint  = wb.create_sheet("Reminder_Print")

# Subtle tab color system for navigation and visual hierarchy.
ws_readme.sheet_properties.tabColor = "8AA5B8"
ws_settings.sheet_properties.tabColor = "A8BDC9"
ws_clients.sheet_properties.tabColor = "A8BDC9"
ws_items.sheet_properties.tabColor = "A8BDC9"
ws_invoices.sheet_properties.tabColor = "87A8BC"
ws_lines.sheet_properties.tabColor = "87A8BC"
ws_payments.sheet_properties.tabColor = "87A8BC"
ws_followups.sheet_properties.tabColor = "87A8BC"
ws_dashboard.sheet_properties.tabColor = "5F7D93"
ws_invprint.sheet_properties.tabColor = "B79A8A"
ws_estprint.sheet_properties.tabColor = "B79A8A"
ws_remprint.sheet_properties.tabColor = "B79A8A"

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
# Use clean names in row 1 for the table to work, put asterisks in row 2 as a note  -  actually no.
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
add_table(ws_clients, "Clients", f"A1:M{last_row_clients}", "TableStyleLight9")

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
    ("ITM-005","Web Design  -  Hourly","Hourly rate for web design and development work",95.00,"Hour",0,"Active"),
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
add_table(ws_items, "Items", f"A1:G{last_row_items}", "TableStyleLight9")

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

ws_invoices["B1"].value = '="INV-"&TEXT(MAX($O$4:$O$1000)+1,"000")'
ws_invoices["B1"].font = Font(name=FONT_DEFAULT, bold=True, size=FONT_SIZE, color="1A6B3A")
ws_invoices["B1"].fill = hfill(C_HELPER)
ws_invoices["B1"].protection = Protection(locked=True)

ws_invoices["C1"].value = "<- Copy this value into InvoiceID. It updates automatically to the next free invoice number."
ws_invoices["C1"].font = Font(name=FONT_DEFAULT, italic=True, size=9, color="666666")
ws_invoices["C1"].fill = hfill(C_HELPER)
ws_invoices["C1"].protection = Protection(locked=True)
ws_invoices.merge_cells("C1:N1")
ws_invoices.row_dimensions[1].height = 16

# Row 2: Duplicate InvoiceID warning  -  fires automatically if any ID is reused
ws_invoices["A2"].value = "ID Check:"
ws_invoices["A2"].font = Font(name=FONT_DEFAULT, bold=True, size=9, color="2D3748")
ws_invoices["A2"].fill = hfill(C_HELPER)
ws_invoices["A2"].protection = Protection(locked=True)

ws_invoices["B2"].value = (
    '=IF(SUMPRODUCT((COUNTIF(Invoices[InvoiceID],Invoices[InvoiceID])>1)'
    '*(Invoices[InvoiceID]<>""))>0,'
    '"[!] DUPLICATE InvoiceID detected  -  check column A immediately!",'
    '"[OK] All InvoiceIDs are unique")'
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
    ("INV-001","Invoice","CLT-001",date(2026,1,10),date(2026,1,10),date(2026,2,9),"Net 30","Thank you for your business  -  we look forward to working with you again.","Meridian rebrand. Two payments received.",""),
    ("INV-002","Invoice","CLT-002",date(2026,1,20),date(2026,1,21),date(2026,2,20),"Net 30","Please reference invoice number on payment. Bank details on file.","Halverson Jan retainer. One partial payment.",""),
    ("INV-003","Estimate","CLT-003",date(2026,2,1),None,None,"","This estimate is valid for 30 days from the date of issue.","Willow Tree website scope. Not yet sent.",""),
    ("INV-004","Invoice","CLT-001",date(2026,2,14),None,None,"","Thank you  -  please let us know if you have any questions.","Meridian brand guidelines. Not yet sent.",""),
    ("INV-005","Invoice","CLT-004",date(2026,3,1),date(2026,3,2),date(2026,4,30),"Net 30","We appreciate the opportunity to work with your team.","Nova Brand logo package. Sent. Due date in future.",""),
    ("INV-006","Invoice","CLT-002",date(2025,11,15),date(2025,11,16),date(2025,12,16),"Net 30","Thank you for your continued business.","Halverson Nov retainer. Zero payments. Past due.",""),
    ("INV-007","Invoice","CLT-003",date(2026,1,5),date(2026,1,6),date(2026,2,5),"Net 30","Thank you for your business.","Willow Tree social media retainer. Voided  -  duplicate.","Yes"),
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
add_table(ws_invoices, "Invoices", f"A{INVOICES_HDR_ROW}:N{last_row_inv}", "TableStyleLight10")

# Hidden dashboard helper block (O:U) for legacy-safe lookups.
for col_letter in ("O", "P", "Q", "R", "S", "T"):
    ws_invoices.column_dimensions[col_letter].hidden = True
    ws_invoices.column_dimensions[col_letter].width = 1

for r in range(INVOICES_DATA_START, 1001):
    ws_invoices.cell(row=r, column=15, value=f'=IFERROR(VALUE(RIGHT(A{r},3)),0)')                                    # O invoice number helper
    ws_invoices.cell(row=r, column=16, value=f'=IF(N{r}="Overdue",COUNTIF($N$4:N{r},"Overdue"),"")')               # P rank
    ws_invoices.cell(row=r, column=17, value=f"=A{r}")                                                               # Q invoice id
    ws_invoices.cell(row=r, column=18, value=f'=IFERROR(VLOOKUP(C{r},Clients!$A$2:$M$1000,2,FALSE),C{r})')         # R client name
    ws_invoices.cell(row=r, column=19, value=f"=F{r}")                                                               # S due date
    ws_invoices.cell(row=r, column=20, value=f"=M{r}")                                                               # T balance
    ws_invoices.cell(row=r, column=21, value=f"=N{r}")                                                               # U status
    for c in range(15, 22):
        style_derived(ws_invoices.cell(row=r, column=c))
    ws_invoices.cell(row=r, column=19).number_format = "YYYY-MM-DD"
    ws_invoices.cell(row=r, column=20).number_format = "#,##0.00"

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
    ("INV-001",1,"ITM-001","Brand Strategy Session  -  Meridian Roast Co.",1,"Session",250.00,0,0),
    ("INV-001",2,"ITM-002","Custom Logo Design  -  Full Package",1,"Project",850.00,0,0),
    ("INV-001",3,"ITM-008","Rush Fee  -  Expedited logo delivery",1,"Item",200.00,0,0),
    ("INV-002",1,"ITM-007","Legal Marketing Consultation",3,"Hour",150.00,0,0),
    ("INV-002",2,"ITM-005","Website Copy Review and Edits",4,"Hour",95.00,10,0),
    ("INV-003",1,"ITM-005","Website Design  -  Discovery Phase",8,"Hour",95.00,0,0),
    ("INV-003",2,"ITM-003","Homepage Copywriting (approx. 1200 words)",1200,"Word",0.12,0,0),
    ("INV-003",3,"ITM-009","Print Brochure Layout",6,"Hour",75.00,0,0),
    ("INV-004",1,"ITM-006","Brand Style Guide  -  Full Document",1,"Project",1200.00,0,0),
    ("INV-004",2,"ITM-009","Print-ready export and file prep",2,"Hour",75.00,0,0),
    ("INV-005",1,"ITM-002","Logo Design  -  Nova Brand subcontract package",1,"Project",850.00,15,0),
    ("INV-006",1,"ITM-007","Strategic Marketing Consultation  -  November",2,"Hour",150.00,0,0),
    ("INV-006",2,"ITM-005","Website Updates  -  November hours",5,"Hour",95.00,0,0),
    ("INV-007",1,"ITM-004","Social Media Management  -  January",1,"Project",600.00,0,0),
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
add_table(ws_lines, "Invoice_Lines", f"A1:N{last_row_lines}", "TableStyleLight10")

# Hidden print-lookup helper block (O:V) for compatibility-safe VLOOKUP on print sheets.
for col_letter in ("O", "P", "Q", "R", "S", "T", "U", "V"):
    ws_lines.column_dimensions[col_letter].hidden = True
    ws_lines.column_dimensions[col_letter].width = 1

for r in range(2, 2001):
    ws_lines.cell(row=r, column=15, value=f'=IF(A{r}="","",A{r}&"|"&TEXT(B{r},"000000"))')   # O key
    ws_lines.cell(row=r, column=16, value=f"=D{r}")  # P description
    ws_lines.cell(row=r, column=17, value=f"=E{r}")  # Q qty
    ws_lines.cell(row=r, column=18, value=f"=F{r}")  # R unit
    ws_lines.cell(row=r, column=19, value=f"=G{r}")  # S rate
    ws_lines.cell(row=r, column=20, value=f"=H{r}")  # T discount
    ws_lines.cell(row=r, column=21, value=f"=I{r}")  # U tax
    ws_lines.cell(row=r, column=22, value=f"=N{r}")  # V line total
    for c in range(15, 23):
        style_derived(ws_lines.cell(row=r, column=c))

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
    ("PAY-001","INV-001",date(2026,1,15),650.00,"Bank Transfer","TXN-88421","First payment received  -  deposit before delivery"),
    ("PAY-002","INV-001",date(2026,2,8),650.00,"Bank Transfer","TXN-91034","Second payment  -  balance cleared. INV-001 now Paid."),
    ("PAY-003","INV-002",date(2026,2,5),400.00,"Check","CHK-4471","Partial payment received. Balance 392.00 still outstanding."),
    ("PAY-004","INV-007",date(2026,1,20),600.00,"Bank Transfer","TXN-90011","Full payment received  -  invoice later voided as duplicate. VoidFlag overrides Paid."),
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
add_table(ws_payments, "Payments", f"A1:G{last_row_payments}", "TableStyleLight9")

# Hidden dashboard helper block (H:M): reverse rank + display fields for recent payments.
for col_letter in ("H", "I", "J", "K", "L", "M"):
    ws_payments.column_dimensions[col_letter].hidden = True
    ws_payments.column_dimensions[col_letter].width = 1

for r in range(2, 1001):
    ws_payments.cell(row=r, column=8, value=f'=IF(A{r}="","",COUNTA($A$2:$A$1000)-COUNTIF($A$2:A{r},"<>")+1)')  # H reverse rank
    ws_payments.cell(row=r, column=9, value=f"=A{r}")   # I payment id
    ws_payments.cell(row=r, column=10, value=f"=B{r}")  # J invoice id
    ws_payments.cell(row=r, column=11, value=f"=C{r}")  # K payment date
    ws_payments.cell(row=r, column=12, value=f"=D{r}")  # L amount
    ws_payments.cell(row=r, column=13, value=f"=E{r}")  # M method
    for c in range(8, 14):
        style_derived(ws_payments.cell(row=r, column=c))
    ws_payments.cell(row=r, column=11).number_format = "YYYY-MM-DD"
    ws_payments.cell(row=r, column=12).number_format = "#,##0.00"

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
    ("FU-004","INV-006",date(2026,1,15),"Email","Tom Beck","Second reminder  -  noted balance and late payment clause.","No Response",date(2026,1,28),None),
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
add_table(ws_followups, "FollowUps", f"A1:I{last_row_fu}", "TableStyleLight9")

# Hidden dashboard helper block (J:O): open follow-up rank + display fields.
for col_letter in ("J", "K", "L", "M", "N", "O"):
    ws_followups.column_dimensions[col_letter].hidden = True
    ws_followups.column_dimensions[col_letter].width = 1

for r in range(2, 1001):
    ws_followups.cell(row=r, column=10, value=f'=IF(AND(H{r}<>"",H{r}<=TODAY(),I{r}<>"Yes"),COUNTIFS($H$2:H{r},"<="&TODAY(),$I$2:I{r},"<>Yes",$H$2:H{r},"<>"),"")')  # J rank
    ws_followups.cell(row=r, column=11, value=f"=A{r}")  # K FollowUpID
    ws_followups.cell(row=r, column=12, value=f"=B{r}")  # L InvoiceID
    ws_followups.cell(row=r, column=13, value=f"=H{r}")  # M NextFollowUpDate
    ws_followups.cell(row=r, column=14, value=f"=D{r}")  # N Channel
    ws_followups.cell(row=r, column=15, value=f"=G{r}")  # O Outcome
    for c in range(10, 16):
        style_derived(ws_followups.cell(row=r, column=c))
    ws_followups.cell(row=r, column=13).number_format = "YYYY-MM-DD"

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

def dash_label(ws, row, col, text, bold=False, color="1F2937"):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(name=FONT_DEFAULT, bold=bold, size=FONT_SIZE, color=color)
    c.alignment = Alignment(horizontal="left", vertical="center")
    return c

# Title
ws_dashboard["A1"].value = "FreelanceFlow Dashboard"
ws_dashboard["A1"].font = Font(name=FONT_DISPLAY, bold=True, size=24, color="FFFFFF")
ws_dashboard.merge_cells("A1:I1")
ws_dashboard.row_dimensions[1].height = 34

ws_dashboard["A2"].value = "Business-ready overview of open balances, collections, and follow-up workload."
ws_dashboard["A2"].font = Font(name=FONT_DEFAULT, italic=True, size=11, color="EAF2F7")
ws_dashboard.merge_cells("A2:I2")
ws_dashboard.row_dimensions[2].height = 20
ws_dashboard["A3"].value = '=IFERROR("Updated: "&TEXT(TODAY(),"YYYY-MM-DD"),"")'
ws_dashboard["A3"].font = Font(name=FONT_DEFAULT, size=9, color="EAF2F7")
ws_dashboard.merge_cells("A3:I3")
ws_dashboard.row_dimensions[3].height = 16

# KPI block
ws_dashboard["A4"].value = "KEY METRICS"
ws_dashboard["A4"].font = Font(name=FONT_DEFAULT, bold=True, size=11, color="FFFFFF")
ws_dashboard["A4"].fill = hfill("607D95")
ws_dashboard.merge_cells("A4:D4")

metrics = [
    (5, "Total Open Balance", '=SUMPRODUCT((Invoices[InvoiceStatus]<>"Paid")*(Invoices[InvoiceStatus]<>"Void")*(Invoices[InvoiceStatus]<>"Draft")*Invoices[BalanceDue])', True),
    (6, "Total Collected This Month", '=SUMPRODUCT((MONTH(Payments[PaymentDate])=MONTH(TODAY()))*(YEAR(Payments[PaymentDate])=YEAR(TODAY()))*Payments[Amount])', True),
    (7, "Overdue Balance", '=SUMIF(Invoices[InvoiceStatus],"Overdue",Invoices[BalanceDue])', True),
    (8, "Overdue Invoice Count", '=COUNTIF(Invoices[InvoiceStatus],"Overdue")', False),
    (9, "Open Invoice Count", '=COUNTIFS(Invoices[InvoiceStatus],"Sent")+COUNTIFS(Invoices[InvoiceStatus],"Partial")+COUNTIFS(Invoices[InvoiceStatus],"Overdue")', False),
    (10, "Follow-ups Due / Overdue", '=COUNTIFS(FollowUps[NextFollowUpDate],"<="&TODAY(),FollowUps[ResolvedFlag],"<>Yes")', False),
]
for row, label, formula, is_currency in metrics:
    ws_dashboard[f"A{row}"].fill = hfill(C_PANEL_ALT if row % 2 == 0 else C_PANEL)
    ws_dashboard.merge_cells(f"A{row}:B{row}")
    dash_label(ws_dashboard, row, 1, label, bold=True, color="3A5163")
    ws_dashboard.merge_cells(f"C{row}:D{row}")
    val = ws_dashboard.cell(row=row, column=3, value=formula)
    val.font = Font(name=FONT_DEFAULT, bold=True, size=15, color="355A74")
    val.number_format = "#,##0.00" if is_currency else "0"
    val.fill = hfill(C_KPI_VALUE)
    ws_dashboard[f"A{row}"].border = thin_border()
    ws_dashboard[f"B{row}"].border = thin_border()
    ws_dashboard[f"C{row}"].border = thin_border()
    ws_dashboard[f"D{row}"].border = thin_border()
    ws_dashboard[f"C{row}"].alignment = Alignment(horizontal="right", vertical="center")

# Highlight overdue total aggressively in red for dunning visibility.
ws_dashboard["A7"].fill = hfill(C_WARNING)
ws_dashboard["C7"].font = Font(name=FONT_DEFAULT, bold=True, size=15, color="B91C1C")
ws_dashboard["C7"].fill = hfill("FEE2E2")

# Chart source: status distribution
style_header(ws_dashboard["H4"], "Status")
style_header(ws_dashboard["I4"], "Count")
status_rows = [("Paid", 5), ("Partial", 6), ("Sent", 7), ("Overdue", 8), ("Draft", 9), ("Void", 10)]
for status, row in status_rows:
    ws_dashboard[f"H{row}"].value = status
    ws_dashboard[f"I{row}"].value = f'=COUNTIF(Invoices[InvoiceStatus],H{row})'
    ws_dashboard[f"H{row}"].font = body_font()
    ws_dashboard[f"I{row}"].font = body_font(bold=True)

# Chart source: collections trend (last 6 months)
style_header(ws_dashboard["H12"], "Month")
style_header(ws_dashboard["I12"], "Collected")
for idx, row in enumerate(range(13, 19)):
    if idx == 0:
        ws_dashboard[f"H{row}"].value = "=EOMONTH(TODAY(),-5)+1"
    else:
        ws_dashboard[f"H{row}"].value = f"=EDATE(H{row-1},1)"
    ws_dashboard[f"H{row}"].number_format = "mmm yyyy"
    ws_dashboard[f"I{row}"].value = f"=SUMPRODUCT((Payments[PaymentDate]>=H{row})*(Payments[PaymentDate]<EDATE(H{row},1))*Payments[Amount])"
    ws_dashboard[f"I{row}"].number_format = "#,##0.00"

# Chart 1: status distribution (doughnut with per-status brand colors)
status_chart = DoughnutChart()
status_chart.title = "Invoice Status Distribution"
status_chart.style = 2
status_chart.holeSize = 62
status_chart.firstSliceAng = 270
status_data = Reference(ws_dashboard, min_col=9, min_row=4, max_row=10)
status_cats = Reference(ws_dashboard, min_col=8, min_row=5, max_row=10)
status_chart.add_data(status_data, titles_from_data=True)
status_chart.set_categories(status_cats)
status_chart.height = 6
status_chart.width = 8.4
status_chart.dataLabels = DataLabelList()
status_chart.dataLabels.showVal = True
status_colors = ["74A56E", "D2A85E", "6E93B0", "C48A5A", "9CAABA", "D0D5DB"]
if status_chart.series:
    pts = []
    for idx, color in enumerate(status_colors):
        point = DataPoint(idx=idx)
        point.graphicalProperties = GraphicalProperties(solidFill=color)
        pts.append(point)
    status_chart.series[0].dPt = pts
ws_dashboard.add_chart(status_chart, "F4")

# Chart 2: monthly collections
collections_chart = LineChart()
collections_chart.title = "Collections Trend (Last 6 Months)"
collections_chart.style = 2
collections_chart.y_axis.title = "Amount"
collections_chart.x_axis.title = "Month"
trend_data = Reference(ws_dashboard, min_col=9, min_row=12, max_row=18)
trend_cats = Reference(ws_dashboard, min_col=8, min_row=13, max_row=18)
collections_chart.add_data(trend_data, titles_from_data=True)
collections_chart.set_categories(trend_cats)
collections_chart.height = 6
collections_chart.width = 8.4
collections_chart.dataLabels = DataLabelList()
collections_chart.dataLabels.showVal = False
if collections_chart.series:
    collections_chart.series[0].graphicalProperties.solidFill = "5E7A92"
    collections_chart.series[0].graphicalProperties.line.solidFill = "5E7A92"
    collections_chart.series[0].marker.symbol = "circle"
    collections_chart.series[0].marker.size = 7
ws_dashboard.add_chart(collections_chart, "F12")

# Overdue invoice table (legacy-compatible, no FILTER required)
ws_dashboard["A13"].value = "OVERDUE INVOICES"
ws_dashboard["A13"].font = Font(name=FONT_DEFAULT, bold=True, size=11, color="FFFFFF")
ws_dashboard["A13"].fill = hfill("8D6A4F")
ws_dashboard.merge_cells("A13:E13")
for ci, h in enumerate(["InvoiceID", "Client", "DueDate", "Balance Due", "Status"], start=1):
    style_header(ws_dashboard.cell(row=14, column=ci), h)

for r in range(15, 23):
    ws_dashboard[f"A{r}"].value = '=IFERROR(VLOOKUP(ROW()-14,Invoices!$P$4:$U$1000,2,FALSE),"")'
    ws_dashboard[f"B{r}"].value = '=IFERROR(VLOOKUP(ROW()-14,Invoices!$P$4:$U$1000,3,FALSE),"")'
    ws_dashboard[f"C{r}"].value = '=IFERROR(VLOOKUP(ROW()-14,Invoices!$P$4:$U$1000,4,FALSE),"")'
    ws_dashboard[f"D{r}"].value = '=IFERROR(VLOOKUP(ROW()-14,Invoices!$P$4:$U$1000,5,FALSE),"")'
    ws_dashboard[f"E{r}"].value = '=IFERROR(VLOOKUP(ROW()-14,Invoices!$P$4:$U$1000,6,FALSE),"")'
    ws_dashboard[f"C{r}"].number_format = "YYYY-MM-DD"
    ws_dashboard[f"D{r}"].number_format = "#,##0.00"
    for c in "ABCDE":
        ws_dashboard[f"{c}{r}"].font = body_font()
        ws_dashboard[f"{c}{r}"].border = thin_border()
ws_dashboard["A23"].value = '=IF(COUNTIF(Invoices[InvoiceStatus],"Overdue")=0,"No overdue invoices.","")'
ws_dashboard["A23"].font = Font(name=FONT_DEFAULT, italic=True, size=9, color="64748B")
ws_dashboard.merge_cells("A23:E23")

# Follow-up table (legacy-compatible, no FILTER required)
ws_dashboard["A24"].value = "FOLLOW-UPS DUE (Open)"
ws_dashboard["A24"].font = Font(name=FONT_DEFAULT, bold=True, size=11, color="FFFFFF")
ws_dashboard["A24"].fill = hfill("607D95")
ws_dashboard.merge_cells("A24:E24")
for ci, h in enumerate(["FollowUpID", "InvoiceID", "Next Date", "Channel", "Outcome"], start=1):
    style_header(ws_dashboard.cell(row=25, column=ci), h)

for r in range(26, 34):
    ws_dashboard[f"A{r}"].value = '=IFERROR(VLOOKUP(ROW()-25,FollowUps!$J$2:$O$1000,2,FALSE),"")'
    ws_dashboard[f"B{r}"].value = '=IFERROR(VLOOKUP(ROW()-25,FollowUps!$J$2:$O$1000,3,FALSE),"")'
    ws_dashboard[f"C{r}"].value = '=IFERROR(VLOOKUP(ROW()-25,FollowUps!$J$2:$O$1000,4,FALSE),"")'
    ws_dashboard[f"D{r}"].value = '=IFERROR(VLOOKUP(ROW()-25,FollowUps!$J$2:$O$1000,5,FALSE),"")'
    ws_dashboard[f"E{r}"].value = '=IFERROR(VLOOKUP(ROW()-25,FollowUps!$J$2:$O$1000,6,FALSE),"")'
    ws_dashboard[f"C{r}"].number_format = "YYYY-MM-DD"
    for c in "ABCDE":
        ws_dashboard[f"{c}{r}"].font = body_font()
        ws_dashboard[f"{c}{r}"].border = thin_border()
ws_dashboard["A34"].value = '=IF(COUNTIFS(FollowUps[NextFollowUpDate],"<="&TODAY(),FollowUps[ResolvedFlag],"<>Yes")=0,"No follow-ups due.","")'
ws_dashboard["A34"].font = Font(name=FONT_DEFAULT, italic=True, size=9, color="64748B")
ws_dashboard.merge_cells("A34:E34")

# Recent payments table (last entered rows)
ws_dashboard["A35"].value = "RECENT PAYMENTS"
ws_dashboard["A35"].font = Font(name=FONT_DEFAULT, bold=True, size=11, color="FFFFFF")
ws_dashboard["A35"].fill = hfill("668474")
ws_dashboard.merge_cells("A35:E35")
for ci, h in enumerate(["PaymentID", "InvoiceID", "Date", "Amount", "Method"], start=1):
    style_header(ws_dashboard.cell(row=36, column=ci), h)

for r in range(37, 45):
    ws_dashboard[f"A{r}"].value = '=IFERROR(VLOOKUP(ROW()-36,Payments!$H$2:$M$1000,2,FALSE),"")'
    ws_dashboard[f"B{r}"].value = '=IFERROR(VLOOKUP(ROW()-36,Payments!$H$2:$M$1000,3,FALSE),"")'
    ws_dashboard[f"C{r}"].value = '=IFERROR(VLOOKUP(ROW()-36,Payments!$H$2:$M$1000,4,FALSE),"")'
    ws_dashboard[f"D{r}"].value = '=IFERROR(VLOOKUP(ROW()-36,Payments!$H$2:$M$1000,5,FALSE),"")'
    ws_dashboard[f"E{r}"].value = '=IFERROR(VLOOKUP(ROW()-36,Payments!$H$2:$M$1000,6,FALSE),"")'
    ws_dashboard[f"C{r}"].number_format = "YYYY-MM-DD"
    ws_dashboard[f"D{r}"].number_format = "#,##0.00"
    for c in "ABCDE":
        ws_dashboard[f"{c}{r}"].font = body_font()
        ws_dashboard[f"{c}{r}"].border = thin_border()

# Dashboard surface + card framing for a cleaner template-like look.
style_sheet_surface(ws_dashboard, "A1:I45")
style_card(ws_dashboard, "A1:I3", alt=True)
style_card(ws_dashboard, "A4:D10")
style_card(ws_dashboard, "F4:I10", alt=True)
style_card(ws_dashboard, "F12:I18", alt=True)
style_card(ws_dashboard, "A13:E23")
style_card(ws_dashboard, "A24:E34")
style_card(ws_dashboard, "A35:E45")

# Re-apply key title fills after card pass.
for c in range(1, 10):
    ws_dashboard.cell(row=1, column=c).fill = hfill(C_HERO_BG)
    ws_dashboard.cell(row=2, column=c).fill = hfill(C_HERO_BG_2)
    ws_dashboard.cell(row=3, column=c).fill = hfill(C_HERO_BG_2)
ws_dashboard["A4"].fill = hfill("607D95")
ws_dashboard["A13"].fill = hfill("8D6A4F")
ws_dashboard["A24"].fill = hfill("607D95")
ws_dashboard["A35"].fill = hfill("668474")
ws_dashboard["A7"].fill = hfill(C_WARNING)
ws_dashboard["C7"].font = Font(name=FONT_DEFAULT, bold=True, size=15, color="B91C1C")
ws_dashboard["C7"].fill = hfill("FFE9E5")
style_header(ws_dashboard["H4"], "Status")
style_header(ws_dashboard["I4"], "Count")
style_header(ws_dashboard["H12"], "Month")
style_header(ws_dashboard["I12"], "Collected")
for ci, h in enumerate(["InvoiceID", "Client", "DueDate", "Balance Due", "Status"], start=1):
    style_header(ws_dashboard.cell(row=14, column=ci), h)
for ci, h in enumerate(["FollowUpID", "InvoiceID", "Next Date", "Channel", "Outcome"], start=1):
    style_header(ws_dashboard.cell(row=25, column=ci), h)
for ci, h in enumerate(["PaymentID", "InvoiceID", "Date", "Amount", "Method"], start=1):
    style_header(ws_dashboard.cell(row=36, column=ci), h)

# Re-apply KPI contrast fills and right alignment after card styling pass.
for row, _, _, _ in metrics:
    ws_dashboard[f"A{row}"].fill = hfill(C_PANEL_ALT if row % 2 == 0 else C_PANEL)
    ws_dashboard[f"B{row}"].fill = hfill(C_PANEL_ALT if row % 2 == 0 else C_PANEL)
    ws_dashboard[f"C{row}"].fill = hfill(C_KPI_VALUE)
    ws_dashboard[f"D{row}"].fill = hfill(C_KPI_VALUE)
    ws_dashboard[f"C{row}"].alignment = Alignment(horizontal="right", vertical="center")
ws_dashboard["A7"].fill = hfill(C_WARNING)
ws_dashboard["C7"].fill = hfill("FFE9E5")

# Re-apply section accents and soft zebra transitions.
for c in "HI":
    ws_dashboard[f"{c}4"].fill = hfill("607D95")
    ws_dashboard[f"{c}12"].fill = hfill("668474")
for c in "ABCDE":
    ws_dashboard[f"{c}14"].fill = hfill("8D6A4F")
    ws_dashboard[f"{c}25"].fill = hfill("607D95")
    ws_dashboard[f"{c}36"].fill = hfill("668474")
for r in range(15, 23):
    for c in "ABCDE":
        ws_dashboard[f"{c}{r}"].fill = hfill("FBFCFD" if r % 2 else "F3F7FA")
for r in range(26, 34):
    for c in "ABCDE":
        ws_dashboard[f"{c}{r}"].fill = hfill("FBFCFD" if r % 2 else "F3F7FA")
for r in range(37, 45):
    for c in "ABCDE":
        ws_dashboard[f"{c}{r}"].fill = hfill("FBFCFD" if r % 2 else "F3F7FA")

# Section-specific header accents for stronger visual hierarchy.
for c in "HI":
    ws_dashboard[f"{c}4"].fill = hfill("607D95")
    ws_dashboard[f"{c}12"].fill = hfill("668474")
for c in "ABCDE":
    ws_dashboard[f"{c}14"].fill = hfill("8D6A4F")
    ws_dashboard[f"{c}25"].fill = hfill("607D95")
    ws_dashboard[f"{c}36"].fill = hfill("668474")

# Gentle row transitions in detail tables.
for r in range(15, 23):
    for c in "ABCDE":
        ws_dashboard[f"{c}{r}"].fill = hfill("FBFCFD" if r % 2 else "F3F7FA")
for r in range(26, 34):
    for c in "ABCDE":
        ws_dashboard[f"{c}{r}"].fill = hfill("FBFCFD" if r % 2 else "F3F7FA")
for r in range(37, 45):
    for c in "ABCDE":
        ws_dashboard[f"{c}{r}"].fill = hfill("FBFCFD" if r % 2 else "F3F7FA")

set_col_width(ws_dashboard, "A", 17)
set_col_width(ws_dashboard, "B", 22)
set_col_width(ws_dashboard, "C", 14)
set_col_width(ws_dashboard, "D", 14)
set_col_width(ws_dashboard, "E", 14)
set_col_width(ws_dashboard, "F", 2)
set_col_width(ws_dashboard, "G", 2)
set_col_width(ws_dashboard, "H", 13)
set_col_width(ws_dashboard, "I", 14)
for col in ("K", "L", "M"):
    ws_dashboard.column_dimensions[col].hidden = True

ws_dashboard.protection.sheet = True
ws_dashboard.protection.password = PASSWORD
ws_dashboard.protection.enable()

# ---------------------------------------------------------------------------
# 10. INVOICE_PRINT SHEET
# ---------------------------------------------------------------------------
ws_invprint.sheet_view.showGridLines = False

ws_invprint["A2"].value = "Select Invoice ID:"
ws_invprint["A2"].font = Font(name=FONT_DEFAULT, bold=True, size=11)
ws_invprint["A2"].fill = hfill(C_ACCENT_SOFT)

ws_invprint["B2"].value = None
ws_invprint["B2"].font = Font(name=FONT_DEFAULT, bold=True, size=12, color="355A74")
ws_invprint["B2"].fill = hfill("FFF0C7")
ws_invprint["B2"].border = medium_border("6E8FAA")
ws_invprint["B2"].protection = Protection(locked=False)

ws_invprint["C2"].value = "Use the dropdown to preview or export an invoice. Create and edit records from the sidebar, not on this print tab."
ws_invprint["C2"].font = Font(name=FONT_DEFAULT, italic=True, size=9, color="888888")
ws_invprint.merge_cells("C2:H2")

from openpyxl.workbook.defined_name import DefinedName
dn = DefinedName("print_invoice_id", attr_text="'Invoice_Print'!$B$2")
wb.defined_names["print_invoice_id"] = dn

dv_print_invoice = list_validation("Invoices!$A$4:$A$1000")
ws_invprint.add_data_validation(dv_print_invoice)
dv_print_invoice.sqref = "B2"

# Helpers for legacy-compatible lookups
ws_invprint["J5"].value = '=IF($B$2="","",IFERROR(MATCH($B$2,Invoices[InvoiceID],0),""))'
ws_invprint["J6"].value = '=IF(J5="","",IFERROR(MATCH(INDEX(Invoices[ClientID],J5),Clients[ClientID],0),""))'

# Header and company block
ws_invprint["A5"].value = '=IFERROR(VLOOKUP("BusinessName",Settings[[Key]:[Value]],2,0),"")'
ws_invprint["A5"].font = Font(name=FONT_DISPLAY, bold=True, size=20, color="243447")
ws_invprint.merge_cells("A5:D5")
ws_invprint["A6"].value = '=IFERROR(VLOOKUP("BusinessTagline",Settings[[Key]:[Value]],2,0),"")'
ws_invprint["A6"].font = Font(name=FONT_DEFAULT, italic=True, size=11, color="4F6474")
ws_invprint.merge_cells("A6:D6")
ws_invprint["A7"].value = '=IFERROR(VLOOKUP("AddressLine1",Settings[[Key]:[Value]],2,0),"")'
ws_invprint["A8"].value = '=IFERROR(VLOOKUP("AddressLine2",Settings[[Key]:[Value]],2,0),"")'
ws_invprint["A9"].value = '=IFERROR(VLOOKUP("City",Settings[[Key]:[Value]],2,0)&", "&VLOOKUP("State",Settings[[Key]:[Value]],2,0)&" "&VLOOKUP("PostalCode",Settings[[Key]:[Value]],2,0),"")'
ws_invprint["A10"].value = '=IFERROR(VLOOKUP("Email",Settings[[Key]:[Value]],2,0)&"  |  "&VLOOKUP("Phone",Settings[[Key]:[Value]],2,0),"")'

ws_invprint["F5"].value = '=IF($B$2="","INVOICE",IFERROR(INDEX(Invoices[DocType],J5),"INVOICE"))'
ws_invprint["F5"].font = Font(name=FONT_DISPLAY, bold=True, size=22, color="3F5668")
ws_invprint["F5"].alignment = Alignment(horizontal="right")
ws_invprint.merge_cells("F5:H5")
ws_invprint["F6"].value = '=IF($B$2="","Choose an Invoice ID above",$B$2)'
ws_invprint["F6"].font = Font(name=FONT_DEFAULT, bold=True, size=13, color="355A74")
ws_invprint["F6"].alignment = Alignment(horizontal="right")
ws_invprint.merge_cells("F6:H6")

for label, row, colname in [("Date:", 7, "IssueDate"), ("Due:", 8, "DueDate"), ("Terms:", 9, "PaymentTerms")]:
    ws_invprint[f"F{row}"].value = label
    ws_invprint[f"F{row}"].alignment = Alignment(horizontal="right")
    ws_invprint[f"G{row}"].value = f'=IF($B$2="","",IFERROR(INDEX(Invoices[{colname}],J5),""))'
    ws_invprint.merge_cells(f"G{row}:H{row}")
ws_invprint["G7"].number_format = "YYYY-MM-DD"
ws_invprint["G8"].number_format = "YYYY-MM-DD"

ws_invprint["A12"].fill = hfill(C_HEADER_BG)
ws_invprint.merge_cells("A12:H12")
ws_invprint.row_dimensions[12].height = 3
ws_invprint["A14"].value = "BILL TO"
ws_invprint["A14"].font = Font(name=FONT_DEFAULT, bold=True, size=9, color="607D95")
ws_invprint["A15"].value = '=IF($B$2="","",IFERROR(INDEX(Clients[ClientName],J6),""))'
ws_invprint["A16"].value = '=IF($B$2="","",IFERROR(INDEX(Clients[ContactName],J6),""))'
ws_invprint["A17"].value = '=IF($B$2="","",IFERROR(INDEX(Clients[AddressLine1],J6),""))'
ws_invprint["A18"].value = '=IF($B$2="","",IFERROR(INDEX(Clients[AddressLine2],J6),""))'
ws_invprint["A19"].value = '=IF($B$2="","",IFERROR(INDEX(Clients[City],J6)&", "&INDEX(Clients[State],J6)&"  "&INDEX(Clients[PostalCode],J6),""))'
ws_invprint["A15"].font = Font(name=FONT_DEFAULT, bold=True, size=12)
for r in (16, 17, 18, 19):
    ws_invprint[f"A{r}"].font = Font(name=FONT_DEFAULT, size=10)
for r in (15, 16, 17, 18, 19):
    ws_invprint.merge_cells(f"A{r}:D{r}")

LINE_HDR_ROW = 23
line_item_hdrs = ["Description", "Qty", "Unit", "Rate", "Discount %", "Tax %", "Line Total"]
for i, h in enumerate(line_item_hdrs, start=1):
    style_header(ws_invprint.cell(row=LINE_HDR_ROW, column=i), h)
ws_invprint["A22"].value = '=IF(B2="","Choose an Invoice ID above to preview it.",IF(COUNTIF(Invoice_Lines[InvoiceID],$B$2)=0,"This invoice has no line items yet. Add them from the sidebar before printing.",""))'
ws_invprint["A22"].font = Font(name=FONT_DEFAULT, italic=True, size=9, color="64748B")
ws_invprint.merge_cells("A22:G22")

LINES_START_ROW = 24
LINES_END_ROW = 39
for r in range(LINES_START_ROW, LINES_END_ROW + 1):
    lookup_key = f'$B$2&"|"&TEXT(ROW()-23,"000000")'
    ws_invprint[f"A{r}"].value = f'=IF($B$2="","",IFERROR(VLOOKUP({lookup_key},Invoice_Lines!$O$2:$V$2000,2,FALSE),""))'
    ws_invprint[f"B{r}"].value = f'=IF($B$2="","",IFERROR(VLOOKUP({lookup_key},Invoice_Lines!$O$2:$V$2000,3,FALSE),""))'
    ws_invprint[f"C{r}"].value = f'=IF($B$2="","",IFERROR(VLOOKUP({lookup_key},Invoice_Lines!$O$2:$V$2000,4,FALSE),""))'
    ws_invprint[f"D{r}"].value = f'=IF($B$2="","",IFERROR(VLOOKUP({lookup_key},Invoice_Lines!$O$2:$V$2000,5,FALSE),""))'
    ws_invprint[f"E{r}"].value = f'=IF($B$2="","",IFERROR(VLOOKUP({lookup_key},Invoice_Lines!$O$2:$V$2000,6,FALSE),""))'
    ws_invprint[f"F{r}"].value = f'=IF($B$2="","",IFERROR(VLOOKUP({lookup_key},Invoice_Lines!$O$2:$V$2000,7,FALSE),""))'
    ws_invprint[f"G{r}"].value = f'=IF($B$2="","",IFERROR(VLOOKUP({lookup_key},Invoice_Lines!$O$2:$V$2000,8,FALSE),""))'
    ws_invprint[f"D{r}"].number_format = "#,##0.00"
    ws_invprint[f"E{r}"].number_format = "0.00"
    ws_invprint[f"F{r}"].number_format = "0.00"
    ws_invprint[f"G{r}"].number_format = "#,##0.00"
    for c in "ABCDEFG":
        ws_invprint[f"{c}{r}"].font = Font(name=FONT_DEFAULT, size=10)
        ws_invprint[f"{c}{r}"].border = thin_border()

TOTALS_ROW = 42
ws_invprint[f"E{TOTALS_ROW}"].value = "Invoice Total:"
ws_invprint[f"E{TOTALS_ROW}"].font = Font(name=FONT_DEFAULT, bold=True, size=11)
ws_invprint[f"E{TOTALS_ROW}"].alignment = Alignment(horizontal="right")
ws_invprint.merge_cells(f"E{TOTALS_ROW}:F{TOTALS_ROW}")
ws_invprint[f"G{TOTALS_ROW}"].value = '=IF($B$2="","",IFERROR(VLOOKUP("CurrencySymbol",Settings[[Key]:[Value]],2,0)&TEXT(INDEX(Invoices[InvoiceTotal],J5),"#,##0.00"),""))'
ws_invprint[f"G{TOTALS_ROW}"].font = Font(name=FONT_DEFAULT, bold=True, size=11)
ws_invprint[f"G{TOTALS_ROW}"].alignment = Alignment(horizontal="right")
ws_invprint[f"G{TOTALS_ROW}"].fill = hfill("E8F1F7")

ws_invprint[f"E{TOTALS_ROW+1}"].value = "Amount Paid:"
ws_invprint[f"E{TOTALS_ROW+1}"].font = Font(name=FONT_DEFAULT, size=11)
ws_invprint[f"E{TOTALS_ROW+1}"].alignment = Alignment(horizontal="right")
ws_invprint.merge_cells(f"E{TOTALS_ROW+1}:F{TOTALS_ROW+1}")
ws_invprint[f"G{TOTALS_ROW+1}"].value = '=IF($B$2="","",IFERROR(VLOOKUP("CurrencySymbol",Settings[[Key]:[Value]],2,0)&TEXT(INDEX(Invoices[TotalPaid],J5),"#,##0.00"),""))'
ws_invprint[f"G{TOTALS_ROW+1}"].font = Font(name=FONT_DEFAULT, size=11)
ws_invprint[f"G{TOTALS_ROW+1}"].alignment = Alignment(horizontal="right")
ws_invprint[f"G{TOTALS_ROW+1}"].fill = hfill("F2F7FB")

ws_invprint[f"E{TOTALS_ROW+2}"].value = "Balance Due:"
ws_invprint[f"E{TOTALS_ROW+2}"].font = Font(name=FONT_DEFAULT, bold=True, size=13)
ws_invprint[f"E{TOTALS_ROW+2}"].alignment = Alignment(horizontal="right")
ws_invprint.merge_cells(f"E{TOTALS_ROW+2}:F{TOTALS_ROW+2}")
ws_invprint[f"G{TOTALS_ROW+2}"].value = '=IF($B$2="","",IFERROR(VLOOKUP("CurrencySymbol",Settings[[Key]:[Value]],2,0)&TEXT(INDEX(Invoices[BalanceDue],J5),"#,##0.00"),""))'
ws_invprint[f"G{TOTALS_ROW+2}"].font = Font(name=FONT_DEFAULT, bold=True, size=13, color="B71C1C")
ws_invprint[f"G{TOTALS_ROW+2}"].alignment = Alignment(horizontal="right")
ws_invprint[f"G{TOTALS_ROW+2}"].fill = hfill("FFE9E5")

ws_invprint[f"A{TOTALS_ROW+5}"].value = '=IF($B$2="","",IFERROR(INDEX(Invoices[ClientNote],J5),""))'
ws_invprint[f"A{TOTALS_ROW+5}"].font = Font(name=FONT_DEFAULT, italic=True, size=10, color="555555")
ws_invprint.merge_cells(f"A{TOTALS_ROW+5}:H{TOTALS_ROW+5}")

for col_letter, width in zip("ABCDEFGH", [34, 7, 8, 11, 11, 9, 14, 14]):
    set_col_width(ws_invprint, col_letter, width)
for col in ("J", "K"):
    ws_invprint.column_dimensions[col].hidden = True

style_sheet_surface(ws_invprint, f"A1:H{TOTALS_ROW+7}")
style_card(ws_invprint, f"A4:H{TOTALS_ROW+6}")
ws_invprint["A2"].fill = hfill(C_ACCENT_SOFT)
ws_invprint["B2"].fill = hfill("FFF0C7")
ws_invprint["A12"].fill = hfill(C_ACCENT)
for i, h in enumerate(line_item_hdrs, start=1):
    style_header(ws_invprint.cell(row=LINE_HDR_ROW, column=i), h)
for c in "ABCDEFG":
    ws_invprint[f"{c}{LINE_HDR_ROW}"].fill = hfill("607D95")
for c in "ABCDEFGH":
    ws_invprint[f"{c}4"].fill = hfill("E3EDF4")

ws_invprint.print_area = f"A1:H{TOTALS_ROW+7}"
ws_invprint.page_setup.paperSize = ws_invprint.PAPERSIZE_LETTER
ws_invprint.page_setup.orientation = "portrait"
ws_invprint.page_setup.fitToPage = True
ws_invprint.page_setup.fitToWidth = 1
ws_invprint.page_setup.fitToHeight = 0
ws_invprint.print_gridlines = False
ws_invprint.sheet_view.showGridLines = False
ws_invprint.protection.sheet = True
ws_invprint.protection.password = PASSWORD
ws_invprint.protection.enable()
ws_invprint["B2"].protection = Protection(locked=False)

# ---------------------------------------------------------------------------
# 11. ESTIMATE_PRINT SHEET
# ---------------------------------------------------------------------------
ws_estprint.sheet_view.showGridLines = False

ws_estprint["A2"].value = "Select Estimate ID:"
ws_estprint["A2"].font = Font(name=FONT_DEFAULT, bold=True, size=11)
ws_estprint["A2"].fill = hfill(C_ACCENT_SOFT)
ws_estprint["B2"].value = None
ws_estprint["B2"].font = Font(name=FONT_DEFAULT, bold=True, size=12, color="355A74")
ws_estprint["B2"].fill = hfill("FFF0C7")
ws_estprint["B2"].border = medium_border("6E8FAA")
ws_estprint["B2"].protection = Protection(locked=False)
ws_estprint["C2"].value = "Use the dropdown to preview or export an estimate. Create and edit records from the sidebar, not on this print tab."
ws_estprint["C2"].font = Font(name=FONT_DEFAULT, italic=True, size=9, color="888888")
ws_estprint.merge_cells("C2:H2")

dn_est = DefinedName("print_estimate_id", attr_text="'Estimate_Print'!$B$2")
wb.defined_names["print_estimate_id"] = dn_est
dv_print_est = list_validation("Invoices!$A$4:$A$1000")
ws_estprint.add_data_validation(dv_print_est)
dv_print_est.sqref = "B2"

ws_estprint["J5"].value = '=IF($B$2="","",IFERROR(MATCH($B$2,Invoices[InvoiceID],0),""))'
ws_estprint["J6"].value = '=IF(J5="","",IFERROR(MATCH(INDEX(Invoices[ClientID],J5),Clients[ClientID],0),""))'

for row_src, row_dst in [(5, 5), (6, 6), (7, 7), (8, 8), (9, 9), (10, 10)]:
    src_cell = ws_invprint.cell(row=row_src, column=1)
    dst_cell = ws_estprint.cell(row=row_dst, column=1)
    dst_cell.value = src_cell.value
    dst_cell.font = Font(name=FONT_DEFAULT, size=src_cell.font.size or 10, italic=src_cell.font.italic)
ws_estprint.merge_cells("A5:D5")
ws_estprint.merge_cells("A6:D6")

ws_estprint["F5"].value = "ESTIMATE"
ws_estprint["F5"].font = Font(name=FONT_DISPLAY, bold=True, size=22, color="3F5668")
ws_estprint["F5"].alignment = Alignment(horizontal="right")
ws_estprint.merge_cells("F5:H5")
ws_estprint["F6"].value = '=IF($B$2="","Choose an Estimate ID above",$B$2)'
ws_estprint["F6"].font = Font(name=FONT_DEFAULT, bold=True, size=13, color="355A74")
ws_estprint["F6"].alignment = Alignment(horizontal="right")
ws_estprint.merge_cells("F6:H6")

ws_estprint["F7"].value = "Date:"
ws_estprint["F7"].alignment = Alignment(horizontal="right")
ws_estprint["G7"].value = '=IF($B$2="","",IFERROR(INDEX(Invoices[IssueDate],J5),""))'
ws_estprint["G7"].number_format = "YYYY-MM-DD"
ws_estprint.merge_cells("G7:H7")
ws_estprint["F8"].value = "Valid Until:"
ws_estprint["F8"].alignment = Alignment(horizontal="right")
ws_estprint["G8"].value = '=IF($B$2="","",IFERROR(INDEX(Invoices[DueDate],J5),""))'
ws_estprint["G8"].number_format = "YYYY-MM-DD"
ws_estprint.merge_cells("G8:H8")
ws_estprint["F9"].value = "Type Check:"
ws_estprint["F9"].alignment = Alignment(horizontal="right")
ws_estprint["G9"].value = '=IF($B$2="","",IF(IFERROR(INDEX(Invoices[DocType],J5),"")="Estimate","OK","Selected ID is not an Estimate"))'
ws_estprint["G9"].font = Font(name=FONT_DEFAULT, size=9, color="B45309")
ws_estprint.merge_cells("G9:H9")

ws_estprint["A12"].fill = hfill(C_HEADER_BG)
ws_estprint.merge_cells("A12:H12")
ws_estprint.row_dimensions[12].height = 3
ws_estprint["A14"].value = "PREPARED FOR"
ws_estprint["A14"].font = Font(name=FONT_DEFAULT, bold=True, size=9, color="607D95")
ws_estprint["A15"].value = '=IF($B$2="","",IFERROR(INDEX(Clients[ClientName],J6),""))'
ws_estprint["A16"].value = '=IF($B$2="","",IFERROR(INDEX(Clients[ContactName],J6),""))'
ws_estprint["A15"].font = Font(name=FONT_DEFAULT, bold=True, size=12)
ws_estprint["A16"].font = Font(name=FONT_DEFAULT, size=10)
ws_estprint.merge_cells("A15:D15")
ws_estprint.merge_cells("A16:D16")

EST_LINE_HDR_ROW = 23
for i, h in enumerate(["Description", "Qty", "Unit", "Rate", "Discount %", "Tax %", "Estimated Total"], start=1):
    style_header(ws_estprint.cell(row=EST_LINE_HDR_ROW, column=i), h)
ws_estprint["A22"].value = '=IF(B2="","Choose an Estimate ID above to preview it.",IF(COUNTIF(Invoice_Lines[InvoiceID],$B$2)=0,"This estimate has no line items yet. Add them from the sidebar before printing.",""))'
ws_estprint["A22"].font = Font(name=FONT_DEFAULT, italic=True, size=9, color="64748B")
ws_estprint.merge_cells("A22:G22")

EST_LINES_ROW = 24
EST_LINES_END = 39
for r in range(EST_LINES_ROW, EST_LINES_END + 1):
    lookup_key = f'$B$2&"|"&TEXT(ROW()-23,"000000")'
    ws_estprint[f"A{r}"].value = f'=IF($B$2="","",IFERROR(VLOOKUP({lookup_key},Invoice_Lines!$O$2:$V$2000,2,FALSE),""))'
    ws_estprint[f"B{r}"].value = f'=IF($B$2="","",IFERROR(VLOOKUP({lookup_key},Invoice_Lines!$O$2:$V$2000,3,FALSE),""))'
    ws_estprint[f"C{r}"].value = f'=IF($B$2="","",IFERROR(VLOOKUP({lookup_key},Invoice_Lines!$O$2:$V$2000,4,FALSE),""))'
    ws_estprint[f"D{r}"].value = f'=IF($B$2="","",IFERROR(VLOOKUP({lookup_key},Invoice_Lines!$O$2:$V$2000,5,FALSE),""))'
    ws_estprint[f"E{r}"].value = f'=IF($B$2="","",IFERROR(VLOOKUP({lookup_key},Invoice_Lines!$O$2:$V$2000,6,FALSE),""))'
    ws_estprint[f"F{r}"].value = f'=IF($B$2="","",IFERROR(VLOOKUP({lookup_key},Invoice_Lines!$O$2:$V$2000,7,FALSE),""))'
    ws_estprint[f"G{r}"].value = f'=IF($B$2="","",IFERROR(VLOOKUP({lookup_key},Invoice_Lines!$O$2:$V$2000,8,FALSE),""))'
    ws_estprint[f"D{r}"].number_format = "#,##0.00"
    ws_estprint[f"E{r}"].number_format = "0.00"
    ws_estprint[f"F{r}"].number_format = "0.00"
    ws_estprint[f"G{r}"].number_format = "#,##0.00"
    for c in "ABCDEFG":
        ws_estprint[f"{c}{r}"].font = Font(name=FONT_DEFAULT, size=10)
        ws_estprint[f"{c}{r}"].border = thin_border()

EST_TOTALS_ROW = 42
ws_estprint[f"E{EST_TOTALS_ROW}"].value = "Estimate Total:"
ws_estprint[f"E{EST_TOTALS_ROW}"].font = Font(name=FONT_DEFAULT, bold=True, size=12)
ws_estprint[f"E{EST_TOTALS_ROW}"].alignment = Alignment(horizontal="right")
ws_estprint.merge_cells(f"E{EST_TOTALS_ROW}:F{EST_TOTALS_ROW}")
ws_estprint[f"G{EST_TOTALS_ROW}"].value = '=IF($B$2="","",IFERROR(VLOOKUP("CurrencySymbol",Settings[[Key]:[Value]],2,0)&TEXT(INDEX(Invoices[InvoiceTotal],J5),"#,##0.00"),""))'
ws_estprint[f"G{EST_TOTALS_ROW}"].font = Font(name=FONT_DEFAULT, bold=True, size=12)
ws_estprint[f"G{EST_TOTALS_ROW}"].alignment = Alignment(horizontal="right")
ws_estprint[f"G{EST_TOTALS_ROW}"].fill = hfill("E8F1F7")
ws_estprint[f"A{EST_TOTALS_ROW+3}"].value = '=IF($B$2="","",IFERROR(INDEX(Invoices[ClientNote],J5),""))'
ws_estprint[f"A{EST_TOTALS_ROW+3}"].font = Font(name=FONT_DEFAULT, italic=True, size=10, color="555555")
ws_estprint.merge_cells(f"A{EST_TOTALS_ROW+3}:H{EST_TOTALS_ROW+3}")

for col_letter, width in zip("ABCDEFGH", [34, 7, 8, 11, 11, 9, 14, 14]):
    set_col_width(ws_estprint, col_letter, width)
for col in ("J", "K"):
    ws_estprint.column_dimensions[col].hidden = True

style_sheet_surface(ws_estprint, f"A1:H{EST_TOTALS_ROW+5}")
style_card(ws_estprint, f"A4:H{EST_TOTALS_ROW+4}")
ws_estprint["A2"].fill = hfill(C_ACCENT_SOFT)
ws_estprint["B2"].fill = hfill("FFF0C7")
ws_estprint["A12"].fill = hfill(C_ACCENT)
for i, h in enumerate(["Description", "Qty", "Unit", "Rate", "Discount %", "Tax %", "Estimated Total"], start=1):
    style_header(ws_estprint.cell(row=EST_LINE_HDR_ROW, column=i), h)
for c in "ABCDEFG":
    ws_estprint[f"{c}{EST_LINE_HDR_ROW}"].fill = hfill("607D95")
for c in "ABCDEFGH":
    ws_estprint[f"{c}4"].fill = hfill("E3EDF4")

ws_estprint.print_area = f"A1:H{EST_TOTALS_ROW+5}"
ws_estprint.page_setup.paperSize = ws_estprint.PAPERSIZE_LETTER
ws_estprint.page_setup.orientation = "portrait"
ws_estprint.page_setup.fitToPage = True
ws_estprint.page_setup.fitToWidth = 1
ws_estprint.page_setup.fitToHeight = 0
ws_estprint.print_gridlines = False
ws_estprint.sheet_view.showGridLines = False
ws_estprint.protection.sheet = True
ws_estprint.protection.password = PASSWORD
ws_estprint.protection.enable()
ws_estprint["B2"].protection = Protection(locked=False)

# ---------------------------------------------------------------------------
# 12. REMINDER_PRINT SHEET
# ---------------------------------------------------------------------------
ws_remprint.sheet_view.showGridLines = False

ws_remprint["A2"].value = "Select Invoice ID:"
ws_remprint["A2"].font = Font(name=FONT_DEFAULT, bold=True, size=11)
ws_remprint["A2"].fill = hfill(C_ACCENT_SOFT)
ws_remprint["B2"].value = None
ws_remprint["B2"].font = Font(name=FONT_DEFAULT, bold=True, size=12, color="355A74")
ws_remprint["B2"].fill = hfill("FFF0C7")
ws_remprint["B2"].border = medium_border("6E8FAA")
ws_remprint["B2"].protection = Protection(locked=False)
ws_remprint["C2"].value = "Select an unpaid InvoiceID to generate a reminder. This tab is output-only; use the sidebar for data entry."
ws_remprint["C2"].font = Font(name=FONT_DEFAULT, italic=True, size=9, color="888888")
ws_remprint.merge_cells("C2:H2")

dn_rem = DefinedName("print_reminder_id", attr_text="'Reminder_Print'!$B$2")
wb.defined_names["print_reminder_id"] = dn_rem
dv_print_rem = list_validation("Invoices!$A$4:$A$1000")
ws_remprint.add_data_validation(dv_print_rem)
dv_print_rem.sqref = "B2"

ws_remprint["J5"].value = '=IF($B$2="","",IFERROR(MATCH($B$2,Invoices[InvoiceID],0),""))'
ws_remprint["J6"].value = '=IF(J5="","",IFERROR(MATCH(INDEX(Invoices[ClientID],J5),Clients[ClientID],0),""))'

for row_src, row_dst in [(5, 5), (6, 6), (7, 7), (8, 8), (9, 9), (10, 10)]:
    src_cell = ws_invprint.cell(row=row_src, column=1)
    dst_cell = ws_remprint.cell(row=row_dst, column=1)
    dst_cell.value = src_cell.value
    dst_cell.font = Font(name=FONT_DEFAULT, size=src_cell.font.size or 10, italic=src_cell.font.italic)
ws_remprint.merge_cells("A5:D5")
ws_remprint.merge_cells("A6:D6")

ws_remprint["F5"].value = "PAYMENT REMINDER"
ws_remprint["F5"].font = Font(name=FONT_DISPLAY, bold=True, size=22, color="8D6A4F")
ws_remprint["F5"].alignment = Alignment(horizontal="right")
ws_remprint.merge_cells("F5:H5")
ws_remprint["F6"].value = '=IF($B$2="","Choose an Invoice ID above",$B$2)'
ws_remprint["F6"].font = Font(name=FONT_DEFAULT, bold=True, size=13, color="8D6A4F")
ws_remprint["F6"].alignment = Alignment(horizontal="right")
ws_remprint.merge_cells("F6:H6")

for label, row, formula in [
    ("Reminder Date:", 7, "=TODAY()"),
    ("Original Due:", 8, '=IF($B$2="","",IFERROR(INDEX(Invoices[DueDate],J5),""))'),
    ("Days Overdue:", 9, '=IF($B$2="","",MAX(0,TODAY()-IFERROR(INDEX(Invoices[DueDate],J5),TODAY())))'),
    ("Status:", 10, '=IF($B$2="","",IFERROR(INDEX(Invoices[InvoiceStatus],J5),""))'),
]:
    ws_remprint[f"F{row}"].value = label
    ws_remprint[f"F{row}"].alignment = Alignment(horizontal="right")
    ws_remprint[f"G{row}"].value = formula
    ws_remprint.merge_cells(f"G{row}:H{row}")
ws_remprint["G7"].number_format = "YYYY-MM-DD"
ws_remprint["G8"].number_format = "YYYY-MM-DD"

ws_remprint["A12"].fill = hfill(C_HEADER_BG)
ws_remprint.merge_cells("A12:H12")
ws_remprint.row_dimensions[12].height = 3
ws_remprint["A14"].value = "REMINDER TO"
ws_remprint["A14"].font = Font(name=FONT_DEFAULT, bold=True, size=9, color="607D95")
ws_remprint["A15"].value = '=IF($B$2="","",IFERROR(INDEX(Clients[ClientName],J6),""))'
ws_remprint["A16"].value = '=IF($B$2="","",IFERROR(INDEX(Clients[ContactName],J6),""))'
ws_remprint["A17"].value = '=IF($B$2="","",IFERROR(INDEX(Clients[AddressLine1],J6),""))'
ws_remprint["A18"].value = '=IF($B$2="","",IFERROR(INDEX(Clients[AddressLine2],J6),""))'
ws_remprint["A19"].value = '=IF($B$2="","",IFERROR(INDEX(Clients[City],J6)&", "&INDEX(Clients[State],J6)&"  "&INDEX(Clients[PostalCode],J6),""))'
ws_remprint["A15"].font = Font(name=FONT_DEFAULT, bold=True, size=12)
for r in (16, 17, 18, 19):
    ws_remprint[f"A{r}"].font = Font(name=FONT_DEFAULT, size=10)
    ws_remprint.merge_cells(f"A{r}:D{r}")
ws_remprint.merge_cells("A15:D15")

for row in range(22, 27):
    ws_remprint.merge_cells(f"A{row}:H{row}")
    ws_remprint[f"A{row}"].font = Font(name=FONT_DEFAULT, size=10)
    ws_remprint[f"A{row}"].alignment = Alignment(wrap_text=True, vertical="top")

ws_remprint["A22"].value = '=IF($B$2="","Choose an Invoice ID above to prepare a reminder.",IF(IFERROR(INDEX(Invoices[BalanceDue],J5),0)<=0,"The selected invoice has no outstanding balance.","Dear "&IFERROR(INDEX(Clients[ContactName],J6),IFERROR(INDEX(Clients[ClientName],J6),"Client"))&","))'
ws_remprint["A23"].value = '=IF($B$2="","",IF(IFERROR(INDEX(Invoices[BalanceDue],J5),0)<=0,"","This is a friendly reminder that invoice "&$B$2&" remains unpaid."))'
ws_remprint["A24"].value = '=IF($B$2="","",IF(IFERROR(INDEX(Invoices[BalanceDue],J5),0)<=0,"","The outstanding balance is "&IFERROR(VLOOKUP("CurrencySymbol",Settings[[Key]:[Value]],2,0),"")&TEXT(IFERROR(INDEX(Invoices[BalanceDue],J5),0),"#,##0.00")&"."))'
ws_remprint["A25"].value = '=IF($B$2="","",IF(IFERROR(INDEX(Invoices[BalanceDue],J5),0)<=0,"","The original due date was "&TEXT(IFERROR(INDEX(Invoices[DueDate],J5),TODAY()),"yyyy-mm-dd")&"."))'
ws_remprint["A26"].value = '=IF($B$2="","",IF(IFERROR(INDEX(Invoices[BalanceDue],J5),0)<=0,"","Please arrange payment at your earliest convenience. Thank you."))'

REM_SUM_ROW = 30
for i, h in enumerate(["Invoice Total", "Amount Paid", "Outstanding"], start=5):
    style_header(ws_remprint.cell(row=REM_SUM_ROW, column=i), h)
ws_remprint[f"E{REM_SUM_ROW+1}"].value = '=IF($B$2="","",IFERROR(VLOOKUP("CurrencySymbol",Settings[[Key]:[Value]],2,0),"")&TEXT(IFERROR(INDEX(Invoices[InvoiceTotal],J5),0),"#,##0.00"))'
ws_remprint[f"F{REM_SUM_ROW+1}"].value = '=IF($B$2="","",IFERROR(VLOOKUP("CurrencySymbol",Settings[[Key]:[Value]],2,0),"")&TEXT(IFERROR(INDEX(Invoices[TotalPaid],J5),0),"#,##0.00"))'
ws_remprint[f"G{REM_SUM_ROW+1}"].value = '=IF($B$2="","",IFERROR(VLOOKUP("CurrencySymbol",Settings[[Key]:[Value]],2,0),"")&TEXT(IFERROR(INDEX(Invoices[BalanceDue],J5),0),"#,##0.00"))'
for c in "EFG":
    ws_remprint[f"{c}{REM_SUM_ROW+1}"].font = Font(name=FONT_DEFAULT, bold=True if c == "G" else False, size=11)
    ws_remprint[f"{c}{REM_SUM_ROW+1}"].alignment = Alignment(horizontal="center")
    ws_remprint[f"{c}{REM_SUM_ROW+1}"].border = thin_border()
    ws_remprint[f"{c}{REM_SUM_ROW+1}"].fill = hfill("F7FBFE" if c != "G" else "FFE9E5")

ws_remprint["A34"].value = "If payment has already been sent, please disregard this reminder."
ws_remprint["A34"].font = Font(name=FONT_DEFAULT, italic=True, size=10, color="555555")
ws_remprint.merge_cells("A34:H34")

for col_letter, width in zip("ABCDEFGH", [34, 12, 10, 10, 14, 14, 14, 14]):
    set_col_width(ws_remprint, col_letter, width)
for col in ("J", "K"):
    ws_remprint.column_dimensions[col].hidden = True

style_sheet_surface(ws_remprint, "A1:H36")
style_card(ws_remprint, "A4:H35")
ws_remprint["A2"].fill = hfill(C_ACCENT_SOFT)
ws_remprint["B2"].fill = hfill("FFF0C7")
ws_remprint["A12"].fill = hfill(C_ACCENT)
for c in "EFG":
    ws_remprint[f"{c}{REM_SUM_ROW}"].fill = hfill("8D6A4F")
    ws_remprint[f"{c}{REM_SUM_ROW}"].font = Font(name=FONT_DEFAULT, bold=True, size=10, color="FFFFFF")

ws_remprint.print_area = "A1:H36"
ws_remprint.page_setup.paperSize = ws_remprint.PAPERSIZE_LETTER
ws_remprint.page_setup.orientation = "portrait"
ws_remprint.page_setup.fitToPage = True
ws_remprint.page_setup.fitToWidth = 1
ws_remprint.page_setup.fitToHeight = 0
ws_remprint.print_gridlines = False
ws_remprint.sheet_view.showGridLines = False
ws_remprint.protection.sheet = True
ws_remprint.protection.password = PASSWORD
ws_remprint.protection.enable()
ws_remprint["B2"].protection = Protection(locked=False)

# ---------------------------------------------------------------------------
# 13. README SHEET
# ---------------------------------------------------------------------------
ws_readme.sheet_view.showGridLines = False
style_sheet_surface(ws_readme, "A1:D120")

def readme_write(ws, row, col, text, bold=False, size=11, color="2D3748", italic=False):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(name=FONT_DEFAULT, bold=bold, size=size, color=color, italic=italic)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    return c

# Title
readme_write(ws_readme, 1, 1, "FreelanceFlow", bold=True, size=22, color="2D3748")
readme_write(ws_readme, 2, 1, "Invoice + Client + Payment + Follow-up System  |  v1.0", size=13, color="555555")
ws_readme["A1"].font = Font(name=FONT_DISPLAY, bold=True, size=26, color="243447")
ws_readme["A2"].font = Font(name=FONT_DEFAULT, size=12, color=C_TEXT_MUTED)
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
    "2.  In Google Sheets, use the FreelanceFlow action sidebar as the main data-entry workflow. It follows the active sheet automatically.",
    "3.  Go to the Clients sheet or sidebar and add one row per client.",
    "4.  Go to the Items sheet or sidebar and add your standard services or products.",
    "5.  Go to the Invoices sheet. Use the Next Invoice ID helper in row 1, or leave InvoiceID blank in Google Sheets and let the automation assign it.",
    "6.  Add a new row in Invoices or use the sidebar: enter DocType, ClientID, dates, and notes. Totals and status calculate automatically and the next suggested InvoiceID updates itself.",
    "7.  Go to Invoice_Lines. Add rows for that InvoiceID. In Google Sheets, choosing an ItemID auto-fills default description, unit type, unit rate, and tax rate.",
    "8.  When you send the invoice: enter the SendDate. Status changes to Sent automatically.",
    "9.  Use Invoice_Print, Estimate_Print, and Reminder_Print only for preview/export. These tabs are output-only and should not be edited directly.",
    "10. When payment arrives: add a row to Payments from the sidebar. Status updates automatically and overpayments are blocked.",
    "11. For unpaid invoices: add a row to FollowUps from the sidebar. Paid and void invoices are blocked from follow-up entry.",
    "12. Dashboard and print tabs are protected or should be re-protected after Google import. If needed, run FreelanceFlow > Reapply Sheet Safeguards.",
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
    ("Reminder_Print","Print view for payment reminders with outstanding balance and due-date context."),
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
    (C_REQUIRED, "Ice blue   -  Required input field. You must enter a value here."),
    (C_WHITE,    "White / no fill   -  Optional input field. Leave blank if not needed."),
    (C_DERIVED,  "Light gray   -  Calculated automatically. Do not type here."),
    (C_HELPER,   "Light gray   -  Helper / instruction cell. Read-only."),
    (C_WARNING,  "Warm peach   -  Alert or overdue indicator on Dashboard."),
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
     "Use the FreelanceFlow sidebar on the Clients sheet. The ClientID is assigned automatically and the print sheets will use the saved billing details."),
    ("How do I add a new invoice safely in Google Sheets?",
     "Use the FreelanceFlow action sidebar. It creates the invoice, uses readable dropdowns, validates the client, and keeps the sheet-aware workflow in sync with the active tab."),
    ("How do I mark an invoice as paid?",
     "Use the Payment panel in the sidebar. It only shows unpaid invoices with a remaining balance and blocks payments that would overpay the invoice."),
    ("How do I record a partial payment?",
     "Use the Payment panel in the sidebar and enter the partial amount. Status will show Partial until the full balance is covered."),
    ("How do I void an invoice?",
     "Go to the Invoices sheet. Find the invoice row. Set VoidFlag to Yes. Status will change to Void immediately."),
    ("How do I print an invoice?",
     "Go to Invoice_Print. Choose the InvoiceID in the green cell (B2). The invoice loads automatically. Use File > Print."),
    ("How do I create a reminder / Mahnung?",
     "Go to Reminder_Print. Select the InvoiceID in B2. The reminder text, overdue context, and outstanding amount fill automatically."),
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
    "SUPPORTED: Microsoft Excel 2016 or newer (Microsoft 365 recommended). "
    "This workbook intentionally avoids dynamic-array-only functions so it opens cleanly in classic Excel builds.\n\n"
    "GOOGLE SHEETS: Use the dedicated Google import file plus Apps Script companion. "
    "The Google edition uses a sidebar-first workflow, automatic row formula carry-down, "
    "sheet-aware form switching, stronger entry validation, and item default auto-fill for invoice lines. "
    "Dashboard and print sheets should remain output-only; if protections are missing after import, run FreelanceFlow > Reapply Sheet Safeguards."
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
for ws in wb.worksheets:
    if ws.title != "ReadMe":
        auto_fit_columns(ws)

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
print("Build complete.")



