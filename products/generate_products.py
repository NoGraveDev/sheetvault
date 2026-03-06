#!/usr/bin/env python3
"""Generate SheetVault product .xlsx files with openpyxl."""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter
from datetime import date, timedelta
import os, zipfile

OUT = os.path.dirname(os.path.abspath(__file__))

# ── Style helpers ──────────────────────────────────────────────
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
HEADER_FILL = PatternFill(start_color="2D3748", end_color="2D3748", fill_type="solid")
ACCENT_FILL = PatternFill(start_color="4A5568", end_color="4A5568", fill_type="solid")
LIGHT_FILL  = PatternFill(start_color="EDF2F7", end_color="EDF2F7", fill_type="solid")
MONEY_FMT   = '"$"#,##0.00'
PCT_FMT     = '0.0%'
DATE_FMT    = 'YYYY-MM-DD'
THIN_BORDER = Border(
    left=Side(style='thin', color='CBD5E0'),
    right=Side(style='thin', color='CBD5E0'),
    top=Side(style='thin', color='CBD5E0'),
    bottom=Side(style='thin', color='CBD5E0'),
)

def style_header(ws, row=1, cols=None):
    cols = cols or ws.max_column
    for c in range(1, cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = THIN_BORDER

def auto_width(ws, min_w=10, max_w=30):
    for col_cells in ws.columns:
        length = max((len(str(c.value or '')) for c in col_cells), default=min_w)
        ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(max(length + 3, min_w), max_w)

def add_border_range(ws, r1, c1, r2, c2):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(row=r, column=c).border = THIN_BORDER

def write_instructions(wb, product_name, instructions_text):
    ws = wb.create_sheet("Instructions", 0)
    ws.sheet_properties.tabColor = "6C63FF"
    ws['A1'] = f"{product_name} — Instructions"
    ws['A1'].font = Font(bold=True, size=16, color="2D3748")
    ws.merge_cells('A1:F1')
    for i, line in enumerate(instructions_text.strip().split('\n'), start=3):
        ws.cell(row=i, column=1, value=line)
        ws.cell(row=i, column=1).font = Font(size=11)
    ws.column_dimensions['A'].width = 90

# ══════════════════════════════════════════════════════════════
# PRODUCT 1: Small Business Bookkeeping Kit
# ══════════════════════════════════════════════════════════════
def build_bookkeeping():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    instructions = """
HOW TO USE THIS BOOKKEEPING KIT

1. INCOME TRACKER
   - Log every payment received with date, description, category, amount, and payment method.
   - Categories: Sales, Services, Consulting, Royalties, Other.
   - Totals at the bottom update automatically.

2. EXPENSE TRACKER
   - Record every business expense with date, vendor, category, amount, and whether it's tax deductible.
   - Categories: Rent, Utilities, Supplies, Marketing, Software, Travel, Meals, Insurance, Other.
   - Mark tax-deductible items with "Y" for easy tax prep.

3. MONTHLY P&L
   - Shows a Profit & Loss summary for each month.
   - Income and expense totals pull from the tracker sheets using SUMIF formulas.
   - Net profit calculates automatically.

4. ANNUAL OVERVIEW
   - High-level dashboard showing annual totals, averages, and trends.

5. TAX PREP
   - Summarizes deductible expenses by category.
   - Provides estimated totals for Schedule C preparation.

TIPS:
- Add new rows above the "TOTAL" row to keep formulas intact.
- Back up this file regularly.
- To use in Google Sheets: File → Import → Upload this .xlsx file.
"""
    write_instructions(wb, "Small Business Bookkeeping Kit", instructions)

    # ── Income Tracker ──
    ws = wb.create_sheet("Income Tracker")
    ws.sheet_properties.tabColor = "34D399"
    headers = ["Date", "Description", "Category", "Amount", "Payment Method"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, len(headers))

    income_data = [
        (date(2026,1,5),  "Website redesign for Maple & Co.",     "Services",   2500, "Bank Transfer"),
        (date(2026,1,12), "Monthly retainer — Bluebird Agency",   "Consulting", 1500, "Check"),
        (date(2026,1,20), "Product sales — January batch",        "Sales",      3200, "Stripe"),
        (date(2026,2,3),  "Logo design for Pinehill Bakery",      "Services",   800,  "PayPal"),
        (date(2026,2,15), "Workshop facilitation",                 "Consulting", 1200, "Bank Transfer"),
    ]
    for r, row_data in enumerate(income_data, 2):
        for c, val in enumerate(row_data, 1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.border = THIN_BORDER
            if c == 1: cell.number_format = DATE_FMT
            if c == 4: cell.number_format = MONEY_FMT

    total_row = len(income_data) + 3
    ws.cell(row=total_row, column=3, value="TOTAL").font = Font(bold=True)
    ws.cell(row=total_row, column=4).value = f"=SUM(D2:D{total_row-1})"
    ws.cell(row=total_row, column=4).number_format = MONEY_FMT
    ws.cell(row=total_row, column=4).font = Font(bold=True)
    auto_width(ws)

    # ── Expense Tracker ──
    ws = wb.create_sheet("Expense Tracker")
    ws.sheet_properties.tabColor = "F56565"
    headers = ["Date", "Vendor", "Category", "Amount", "Tax Deductible"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, len(headers))

    expense_data = [
        (date(2026,1,2),  "Riverside Office Park",   "Rent",      1200, "Y"),
        (date(2026,1,5),  "City Power & Light",      "Utilities",  180, "Y"),
        (date(2026,1,10), "Staples Office Supply",   "Supplies",    95, "Y"),
        (date(2026,1,15), "Google Ads",              "Marketing",  450, "Y"),
        (date(2026,1,22), "Adobe Creative Cloud",    "Software",    55, "Y"),
        (date(2026,2,1),  "Riverside Office Park",   "Rent",      1200, "Y"),
        (date(2026,2,8),  "Delta Airlines",          "Travel",     380, "Y"),
        (date(2026,2,12), "Corner Bistro — client",  "Meals",       72, "Y"),
    ]
    for r, row_data in enumerate(expense_data, 2):
        for c, val in enumerate(row_data, 1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.border = THIN_BORDER
            if c == 1: cell.number_format = DATE_FMT
            if c == 4: cell.number_format = MONEY_FMT

    total_row = len(expense_data) + 3
    ws.cell(row=total_row, column=3, value="TOTAL").font = Font(bold=True)
    ws.cell(row=total_row, column=4).value = f"=SUM(D2:D{total_row-1})"
    ws.cell(row=total_row, column=4).number_format = MONEY_FMT
    ws.cell(row=total_row, column=4).font = Font(bold=True)
    auto_width(ws)

    # ── Monthly P&L ──
    ws = wb.create_sheet("Monthly P&L")
    ws.sheet_properties.tabColor = "4299E1"
    headers = ["Month", "Total Income", "Total Expenses", "Net Profit", "Margin"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, len(headers))

    months = ["January", "February", "March", "April", "May", "June",
              "July", "August", "September", "October", "November", "December"]
    month_nums = {m: i+1 for i, m in enumerate(months)}

    for r, month in enumerate(months, 2):
        m = month_nums[month]
        ws.cell(row=r, column=1, value=month).border = THIN_BORDER
        # Income SUMIF by month
        ws.cell(row=r, column=2).value = f'=SUMPRODUCT((MONTH(\'Income Tracker\'!A2:A100)={m})*(\'Income Tracker\'!D2:D100))'
        ws.cell(row=r, column=2).number_format = MONEY_FMT
        ws.cell(row=r, column=2).border = THIN_BORDER
        # Expense SUMIF by month
        ws.cell(row=r, column=3).value = f'=SUMPRODUCT((MONTH(\'Expense Tracker\'!A2:A100)={m})*(\'Expense Tracker\'!D2:D100))'
        ws.cell(row=r, column=3).number_format = MONEY_FMT
        ws.cell(row=r, column=3).border = THIN_BORDER
        # Net
        ws.cell(row=r, column=4).value = f'=B{r}-C{r}'
        ws.cell(row=r, column=4).number_format = MONEY_FMT
        ws.cell(row=r, column=4).border = THIN_BORDER
        # Margin
        ws.cell(row=r, column=5).value = f'=IF(B{r}=0,0,D{r}/B{r})'
        ws.cell(row=r, column=5).number_format = PCT_FMT
        ws.cell(row=r, column=5).border = THIN_BORDER

    total_row = 14
    ws.cell(row=total_row, column=1, value="ANNUAL TOTAL").font = Font(bold=True)
    for c in range(2, 5):
        ws.cell(row=total_row, column=c).value = f"=SUM({get_column_letter(c)}2:{get_column_letter(c)}13)"
        ws.cell(row=total_row, column=c).number_format = MONEY_FMT
        ws.cell(row=total_row, column=c).font = Font(bold=True)
    ws.cell(row=total_row, column=5).value = f'=IF(B{total_row}=0,0,D{total_row}/B{total_row})'
    ws.cell(row=total_row, column=5).number_format = PCT_FMT
    ws.cell(row=total_row, column=5).font = Font(bold=True)
    auto_width(ws)

    # ── Annual Overview ──
    ws = wb.create_sheet("Annual Overview")
    ws.sheet_properties.tabColor = "9F7AEA"
    labels = ["Total Revenue", "Total Expenses", "Net Profit", "Profit Margin", "Avg Monthly Revenue", "Avg Monthly Expenses"]
    formulas = [
        "='Monthly P&L'!B14", "='Monthly P&L'!C14", "='Monthly P&L'!D14",
        "=IF('Monthly P&L'!B14=0,0,'Monthly P&L'!D14/'Monthly P&L'!B14)",
        "='Monthly P&L'!B14/12", "='Monthly P&L'!C14/12"
    ]
    fmts = [MONEY_FMT, MONEY_FMT, MONEY_FMT, PCT_FMT, MONEY_FMT, MONEY_FMT]

    ws['A1'] = "Annual Overview — 2026"
    ws['A1'].font = Font(bold=True, size=14)
    ws.merge_cells('A1:C1')

    for r, (label, formula, fmt) in enumerate(zip(labels, formulas, fmts), 3):
        ws.cell(row=r, column=1, value=label).font = Font(bold=True)
        ws.cell(row=r, column=1).border = THIN_BORDER
        c = ws.cell(row=r, column=2, value=formula)
        c.number_format = fmt
        c.font = Font(size=12)
        c.border = THIN_BORDER
    auto_width(ws)

    # ── Tax Prep ──
    ws = wb.create_sheet("Tax Prep")
    ws.sheet_properties.tabColor = "ED8936"
    ws['A1'] = "Tax Prep Worksheet — Deductible Expenses"
    ws['A1'].font = Font(bold=True, size=14)
    ws.merge_cells('A1:C1')

    headers = ["Category", "Total Deductible"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, 2)

    categories = ["Rent", "Utilities", "Supplies", "Marketing", "Software", "Travel", "Meals", "Insurance", "Other"]
    for r, cat in enumerate(categories, 4):
        ws.cell(row=r, column=1, value=cat).border = THIN_BORDER
        ws.cell(row=r, column=2).value = f'=SUMPRODUCT((\'Expense Tracker\'!C2:C100="{cat}")*(\'Expense Tracker\'!E2:E100="Y")*(\'Expense Tracker\'!D2:D100))'
        ws.cell(row=r, column=2).number_format = MONEY_FMT
        ws.cell(row=r, column=2).border = THIN_BORDER

    total_row = 4 + len(categories)
    ws.cell(row=total_row, column=1, value="TOTAL DEDUCTIONS").font = Font(bold=True)
    ws.cell(row=total_row, column=2).value = f"=SUM(B4:B{total_row-1})"
    ws.cell(row=total_row, column=2).number_format = MONEY_FMT
    ws.cell(row=total_row, column=2).font = Font(bold=True)
    auto_width(ws)

    fp = os.path.join(OUT, "bookkeeping-kit.xlsx")
    wb.save(fp)
    print(f"✅ {fp} ({os.path.getsize(fp):,} bytes)")

# ══════════════════════════════════════════════════════════════
# PRODUCT 2: Freelancer Finance Dashboard
# ══════════════════════════════════════════════════════════════
def build_freelancer():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    instructions = """
HOW TO USE THE FREELANCER FINANCE DASHBOARD

1. CLIENT LIST
   - Add each client with their name, contact info, hourly/project rate, and status.
   - Status: Active, On Hold, Completed.

2. INVOICE LOG
   - Record every invoice sent. Track amount, date sent, and payment status.
   - Status options: Sent, Paid, Overdue.
   - Totals for each status calculate automatically.

3. MONTHLY INCOME
   - Summarizes paid invoices by month using SUMPRODUCT formulas.
   - See your income trend at a glance.

4. EXPENSE TRACKER
   - Log business expenses with date, description, category, and amount.
   - Categories: Software, Equipment, Office, Travel, Education, Marketing, Other.

5. TAX ESTIMATES
   - Quarterly tax estimate calculator.
   - Enter your tax rate (default 25%) and see estimated payments.

6. ANNUAL SUMMARY
   - High-level view of total income, expenses, taxes, and net earnings.

TIPS:
- Mark invoices as "Paid" promptly to keep income reports accurate.
- Review tax estimates quarterly and adjust your rate if needed.
"""
    write_instructions(wb, "Freelancer Finance Dashboard", instructions)

    # ── Client List ──
    ws = wb.create_sheet("Client List")
    ws.sheet_properties.tabColor = "34D399"
    headers = ["Client Name", "Contact Email", "Phone", "Rate Type", "Rate", "Status", "Notes"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, len(headers))

    clients = [
        ("Maple & Co.", "sarah@mapleandco.com", "(555) 123-4567", "Project", 2500, "Active", "Website redesign"),
        ("Bluebird Agency", "tom@bluebird.io", "(555) 234-5678", "Monthly", 1500, "Active", "Ongoing retainer"),
        ("Pinehill Bakery", "info@pinehillbakes.com", "(555) 345-6789", "Hourly", 85, "Completed", "Logo & branding"),
        ("Greenfield Corp", "jane@greenfield.com", "(555) 456-7890", "Project", 4000, "Active", "App prototype"),
    ]
    for r, row_data in enumerate(clients, 2):
        for c, val in enumerate(row_data, 1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.border = THIN_BORDER
            if c == 5: cell.number_format = MONEY_FMT
    auto_width(ws)

    # ── Invoice Log ──
    ws = wb.create_sheet("Invoice Log")
    ws.sheet_properties.tabColor = "4299E1"
    headers = ["Invoice #", "Date", "Client", "Description", "Amount", "Status"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, len(headers))

    invoices = [
        ("INV-001", date(2026,1,5),  "Maple & Co.",      "Website redesign — phase 1", 1250, "Paid"),
        ("INV-002", date(2026,1,15), "Bluebird Agency",   "January retainer",           1500, "Paid"),
        ("INV-003", date(2026,1,28), "Pinehill Bakery",   "Logo design — final",         800, "Paid"),
        ("INV-004", date(2026,2,1),  "Maple & Co.",       "Website redesign — phase 2", 1250, "Sent"),
        ("INV-005", date(2026,2,15), "Bluebird Agency",   "February retainer",          1500, "Sent"),
        ("INV-006", date(2026,2,20), "Greenfield Corp",   "App prototype — deposit",    2000, "Overdue"),
    ]
    for r, row_data in enumerate(invoices, 2):
        for c, val in enumerate(row_data, 1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.border = THIN_BORDER
            if c == 2: cell.number_format = DATE_FMT
            if c == 5: cell.number_format = MONEY_FMT

    summary_start = len(invoices) + 4
    for i, (label, status) in enumerate([("Total Paid", "Paid"), ("Total Sent", "Sent"), ("Total Overdue", "Overdue")]):
        r = summary_start + i
        ws.cell(row=r, column=4, value=label).font = Font(bold=True)
        ws.cell(row=r, column=5).value = f'=SUMIF(F2:F100,"{status}",E2:E100)'
        ws.cell(row=r, column=5).number_format = MONEY_FMT
        ws.cell(row=r, column=5).font = Font(bold=True)

    r = summary_start + 3
    ws.cell(row=r, column=4, value="GRAND TOTAL").font = Font(bold=True, size=12)
    ws.cell(row=r, column=5).value = f"=SUM(E2:E{len(invoices)+1})"
    ws.cell(row=r, column=5).number_format = MONEY_FMT
    ws.cell(row=r, column=5).font = Font(bold=True, size=12)
    auto_width(ws)

    # ── Monthly Income ──
    ws = wb.create_sheet("Monthly Income")
    ws.sheet_properties.tabColor = "9F7AEA"
    headers = ["Month", "Paid Income"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, len(headers))

    months = ["January","February","March","April","May","June","July","August","September","October","November","December"]
    for r, month in enumerate(months, 2):
        m = r - 1
        ws.cell(row=r, column=1, value=month).border = THIN_BORDER
        ws.cell(row=r, column=2).value = f'=SUMPRODUCT((MONTH(\'Invoice Log\'!B2:B100)={m})*(\'Invoice Log\'!F2:F100="Paid")*(\'Invoice Log\'!E2:E100))'
        ws.cell(row=r, column=2).number_format = MONEY_FMT
        ws.cell(row=r, column=2).border = THIN_BORDER

    ws.cell(row=14, column=1, value="TOTAL").font = Font(bold=True)
    ws.cell(row=14, column=2).value = "=SUM(B2:B13)"
    ws.cell(row=14, column=2).number_format = MONEY_FMT
    ws.cell(row=14, column=2).font = Font(bold=True)
    auto_width(ws)

    # ── Expense Tracker ──
    ws = wb.create_sheet("Expenses")
    ws.sheet_properties.tabColor = "F56565"
    headers = ["Date", "Description", "Category", "Amount"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, len(headers))

    expenses = [
        (date(2026,1,3),  "Figma Pro subscription",    "Software",   15),
        (date(2026,1,5),  "Coworking space — January",  "Office",    250),
        (date(2026,1,18), "Online course — UX design",  "Education", 120),
        (date(2026,2,1),  "Coworking space — February", "Office",    250),
        (date(2026,2,10), "Business cards (500 qty)",   "Marketing",   45),
    ]
    for r, row_data in enumerate(expenses, 2):
        for c, val in enumerate(row_data, 1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.border = THIN_BORDER
            if c == 1: cell.number_format = DATE_FMT
            if c == 4: cell.number_format = MONEY_FMT

    total_row = len(expenses) + 3
    ws.cell(row=total_row, column=3, value="TOTAL").font = Font(bold=True)
    ws.cell(row=total_row, column=4).value = f"=SUM(D2:D{total_row-1})"
    ws.cell(row=total_row, column=4).number_format = MONEY_FMT
    ws.cell(row=total_row, column=4).font = Font(bold=True)
    auto_width(ws)

    # ── Tax Estimates ──
    ws = wb.create_sheet("Tax Estimates")
    ws.sheet_properties.tabColor = "ED8936"
    ws['A1'] = "Quarterly Tax Estimates"
    ws['A1'].font = Font(bold=True, size=14)
    ws.merge_cells('A1:C1')

    ws['A3'] = "Tax Rate:"
    ws['A3'].font = Font(bold=True)
    ws['B3'] = 0.25
    ws['B3'].number_format = PCT_FMT

    headers = ["Quarter", "Taxable Income", "Estimated Tax Due"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=5, column=c, value=h)
    style_header(ws, 5, 3)

    quarters = [("Q1 (Jan–Mar)", [1,2,3]), ("Q2 (Apr–Jun)", [4,5,6]), ("Q3 (Jul–Sep)", [7,8,9]), ("Q4 (Oct–Dec)", [10,11,12])]
    for r, (label, ms) in enumerate(quarters, 6):
        ws.cell(row=r, column=1, value=label).border = THIN_BORDER
        month_parts = "+".join([
            f'SUMPRODUCT((MONTH(\'Invoice Log\'!B2:B100)={m})*(\'Invoice Log\'!F2:F100="Paid")*(\'Invoice Log\'!E2:E100))'
            for m in ms
        ])
        ws.cell(row=r, column=2).value = f"={month_parts}"
        ws.cell(row=r, column=2).number_format = MONEY_FMT
        ws.cell(row=r, column=2).border = THIN_BORDER
        ws.cell(row=r, column=3).value = f"=B{r}*$B$3"
        ws.cell(row=r, column=3).number_format = MONEY_FMT
        ws.cell(row=r, column=3).border = THIN_BORDER

    ws.cell(row=10, column=1, value="ANNUAL TOTAL").font = Font(bold=True)
    ws.cell(row=10, column=2).value = "=SUM(B6:B9)"
    ws.cell(row=10, column=2).number_format = MONEY_FMT
    ws.cell(row=10, column=2).font = Font(bold=True)
    ws.cell(row=10, column=3).value = "=SUM(C6:C9)"
    ws.cell(row=10, column=3).number_format = MONEY_FMT
    ws.cell(row=10, column=3).font = Font(bold=True)
    auto_width(ws)

    # ── Annual Summary ──
    ws = wb.create_sheet("Annual Summary")
    ws.sheet_properties.tabColor = "667EEA"
    ws['A1'] = "Annual Summary — 2026"
    ws['A1'].font = Font(bold=True, size=14)
    ws.merge_cells('A1:C1')

    labels = ["Total Paid Income", "Total Expenses", "Gross Profit", "Estimated Taxes", "Net Earnings"]
    formulas = [
        "='Monthly Income'!B14",
        f"='Expenses'!D{len(expenses)+3}",
        "=B3-B4",
        "='Tax Estimates'!C10",
        "=B5-B6",
    ]
    fmts = [MONEY_FMT]*5
    for r, (label, formula, fmt) in enumerate(zip(labels, formulas, fmts), 3):
        ws.cell(row=r, column=1, value=label).font = Font(bold=True)
        ws.cell(row=r, column=1).border = THIN_BORDER
        c = ws.cell(row=r, column=2, value=formula)
        c.number_format = fmt
        c.font = Font(size=12)
        c.border = THIN_BORDER
    auto_width(ws)

    fp = os.path.join(OUT, "freelancer-dashboard.xlsx")
    wb.save(fp)
    print(f"✅ {fp} ({os.path.getsize(fp):,} bytes)")

# ══════════════════════════════════════════════════════════════
# PRODUCT 3: Client CRM + Pipeline Tracker
# ══════════════════════════════════════════════════════════════
def build_crm():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    instructions = """
HOW TO USE THE CLIENT CRM + PIPELINE TRACKER

1. CONTACTS
   - Your central contact database. Add every lead, prospect, and client here.
   - Status: Lead, Active, Inactive, VIP.
   - Source: Referral, Website, LinkedIn, Cold Outreach, Event, Other.

2. DEAL PIPELINE
   - Track deals from first contact to close.
   - Stages: Lead → Contacted → Proposal → Negotiation → Won / Lost.
   - Expected value and close date help forecast revenue.

3. FOLLOW-UPS
   - Never miss a follow-up. Log next action, due date, and priority.
   - Priority: High, Medium, Low.
   - Mark as Done when complete.

4. REVENUE BY CLIENT
   - Summary of closed (Won) deals per client.
   - Pulls data from the pipeline using SUMIF formulas.

5. ACTIVITY LOG
   - Free-form log for calls, emails, meetings, and notes.
   - Timestamped entries keep a clear history.

TIPS:
- Update deal stages promptly for accurate pipeline reporting.
- Use the follow-up tracker daily — it's your task list.
- Activity log entries help when revisiting a client months later.
"""
    write_instructions(wb, "Client CRM + Pipeline Tracker", instructions)

    # ── Contacts ──
    ws = wb.create_sheet("Contacts")
    ws.sheet_properties.tabColor = "34D399"
    headers = ["Name", "Email", "Phone", "Company", "Source", "Status", "Date Added", "Notes"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, len(headers))

    contacts = [
        ("Jane Miller",   "jane@oakridgedesign.com",  "(555) 111-2233", "Oakridge Design",   "Referral",   "Active", date(2026,1,3),  "Met through Sam"),
        ("Carlos Reyes",  "carlos@summit-tech.io",    "(555) 222-3344", "Summit Tech",        "LinkedIn",   "Lead",   date(2026,1,8),  "Interested in Q2 project"),
        ("Priya Sharma",  "priya@brightwavemedia.com","(555) 333-4455", "Brightwave Media",   "Website",    "VIP",    date(2025,11,15),"Long-term client"),
        ("Marcus Jones",  "marcus@ironbarkgroup.com", "(555) 444-5566", "Ironbark Group",     "Cold Outreach","Lead",  date(2026,2,1),  "Follow up in March"),
        ("Emily Chen",    "emily@petalsoft.co",       "(555) 555-6677", "Petalsoft",          "Event",      "Active", date(2026,1,20), "Conference contact"),
    ]
    for r, row_data in enumerate(contacts, 2):
        for c, val in enumerate(row_data, 1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.border = THIN_BORDER
            if c == 7: cell.number_format = DATE_FMT
    auto_width(ws)

    # ── Deal Pipeline ──
    ws = wb.create_sheet("Deal Pipeline")
    ws.sheet_properties.tabColor = "4299E1"
    headers = ["Deal Name", "Client", "Stage", "Expected Value", "Close Date", "Probability", "Weighted Value", "Notes"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, len(headers))

    deals = [
        ("Website Overhaul",     "Oakridge Design",  "Proposal",    5000, date(2026,3,15), 0.6, "=D2*F2", "Sent proposal 2/10"),
        ("Brand Identity Suite", "Brightwave Media",  "Negotiation", 8000, date(2026,2,28), 0.8, "=D3*F3", "Negotiating scope"),
        ("Marketing Automation", "Summit Tech",       "Contacted",   3500, date(2026,4,1),  0.3, "=D4*F4", "Demo scheduled"),
        ("Q2 Campaign",          "Ironbark Group",    "Lead",       12000, date(2026,5,15), 0.1, "=D5*F5", "Early stage"),
        ("Product Launch Site",  "Petalsoft",         "Won",         6500, date(2026,2,1),  1.0, "=D6*F6", "Delivered & paid"),
    ]
    for r, row_data in enumerate(deals, 2):
        for c, val in enumerate(row_data, 1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.border = THIN_BORDER
            if c == 4: cell.number_format = MONEY_FMT
            if c == 5: cell.number_format = DATE_FMT
            if c == 6: cell.number_format = PCT_FMT
            if c == 7: cell.number_format = MONEY_FMT

    summary_start = len(deals) + 4
    ws.cell(row=summary_start, column=1, value="PIPELINE SUMMARY").font = Font(bold=True, size=12)
    for i, stage in enumerate(["Lead", "Contacted", "Proposal", "Negotiation", "Won", "Lost"]):
        r = summary_start + 1 + i
        ws.cell(row=r, column=1, value=stage).border = THIN_BORDER
        ws.cell(row=r, column=2).value = f'=COUNTIF(C2:C100,"{stage}")'
        ws.cell(row=r, column=2).border = THIN_BORDER
        ws.cell(row=r, column=3, value="deals").border = THIN_BORDER
        ws.cell(row=r, column=4).value = f'=SUMIF(C2:C100,"{stage}",D2:D100)'
        ws.cell(row=r, column=4).number_format = MONEY_FMT
        ws.cell(row=r, column=4).border = THIN_BORDER

    r = summary_start + 8
    ws.cell(row=r, column=1, value="TOTAL PIPELINE VALUE").font = Font(bold=True)
    ws.cell(row=r, column=4).value = f"=SUM(D2:D{len(deals)+1})"
    ws.cell(row=r, column=4).number_format = MONEY_FMT
    ws.cell(row=r, column=4).font = Font(bold=True)
    r += 1
    ws.cell(row=r, column=1, value="TOTAL WEIGHTED VALUE").font = Font(bold=True)
    ws.cell(row=r, column=4).value = f"=SUM(G2:G{len(deals)+1})"
    ws.cell(row=r, column=4).number_format = MONEY_FMT
    ws.cell(row=r, column=4).font = Font(bold=True)
    auto_width(ws)

    # ── Follow-Ups ──
    ws = wb.create_sheet("Follow-Ups")
    ws.sheet_properties.tabColor = "ED8936"
    headers = ["Contact", "Company", "Next Action", "Due Date", "Priority", "Status"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, len(headers))

    followups = [
        ("Carlos Reyes",  "Summit Tech",      "Send case studies",     date(2026,3,1),  "High",   "Pending"),
        ("Marcus Jones",  "Ironbark Group",    "Follow-up call",       date(2026,3,5),  "Medium", "Pending"),
        ("Jane Miller",   "Oakridge Design",   "Review proposal draft", date(2026,2,25), "High",   "Pending"),
        ("Priya Sharma",  "Brightwave Media",  "Schedule kickoff",     date(2026,2,20), "High",   "Done"),
        ("Emily Chen",    "Petalsoft",         "Send invoice",         date(2026,2,5),  "Low",    "Done"),
    ]
    for r, row_data in enumerate(followups, 2):
        for c, val in enumerate(row_data, 1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.border = THIN_BORDER
            if c == 4: cell.number_format = DATE_FMT
    auto_width(ws)

    # ── Revenue by Client ──
    ws = wb.create_sheet("Revenue by Client")
    ws.sheet_properties.tabColor = "9F7AEA"
    headers = ["Client", "Won Deals", "Total Revenue"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, len(headers))

    client_names = ["Oakridge Design", "Brightwave Media", "Summit Tech", "Ironbark Group", "Petalsoft"]
    for r, name in enumerate(client_names, 2):
        ws.cell(row=r, column=1, value=name).border = THIN_BORDER
        ws.cell(row=r, column=2).value = f'=COUNTIFS(\'Deal Pipeline\'!B2:B100,"{name}",\'Deal Pipeline\'!C2:C100,"Won")'
        ws.cell(row=r, column=2).border = THIN_BORDER
        ws.cell(row=r, column=3).value = f'=SUMIFS(\'Deal Pipeline\'!D2:D100,\'Deal Pipeline\'!B2:B100,"{name}",\'Deal Pipeline\'!C2:C100,"Won")'
        ws.cell(row=r, column=3).number_format = MONEY_FMT
        ws.cell(row=r, column=3).border = THIN_BORDER

    total_row = 2 + len(client_names)
    ws.cell(row=total_row, column=1, value="TOTAL").font = Font(bold=True)
    ws.cell(row=total_row, column=2).value = f"=SUM(B2:B{total_row-1})"
    ws.cell(row=total_row, column=2).font = Font(bold=True)
    ws.cell(row=total_row, column=3).value = f"=SUM(C2:C{total_row-1})"
    ws.cell(row=total_row, column=3).number_format = MONEY_FMT
    ws.cell(row=total_row, column=3).font = Font(bold=True)
    auto_width(ws)

    # ── Activity Log ──
    ws = wb.create_sheet("Activity Log")
    ws.sheet_properties.tabColor = "F56565"
    headers = ["Date", "Contact", "Company", "Type", "Notes"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, len(headers))

    activities = [
        (date(2026,1,3),  "Jane Miller",   "Oakridge Design",  "Meeting",  "Initial discovery call — discussed website goals"),
        (date(2026,1,8),  "Carlos Reyes",  "Summit Tech",      "Email",    "Intro email sent, shared portfolio link"),
        (date(2026,1,15), "Priya Sharma",  "Brightwave Media", "Call",     "Discussed brand refresh timeline"),
        (date(2026,1,20), "Emily Chen",    "Petalsoft",        "Meeting",  "Conference intro — exchanged cards"),
        (date(2026,2,1),  "Marcus Jones",  "Ironbark Group",   "Email",    "Cold outreach — mentioned referral from Lisa"),
        (date(2026,2,10), "Jane Miller",   "Oakridge Design",  "Email",    "Sent proposal for website overhaul"),
    ]
    for r, row_data in enumerate(activities, 2):
        for c, val in enumerate(row_data, 1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.border = THIN_BORDER
            if c == 1: cell.number_format = DATE_FMT
    auto_width(ws)

    fp = os.path.join(OUT, "client-crm.xlsx")
    wb.save(fp)
    print(f"✅ {fp} ({os.path.getsize(fp):,} bytes)")

# ══════════════════════════════════════════════════════════════
# BUILD ALL + BUNDLE
# ══════════════════════════════════════════════════════════════
if __name__ == "__main__":
    print("Generating SheetVault products...\n")
    build_bookkeeping()
    build_freelancer()
    build_crm()

    # Bundle zip
    bundle_path = os.path.join(OUT, "business-starter-bundle.zip")
    files = ["bookkeeping-kit.xlsx", "freelancer-dashboard.xlsx", "client-crm.xlsx"]
    with zipfile.ZipFile(bundle_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        for f in files:
            zf.write(os.path.join(OUT, f), f)
    print(f"\n📦 {bundle_path} ({os.path.getsize(bundle_path):,} bytes)")
    print("\nDone! All products generated.")
