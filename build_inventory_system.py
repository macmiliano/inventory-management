#!/usr/bin/env python3
"""
Inventory Management System (Stock Control System) generator.

Builds a single, self-contained Excel workbook:

    Inventory_Management_System.xlsx

The workbook is designed so that Account Officers ONLY enter raw stock
figures (opening stock, purchases, damages/losses, closing stock). Every
other number - quantity sold, stock balances, stock values, daily/monthly
summaries and the line charts - is calculated automatically with formulas.

Run:  python3 build_inventory_system.py
"""

from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, NamedStyle
)
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.axis import ChartLines

import os

OUTPUT_FILE = os.environ.get("IMS_OUTPUT", "Inventory_Management_System.xlsx")

# ----------------------------------------------------------------------------
# Layout constants (overridable via env vars for quick testing)
# ----------------------------------------------------------------------------
ITEMS_FIRST = 3                                    # first data row on Items sheet
ITEMS_LAST = int(os.environ.get("IMS_ITEMS_LAST", 200))   # last item row reserved
ENTRY_FIRST = 3                                    # first data row on Stock Entry
ENTRY_LAST = int(os.environ.get("IMS_ENTRY_LAST", 1002))  # last entry row reserved

# ----------------------------------------------------------------------------
# Colour / style palette
# ----------------------------------------------------------------------------
NAVY = "1F3864"
BLUE = "2E5496"
LIGHT_BLUE = "D9E1F2"
ENTER_FILL = "FFF2CC"    # pale yellow  -> cells staff TYPE into
AUTO_FILL = "EDEDED"     # pale grey    -> cells calculated AUTOMATICALLY
KPI_FILL = "1F3864"
GREEN = "548235"
RED = "C00000"
WHITE = "FFFFFF"

thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

CURRENCY_FMT = "#,##0.00"
QTY_FMT = "#,##0"
DATE_FMT = "yyyy-mm-dd"


def title_font(size=14, color=WHITE):
    return Font(name="Calibri", bold=True, size=size, color=color)


def header_font():
    return Font(name="Calibri", bold=True, size=11, color=WHITE)


def style_header_row(ws, row, first_col, last_col, fill=BLUE):
    for c in range(first_col, last_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = PatternFill("solid", fgColor=fill)
        cell.font = header_font()
        cell.alignment = Alignment(horizontal="center", vertical="center",
                                   wrap_text=True)
        cell.border = BORDER


def banner(ws, text, first_col, last_col, row=1, fill=NAVY, size=14):
    ws.merge_cells(start_row=row, start_column=first_col,
                   end_row=row, end_column=last_col)
    cell = ws.cell(row=row, column=first_col, value=text)
    cell.font = title_font(size=size)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    cell.fill = PatternFill("solid", fgColor=fill)
    ws.row_dimensions[row].height = 26


# ============================================================================
# Build workbook
# ============================================================================
wb = Workbook()

# Sheet order
ws_inst = wb.active
ws_inst.title = "Instructions"
ws_items = wb.create_sheet("Items")
ws_entry = wb.create_sheet("Stock Entry")
ws_daily = wb.create_sheet("Daily Summary")
ws_monthly = wb.create_sheet("Monthly Summary")
ws_value = wb.create_sheet("Stock Value Report")
ws_dash = wb.create_sheet("Dashboard")


# ----------------------------------------------------------------------------
# 1. ITEMS (master data)
# ----------------------------------------------------------------------------
def build_items():
    ws = ws_items
    banner(ws, "ITEM MASTER  -  add every product you stock here",
           1, 6, fill=NAVY)
    headers = ["Item Code", "Item Name", "Category", "Unit",
               "Unit Cost", "Unit Selling Price"]
    for i, h in enumerate(headers, start=1):
        ws.cell(row=2, column=i, value=h)
    style_header_row(ws, 2, 1, 6, fill=BLUE)

    sample = [
        ["IT001", "Rice (50kg bag)",   "Grains",    "Bag",    42000, 48000],
        ["IT002", "Sugar (1kg)",        "Groceries", "Pack",   850,   1100],
        ["IT003", "Cooking Oil (5L)",   "Groceries", "Gallon", 9500,  11500],
        ["IT004", "Milk Powder (400g)", "Dairy",     "Tin",    2200,  2800],
        ["IT005", "Bath Soap",          "Toiletries","Bar",    350,   500],
        ["IT006", "Detergent (1kg)",    "Cleaning",  "Pack",   1200,  1600],
        ["IT007", "Soft Drink (50cl)",  "Beverages", "Bottle", 250,   350],
        ["IT008", "Bottled Water (75cl)","Beverages","Bottle", 120,   200],
        ["IT009", "Wheat Flour (2kg)",  "Grains",    "Pack",   1800,  2300],
        ["IT010", "Tomato Paste (210g)","Groceries", "Tin",    400,   600],
    ]
    r = ITEMS_FIRST
    for row in sample:
        for i, val in enumerate(row, start=1):
            cell = ws.cell(row=r, column=i, value=val)
            cell.border = BORDER
            if i in (5, 6):
                cell.number_format = CURRENCY_FMT
        r += 1
    # blank, formatted rows ready for more items
    for rr in range(r, ITEMS_LAST + 1):
        for i in range(1, 7):
            cell = ws.cell(row=rr, column=i)
            cell.border = BORDER
            if i in (5, 6):
                cell.number_format = CURRENCY_FMT

    widths = [12, 26, 16, 10, 14, 18]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A3"

    note = ("Tip: Item Code must be UNIQUE. It is used everywhere else in the "
            "system. Fill Unit Cost (what you buy at) and Unit Selling Price "
            "(what you sell at).")
    ws.cell(row=ITEMS_LAST + 2, column=1, value=note).font = Font(
        italic=True, color="808080")


# ----------------------------------------------------------------------------
# 2. STOCK ENTRY (daily transactions)  <-- main data entry sheet
# ----------------------------------------------------------------------------
# Columns:
#  A Date | B Item Code | C Item Name | D Category | E Opening | F Purchases
#  G Damages | H Closing | I Qty Sold | J Unit Cost | K Unit Price
#  L Closing Stock Value | M Sales Value | N Purchase Value | O Damage Value
#  P Cost of Sales | Q Gross Profit
ENTRY_HEADERS = [
    ("Date", ENTER_FILL),
    ("Item Code", ENTER_FILL),
    ("Item Name", AUTO_FILL),
    ("Category", AUTO_FILL),
    ("Opening Stock", ENTER_FILL),
    ("Purchases / Additions", ENTER_FILL),
    ("Damages / Losses", ENTER_FILL),
    ("Closing Stock", ENTER_FILL),
    ("Quantity Sold", AUTO_FILL),
    ("Unit Cost", AUTO_FILL),
    ("Unit Sell Price", AUTO_FILL),
    ("Closing Stock Value", AUTO_FILL),
    ("Sales Value", AUTO_FILL),
    ("Purchase Value", AUTO_FILL),
    ("Damage Value", AUTO_FILL),
    ("Cost of Sales", AUTO_FILL),
    ("Gross Profit", AUTO_FILL),
]


def build_entry():
    ws = ws_entry
    last_col = len(ENTRY_HEADERS)
    banner(ws, "DAILY STOCK ENTRY  -  staff fill ONLY the yellow columns",
           1, last_col, fill=NAVY)

    for i, (h, fill) in enumerate(ENTRY_HEADERS, start=1):
        ws.cell(row=2, column=i, value=h)
    style_header_row(ws, 2, 1, last_col, fill=BLUE)

    items_rng = f"Items!$A${ITEMS_FIRST}:$F${ITEMS_LAST}"

    for r in range(ENTRY_FIRST, ENTRY_LAST + 1):
        B = f"$B{r}"
        gate = f'IF({B}="","",'  # blank when no item code on the row
        formulas = {
            3:  f'=IFERROR(VLOOKUP({B},{items_rng},2,FALSE),"")',     # name
            4:  f'=IFERROR(VLOOKUP({B},{items_rng},3,FALSE),"")',     # category
            9:  f'={gate}E{r}+F{r}-G{r}-H{r})',                       # qty sold
            10: f'=IFERROR(VLOOKUP({B},{items_rng},5,FALSE),"")',     # unit cost
            11: f'=IFERROR(VLOOKUP({B},{items_rng},6,FALSE),"")',     # unit price
            12: f'={gate}IFERROR(H{r}*$J{r},0))',                     # closing value
            13: f'={gate}IFERROR(I{r}*$K{r},0))',                     # sales value
            14: f'={gate}IFERROR(F{r}*$J{r},0))',                     # purchase value
            15: f'={gate}IFERROR(G{r}*$J{r},0))',                     # damage value
            16: f'={gate}IFERROR(I{r}*$J{r},0))',                     # cost of sales
            17: f'={gate}IFERROR(M{r}-P{r},0))',                      # gross profit
        }
        for col in range(1, last_col + 1):
            cell = ws.cell(row=r, column=col)
            cell.border = BORDER
            if col in formulas:
                cell.value = formulas[col]
                cell.fill = PatternFill("solid", fgColor=AUTO_FILL)
            elif ENTRY_HEADERS[col - 1][1] == ENTER_FILL:
                cell.fill = PatternFill("solid", fgColor=ENTER_FILL)
            # number formats
            if col == 1:
                cell.number_format = DATE_FMT
            elif col in (5, 6, 7, 8, 9):
                cell.number_format = QTY_FMT
            elif col >= 10:
                cell.number_format = CURRENCY_FMT

    # widths
    widths = [12, 11, 22, 14, 11, 14, 12, 11, 11, 11, 12, 15, 13, 13, 12, 12, 12]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "C3"

    # dropdown for Item Code
    dv = DataValidation(
        type="list",
        formula1=f"=Items!$A${ITEMS_FIRST}:$A${ITEMS_LAST}",
        allow_blank=True,
    )
    dv.error = "Pick an Item Code from the list (add new items on the Items sheet)."
    dv.errorTitle = "Unknown Item"
    dv.prompt = "Choose an Item Code"
    dv.promptTitle = "Item Code"
    ws.add_data_validation(dv)
    dv.add(f"B{ENTRY_FIRST}:B{ENTRY_LAST}")

    # non-negative validation on numeric entry columns
    dv_num = DataValidation(type="decimal", operator="greaterThanOrEqual",
                            formula1="0", allow_blank=True)
    dv_num.error = "Please enter a number that is zero or greater."
    dv_num.errorTitle = "Invalid quantity"
    ws.add_data_validation(dv_num)
    for col in ("E", "F", "G", "H"):
        dv_num.add(f"{col}{ENTRY_FIRST}:{col}{ENTRY_LAST}")


# ----------------------------------------------------------------------------
# 3. DAILY SUMMARY  (driven by Dashboard Year + Month)
# ----------------------------------------------------------------------------
def build_daily():
    ws = ws_daily
    banner(ws, "DAILY STOCK SUMMARY  (set the month on the Dashboard sheet)",
           1, 9, fill=NAVY)
    sub = ws.cell(row=2, column=1,
                  value="Month shown:")
    sub.font = Font(bold=True)
    ws.cell(row=2, column=2,
            value='=TEXT(DATE(Dashboard!$B$3,Dashboard!$B$4,1),"mmmm yyyy")')

    headers = ["Day", "Date", "Quantity Sold", "Sales Value",
               "Cost of Sales", "Gross Profit", "Purchases Value",
               "Damage Value", "Closing Stock Value"]
    hrow = 3
    for i, h in enumerate(headers, start=1):
        ws.cell(row=hrow, column=i, value=h)
    style_header_row(ws, hrow, 1, 9, fill=BLUE)

    Y = "Dashboard!$B$3"
    M = "Dashboard!$B$4"
    se = "'Stock Entry'"
    first = hrow + 1
    for d in range(1, 32):
        r = hrow + d
        ws.cell(row=r, column=1, value=d).number_format = QTY_FMT
        # date only if the day exists within the chosen month
        date_f = (f'=IF({d}<=DAY(EOMONTH(DATE({Y},{M},1),0)),'
                  f'DATE({Y},{M},{d}),"")')
        dcell = ws.cell(row=r, column=2, value=date_f)
        dcell.number_format = DATE_FMT
        date_ref = f"$B{r}"
        cond = f'IF({date_ref}="","",'
        ws.cell(row=r, column=3,
                value=f'={cond}SUMIFS({se}!$I:$I,{se}!$A:$A,{date_ref}))')
        ws.cell(row=r, column=4,
                value=f'={cond}SUMIFS({se}!$M:$M,{se}!$A:$A,{date_ref}))')
        ws.cell(row=r, column=5,
                value=f'={cond}SUMIFS({se}!$P:$P,{se}!$A:$A,{date_ref}))')
        ws.cell(row=r, column=6,
                value=f'={cond}SUMIFS({se}!$Q:$Q,{se}!$A:$A,{date_ref}))')
        ws.cell(row=r, column=7,
                value=f'={cond}SUMIFS({se}!$N:$N,{se}!$A:$A,{date_ref}))')
        ws.cell(row=r, column=8,
                value=f'={cond}SUMIFS({se}!$O:$O,{se}!$A:$A,{date_ref}))')
        ws.cell(row=r, column=9,
                value=f'={cond}SUMIFS({se}!$L:$L,{se}!$A:$A,{date_ref}))')
        for c in range(3, 10):
            cell = ws.cell(row=r, column=c)
            cell.number_format = QTY_FMT if c == 3 else CURRENCY_FMT
            cell.border = BORDER
        for c in (1, 2):
            ws.cell(row=r, column=c).border = BORDER

    last = hrow + 31
    # totals row
    tr = last + 1
    ws.cell(row=tr, column=2, value="TOTAL").font = Font(bold=True)
    for c in range(3, 10):
        col = get_column_letter(c)
        cell = ws.cell(row=tr, column=c,
                       value=f"=SUM({col}{first}:{col}{last})")
        cell.font = Font(bold=True)
        cell.number_format = QTY_FMT if c == 3 else CURRENCY_FMT
        cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        cell.border = BORDER

    widths = [6, 13, 14, 14, 14, 14, 15, 13, 18]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A4"
    return first, last


# ----------------------------------------------------------------------------
# 4. MONTHLY SUMMARY (driven by Dashboard Year)
# ----------------------------------------------------------------------------
def build_monthly():
    ws = ws_monthly
    banner(ws, "MONTHLY STOCK SUMMARY  (set the year on the Dashboard sheet)",
           1, 8, fill=NAVY)
    ws.cell(row=2, column=1, value="Year shown:").font = Font(bold=True)
    ws.cell(row=2, column=2, value="=Dashboard!$B$3")

    headers = ["Month #", "Month", "Quantity Sold", "Sales Value",
               "Cost of Sales", "Gross Profit", "Purchases Value",
               "Damage Value"]
    hrow = 3
    for i, h in enumerate(headers, start=1):
        ws.cell(row=hrow, column=i, value=h)
    style_header_row(ws, hrow, 1, 8, fill=BLUE)

    Y = "Dashboard!$B$3"
    se = "'Stock Entry'"
    first = hrow + 1
    for m in range(1, 13):
        r = hrow + m
        ws.cell(row=r, column=1, value=m).number_format = QTY_FMT
        ws.cell(row=r, column=2,
                value=f'=TEXT(DATE({Y},{m},1),"mmmm")')
        fday = f"DATE({Y},{m},1)"
        lday = f"EOMONTH(DATE({Y},{m},1),0)"
        crit = (f'{se}!$A:$A,">="&{fday},{se}!$A:$A,"<="&{lday}')
        ws.cell(row=r, column=3, value=f'=SUMIFS({se}!$I:$I,{crit})')
        ws.cell(row=r, column=4, value=f'=SUMIFS({se}!$M:$M,{crit})')
        ws.cell(row=r, column=5, value=f'=SUMIFS({se}!$P:$P,{crit})')
        ws.cell(row=r, column=6, value=f'=SUMIFS({se}!$Q:$Q,{crit})')
        ws.cell(row=r, column=7, value=f'=SUMIFS({se}!$N:$N,{crit})')
        ws.cell(row=r, column=8, value=f'=SUMIFS({se}!$O:$O,{crit})')
        for c in range(3, 9):
            cell = ws.cell(row=r, column=c)
            cell.number_format = QTY_FMT if c == 3 else CURRENCY_FMT
            cell.border = BORDER
        for c in (1, 2):
            ws.cell(row=r, column=c).border = BORDER

    last = hrow + 12
    tr = last + 1
    ws.cell(row=tr, column=2, value="TOTAL").font = Font(bold=True)
    for c in range(3, 9):
        col = get_column_letter(c)
        cell = ws.cell(row=tr, column=c,
                       value=f"=SUM({col}{first}:{col}{last})")
        cell.font = Font(bold=True)
        cell.number_format = QTY_FMT if c == 3 else CURRENCY_FMT
        cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        cell.border = BORDER

    widths = [9, 14, 14, 14, 14, 14, 15, 13]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A4"
    return first, last


# ----------------------------------------------------------------------------
# 5. STOCK VALUE REPORT (current snapshot per item)
# ----------------------------------------------------------------------------
def build_value():
    ws = ws_value
    banner(ws, "STOCK VALUE REPORT  -  current balance & value per item",
           1, 10, fill=NAVY)
    headers = ["Item Code", "Item Name", "Category", "Unit Cost",
               "Current Stock (Balance)", "Stock Value",
               "Total Purchased", "Total Damaged", "Total Sold",
               "Total Sales Value"]
    hrow = 2
    for i, h in enumerate(headers, start=1):
        ws.cell(row=hrow, column=i, value=h)
    style_header_row(ws, hrow, 1, 10, fill=BLUE)

    se = "'Stock Entry'"
    items_rng = f"Items!$A${ITEMS_FIRST}:$F${ITEMS_LAST}"
    first = hrow + 1
    out_r = first
    for ir in range(ITEMS_FIRST, ITEMS_LAST + 1):
        code = f"Items!$A{ir}"
        gate = f'IF({code}="","",'
        # latest closing balance = closing stock on the most recent date entered
        latest = f"MAXIFS({se}!$A:$A,{se}!$B:$B,{code})"
        cur = (f'IFERROR(IF({latest}=0,0,'
               f'SUMIFS({se}!$H:$H,{se}!$B:$B,{code},{se}!$A:$A,{latest})),0)')
        ws.cell(row=out_r, column=1, value=f'={gate}{code})')
        ws.cell(row=out_r, column=2,
                value=f'={gate}IFERROR(VLOOKUP({code},{items_rng},2,FALSE),""))')
        ws.cell(row=out_r, column=3,
                value=f'={gate}IFERROR(VLOOKUP({code},{items_rng},3,FALSE),""))')
        ws.cell(row=out_r, column=4,
                value=f'={gate}IFERROR(VLOOKUP({code},{items_rng},5,FALSE),""))')
        ws.cell(row=out_r, column=5, value=f'={gate}{cur})')
        ws.cell(row=out_r, column=6,
                value=f'={gate}IFERROR(E{out_r}*D{out_r},0))')
        ws.cell(row=out_r, column=7,
                value=f'={gate}SUMIFS({se}!$F:$F,{se}!$B:$B,{code}))')
        ws.cell(row=out_r, column=8,
                value=f'={gate}SUMIFS({se}!$G:$G,{se}!$B:$B,{code}))')
        ws.cell(row=out_r, column=9,
                value=f'={gate}SUMIFS({se}!$I:$I,{se}!$B:$B,{code}))')
        ws.cell(row=out_r, column=10,
                value=f'={gate}SUMIFS({se}!$M:$M,{se}!$B:$B,{code}))')
        for c in range(1, 11):
            cell = ws.cell(row=out_r, column=c)
            cell.border = BORDER
            if c == 4 or c == 6 or c == 10:
                cell.number_format = CURRENCY_FMT
            elif c in (5, 7, 8, 9):
                cell.number_format = QTY_FMT
        out_r += 1

    last = out_r - 1
    tr = last + 1
    ws.cell(row=tr, column=2, value="TOTAL STOCK VALUE").font = Font(bold=True)
    for c in (6, 10):
        col = get_column_letter(c)
        cell = ws.cell(row=tr, column=c,
                       value=f"=SUM({col}{first}:{col}{last})")
        cell.font = Font(bold=True, color=NAVY)
        cell.number_format = CURRENCY_FMT
        cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        cell.border = BORDER

    widths = [11, 24, 14, 12, 18, 16, 14, 14, 12, 16]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A3"


# ----------------------------------------------------------------------------
# 6. DASHBOARD (settings, KPIs, line charts)
# ----------------------------------------------------------------------------
def build_dashboard(daily_rows, monthly_rows):
    ws = ws_dash
    banner(ws, "INVENTORY DASHBOARD", 1, 10, fill=NAVY, size=18)

    # ---- Settings ----
    ws.cell(row=3, column=1, value="Report Year:").font = Font(bold=True)
    yc = ws.cell(row=3, column=2, value=2026)
    ws.cell(row=4, column=1, value="Report Month:").font = Font(bold=True)
    mc = ws.cell(row=4, column=2, value=6)
    for cell in (yc, mc):
        cell.fill = PatternFill("solid", fgColor=ENTER_FILL)
        cell.font = Font(bold=True, size=12)
        cell.alignment = Alignment(horizontal="center")
        cell.border = BORDER
    ws.cell(row=5, column=1, value="Showing:").font = Font(bold=True)
    ws.cell(row=5, column=2,
            value='=TEXT(DATE($B$3,$B$4,1),"mmmm yyyy")').font = Font(
        bold=True, color=BLUE)
    # month validation 1-12
    dv_m = DataValidation(type="whole", operator="between",
                          formula1="1", formula2="12")
    ws.add_data_validation(dv_m)
    dv_m.add("B4")

    # ---- KPI cards ----
    df, dl = daily_rows
    mf, ml = monthly_rows
    kpis = [
        ("Sales Value (Month)",  f"=SUM('Daily Summary'!$D${df}:$D${dl})",
         CURRENCY_FMT),
        ("Gross Profit (Month)", f"=SUM('Daily Summary'!$F${df}:$F${dl})",
         CURRENCY_FMT),
        ("Quantity Sold (Month)", f"=SUM('Daily Summary'!$C${df}:$C${dl})",
         QTY_FMT),
        ("Damage Value (Month)", f"=SUM('Daily Summary'!$H${df}:$H${dl})",
         CURRENCY_FMT),
        ("Current Stock Value",
         f"=SUM('Stock Value Report'!$F$3:$F${2 + (ITEMS_LAST-ITEMS_FIRST+1)})",
         CURRENCY_FMT),
        ("Sales Value (Year)",   f"=SUM('Monthly Summary'!$D${mf}:$D${ml})",
         CURRENCY_FMT),
    ]
    start_row = 7
    col_pairs = [(1, 2), (4, 5), (7, 8)]
    idx = 0
    for block in range(2):                # two rows of cards
        for (lc, vc) in col_pairs:
            label, formula, fmt = kpis[idx]
            r = start_row + block * 3
            lcell = ws.cell(row=r, column=lc, value=label)
            ws.merge_cells(start_row=r, start_column=lc,
                           end_row=r, end_column=vc)
            lcell.font = Font(bold=True, color=WHITE, size=10)
            lcell.fill = PatternFill("solid", fgColor=KPI_FILL)
            lcell.alignment = Alignment(horizontal="center")
            vcell = ws.cell(row=r + 1, column=lc, value=formula)
            ws.merge_cells(start_row=r + 1, start_column=lc,
                           end_row=r + 1, end_column=vc)
            vcell.number_format = fmt
            vcell.font = Font(bold=True, size=14, color=NAVY)
            vcell.alignment = Alignment(horizontal="center")
            vcell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
            idx += 1

    for col in range(1, 11):
        ws.column_dimensions[get_column_letter(col)].width = 14

    # ---- Line chart 1: Daily Sales Value ----
    c1 = LineChart()
    c1.title = "Daily Sales Value (selected month)"
    c1.style = 12
    c1.height = 8
    c1.width = 18
    c1.y_axis.title = "Value"
    c1.x_axis.title = "Date"
    c1.x_axis.number_format = DATE_FMT
    c1.x_axis.majorGridlines = ChartLines()
    data = Reference(ws_daily, min_col=4, max_col=4, min_row=3, max_row=dl)
    cats = Reference(ws_daily, min_col=2, max_col=2, min_row=df, max_row=dl)
    c1.add_data(data, titles_from_data=True)
    c1.set_categories(cats)
    ws.add_chart(c1, "A14")

    # ---- Line chart 2: Daily Closing Stock Value ----
    c2 = LineChart()
    c2.title = "Daily Closing Stock Value (selected month)"
    c2.style = 13
    c2.height = 8
    c2.width = 18
    c2.y_axis.title = "Value"
    c2.x_axis.title = "Date"
    c2.x_axis.number_format = DATE_FMT
    data2 = Reference(ws_daily, min_col=9, max_col=9, min_row=3, max_row=dl)
    c2.add_data(data2, titles_from_data=True)
    c2.set_categories(cats)
    ws.add_chart(c2, "A31")

    # ---- Line chart 3: Monthly Sales vs Gross Profit ----
    c3 = LineChart()
    c3.title = "Monthly Sales Value vs Gross Profit (selected year)"
    c3.style = 10
    c3.height = 8
    c3.width = 18
    c3.y_axis.title = "Value"
    c3.x_axis.title = "Month"
    c3.x_axis.majorGridlines = ChartLines()
    data3 = Reference(ws_monthly, min_col=4, max_col=4, min_row=3, max_row=ml)
    gp3 = Reference(ws_monthly, min_col=6, max_col=6, min_row=3, max_row=ml)
    cats3 = Reference(ws_monthly, min_col=2, max_col=2, min_row=mf, max_row=ml)
    c3.add_data(data3, titles_from_data=True)
    c3.add_data(gp3, titles_from_data=True)
    c3.set_categories(cats3)
    ws.add_chart(c3, "A48")


# ----------------------------------------------------------------------------
# 7. INSTRUCTIONS
# ----------------------------------------------------------------------------
def build_instructions():
    ws = ws_inst
    ws.sheet_view.showGridLines = False
    banner(ws, "INVENTORY MANAGEMENT SYSTEM  (Stock Control System)",
           1, 8, fill=NAVY, size=16)
    ws.cell(row=2, column=1,
            value="A simple, automatic stock control workbook for retail.")\
        .font = Font(italic=True, color="808080")

    lines = [
        ("", ""),
        ("HOW IT WORKS", "head"),
        ("Staff enter ONLY the figures in the YELLOW cells. Everything else "
         "(quantity sold, balances, values, summaries and charts) is "
         "calculated automatically.", "body"),
        ("", ""),
        ("THE SHEETS", "head"),
        ("1. Items  -  one-time setup. List every product with its Unit Cost "
         "and Unit Selling Price. Each product needs a unique Item Code.",
         "body"),
        ("2. Stock Entry  -  the daily work. For each product each day, choose "
         "the Date and Item Code, then type Opening Stock, Purchases/Additions, "
         "Damages/Losses and Closing Stock.", "body"),
        ("3. Daily Summary  -  automatic totals for every day of the month you "
         "select on the Dashboard.", "body"),
        ("4. Monthly Summary  -  automatic totals for each month of the year "
         "you select on the Dashboard.", "body"),
        ("5. Stock Value Report  -  current balance and value of every item, "
         "plus totals purchased / damaged / sold.", "body"),
        ("6. Dashboard  -  key figures (KPIs) and LINE CHARTS. Set the Report "
         "Year and Report Month here; the whole workbook follows.", "body"),
        ("", ""),
        ("THE AUTOMATIC CALCULATIONS", "head"),
        ("Quantity Sold = Opening Stock + Purchases - Damages/Losses - "
         "Closing Stock", "calc"),
        ("Stock Balance = Closing Stock (carried as the running balance)",
         "calc"),
        ("Closing Stock Value = Closing Stock x Unit Cost", "calc"),
        ("Sales Value = Quantity Sold x Unit Selling Price", "calc"),
        ("Gross Profit = Sales Value - (Quantity Sold x Unit Cost)", "calc"),
        ("", ""),
        ("DAILY ROUTINE FOR THE ACCOUNT OFFICER", "head"),
        ("Step 1: Open the Stock Entry sheet.", "body"),
        ("Step 2: On a new row, pick today's Date and the Item Code.", "body"),
        ("Step 3: Type Opening Stock (usually yesterday's Closing Stock).",
         "body"),
        ("Step 4: Type any Purchases/Additions received today.", "body"),
        ("Step 5: Type any Damages/Losses.", "body"),
        ("Step 6: Count the goods and type the Closing Stock.", "body"),
        ("Step 7: Repeat for each product. Done - reports update by themselves.",
         "body"),
        ("", ""),
        ("COLOUR KEY", "head"),
        ("Yellow cells = TYPE here.    Grey cells = automatic, do not edit.",
         "body"),
        ("", ""),
        ("TIP", "head"),
        ("Save a copy of this file with the month in its name (e.g. "
         "'Stock - June 2026.xlsx') so you keep a record for each period.",
         "body"),
    ]
    r = 4
    for text, kind in lines:
        cell = ws.cell(row=r, column=1, value=text)
        if kind == "head":
            cell.font = Font(bold=True, size=12, color=BLUE)
        elif kind == "calc":
            cell.font = Font(bold=True, color=GREEN, size=11)
        elif kind == "body":
            cell.font = Font(size=11, color="404040")
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
        r += 1

    # colour legend swatches
    ws.cell(row=r + 1, column=1).fill = PatternFill("solid", fgColor=ENTER_FILL)
    ws.cell(row=r + 1, column=1, value="ENTER")
    ws.cell(row=r + 1, column=2).fill = PatternFill("solid", fgColor=AUTO_FILL)
    ws.cell(row=r + 1, column=2, value="AUTO")

    ws.column_dimensions["A"].width = 30
    for c in "BCDEFGH":
        ws.column_dimensions[c].width = 12


# ============================================================================
# Run builders
# ============================================================================
build_instructions()  # noqa: E305
build_items()
build_entry()
daily_rows = build_daily()
monthly_rows = build_monthly()
build_value()
build_dashboard(daily_rows, monthly_rows)

wb.active = wb.sheetnames.index("Dashboard")
wb.save(OUTPUT_FILE)
print(f"Created {OUTPUT_FILE} with sheets: {wb.sheetnames}")
