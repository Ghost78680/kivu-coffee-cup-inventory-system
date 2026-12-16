"""Generate the Kivu Coffee Cup inventory and management workbook."""

from __future__ import annotations

import argparse
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter


SHEET_NAMES = [
    "EXECUTIVE DASHBOARD",
    "INVENTORY MASTER",
    "DAILY STOCK REGISTER",
    "STOCK PURCHASES & RECEIVING",
    "BAKERY PRODUCTION REGISTER",
    "DEPARTMENTAL TRANSFER REGISTER",
    "DAILY SALES & CONSUMPTION",
    "DAMAGES & ADJUSTMENTS",
    "INVENTORY VALUATION",
    "STOCK ALERTS",
    "DAILY MANAGEMENT REPORT",
    "WEEKLY & MONTHLY ANALYSIS",
    "PROCUREMENT PLANNING",
    "SETTINGS & USER CONTROL",
]

FIRST_DATA_ROW = 4
MASTER_LAST_ROW = 103
REGISTER_LAST_ROW = 1003
DATE_FORMAT = "dd-mmm-yyyy"
QUANTITY_FORMAT = "#,##0.00;[Red]-#,##0.00;-"
MONEY_FORMAT = '"RWF" #,##0;[Red]("RWF" #,##0);-'

NAVY = "1F385C"
BROWN = "5B3A29"
BEIGE = "F2EEEB"
GOLD = "D4AF37"
PALE_GREEN = "E2F0D9"
PALE_RED = "FCE4D6"
PALE_YELLOW = "FFF2CC"
WHITE = "FFFFFF"
BLACK = "000000"
GRID = "D9D9D9"

NAVY_FILL = PatternFill("solid", fgColor=NAVY)
BROWN_FILL = PatternFill("solid", fgColor=BROWN)
BEIGE_FILL = PatternFill("solid", fgColor=BEIGE)
GOLD_FILL = PatternFill("solid", fgColor=GOLD)
WHITE_BOLD = Font(name="Calibri", size=10, bold=True, color=WHITE)
TITLE_FONT = Font(name="Calibri", size=16, bold=True, color=NAVY)
SECTION_FONT = Font(name="Calibri", size=12, bold=True, color=BROWN)
BODY_FONT = Font(name="Calibri", size=10, color=BLACK)
THIN_BORDER = Border(
    left=Side(style="thin", color=GRID),
    right=Side(style="thin", color=GRID),
    top=Side(style="thin", color=GRID),
    bottom=Side(style="thin", color=GRID),
)

DEPARTMENTS = [
    "Bakery Production",
    "Bakery Shop",
    "Kitchen Town",
    "Resto Town",
    "Resto Musee",
    "Kitchen Musee",
    "Coffee Town",
    "Coffee Musee",
]
USERS = [
    "Marc Murwanashyaka",
    "Store Manager",
    "Head Baker",
    "Chief Accountant",
    "Inventory Clerk",
]
SAMPLE_ITEMS = [
    ("Arabica Coffee Beans 1kg", "Kg", 8500, 12000, 50, 10, 100, 20),
    ("Milk (Fresh) 1L", "L", 1200, 1800, 30, 5, 60, 10),
    ("Wheat Flour 25kg", "Bag", 35000, 48000, 10, 2, 25, 4),
    ("Sugar 50kg", "Bag", 65000, 85000, 8, 2, 20, 3),
]

REGISTER_HEADERS = {
    "DAILY STOCK REGISTER": [
        "Count Date", "Count Reference", "Menu Item", "System Stock",
        "Physical Count", "Variance", "Counted By", "Notes",
    ],
    "STOCK PURCHASES & RECEIVING": [
        "Received Date", "Purchase Reference", "Menu Item", "Quantity Received",
        "Unit Cost (RWF)", "Supplier", "Received By", "Notes", "Total Cost (RWF)",
    ],
    "BAKERY PRODUCTION REGISTER": [
        "Production Date", "Batch Reference", "Menu Item", "Quantity Produced",
        "Unit", "Produced By", "Notes", "Unit Cost (RWF)", "Total Cost (RWF)",
    ],
    "DEPARTMENTAL TRANSFER REGISTER": [
        "Transfer Date", "Transfer Reference", "Menu Item", "Quantity",
        "From Department", "To Department", "Issued By", "Received By", "Notes",
    ],
    "DAILY SALES & CONSUMPTION": [
        "Date", "Receipt / Reference", "Menu Item", "Quantity Sold / Used",
        "Department", "Selling Price (RWF)", "Sales Total (RWF)",
        "Unit Cost (RWF)", "Cost Total (RWF)", "Recorded By", "Notes",
    ],
    "DAMAGES & ADJUSTMENTS": [
        "Date", "Adjustment Reference", "Menu Item", "Quantity",
        "Reason", "Department", "Approved By", "Unit Cost (RWF)",
        "Adjustment Value (RWF)", "Notes",
    ],
}


def _add_table(ws, name: str, headers: list[str], end_row: int) -> None:
    """Create and style a register table with ready-to-use blank entry rows."""
    for column, header in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=column, value=header)
        cell.fill = NAVY_FILL
        cell.font = WHITE_BOLD
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER

    table = Table(
        displayName=name,
        ref=f"A3:{get_column_letter(len(headers))}{end_row}",
    )
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(table)
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = table.ref
    ws.row_dimensions[3].height = 34


def _set_title(ws, title: str, last_column: int) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_column)
    cell = ws.cell(row=1, column=1, value=title)
    cell.font = TITLE_FONT
    cell.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 28


def _lookup_master(row: int, result_column: str, item_column: str = "C") -> str:
    return (
        f'=IF({item_column}{row}="","",'
        f'IFERROR(INDEX(\'INVENTORY MASTER\'!${result_column}${FIRST_DATA_ROW}:'
        f'${result_column}${MASTER_LAST_ROW},MATCH({item_column}{row},'
        f'\'INVENTORY MASTER\'!$A${FIRST_DATA_ROW}:$A${MASTER_LAST_ROW},0)),0))'
    )


def _populate_master(ws) -> None:
    headers = [
        "Menu Item", "Unit", "Unit Cost (RWF)", "Sales Price (RWF)",
        "Opening Stock", "Minimum Stock", "Maximum Stock", "Reorder Level",
        "Stock-IN (Purchases)", "Bakery Production", "Sales / Consumption",
        "Damages / Adjustments", "Closing Stock", "Closing Stock Value (RWF)",
        "Stock Status", "Suggested Reorder Qty", "Last Physical Count",
    ]
    _set_title(ws, "KIVU COFFEE CUP - INVENTORY MASTER & VALUATION SYSTEM", len(headers))
    for column, header in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=column, value=header)
        cell.fill = NAVY_FILL
        cell.font = WHITE_BOLD
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER

    for offset, item in enumerate(SAMPLE_ITEMS, start=FIRST_DATA_ROW):
        for column, value in enumerate(item, start=1):
            ws.cell(row=offset, column=column, value=value)

    for row in range(FIRST_DATA_ROW, MASTER_LAST_ROW + 1):
        formulas = {
            9: f'=IF($A{row}="","",SUMIFS(\'STOCK PURCHASES & RECEIVING\'!$D$4:$D${REGISTER_LAST_ROW},\'STOCK PURCHASES & RECEIVING\'!$C$4:$C${REGISTER_LAST_ROW},$A{row}))',
            10: f'=IF($A{row}="","",SUMIFS(\'BAKERY PRODUCTION REGISTER\'!$D$4:$D${REGISTER_LAST_ROW},\'BAKERY PRODUCTION REGISTER\'!$C$4:$C${REGISTER_LAST_ROW},$A{row}))',
            11: f'=IF($A{row}="","",SUMIFS(\'DAILY SALES & CONSUMPTION\'!$D$4:$D${REGISTER_LAST_ROW},\'DAILY SALES & CONSUMPTION\'!$C$4:$C${REGISTER_LAST_ROW},$A{row}))',
            12: f'=IF($A{row}="","",SUMIFS(\'DAMAGES & ADJUSTMENTS\'!$D$4:$D${REGISTER_LAST_ROW},\'DAMAGES & ADJUSTMENTS\'!$C$4:$C${REGISTER_LAST_ROW},$A{row}))',
            13: f'=IF($A{row}="","",E{row}+I{row}+J{row}-K{row}-L{row})',
            14: f'=IF($A{row}="","",M{row}*C{row})',
            15: f'=IF($A{row}="","",IF(M{row}<=0,"OUT OF STOCK",IF(M{row}<=H{row},"REORDER",IF(M{row}<=F{row},"LOW STOCK",IF(M{row}>=G{row},"OVERSTOCK","NORMAL")))))',
            16: f'=IF($A{row}="","",IF(M{row}<=H{row},MAX(0,G{row}-M{row}),0))',
        }
        for column, formula in formulas.items():
            ws.cell(row=row, column=column, value=formula)
        for column in range(1, len(headers) + 1):
            cell = ws.cell(row=row, column=column)
            cell.font = BODY_FONT
            cell.border = THIN_BORDER
            if column in (3, 4, 14):
                cell.number_format = MONEY_FORMAT
            elif column in (5, 6, 7, 8, 9, 10, 11, 12, 13, 16):
                cell.number_format = QUANTITY_FORMAT
        ws.cell(row=row, column=17).number_format = DATE_FORMAT

    _add_table(ws, "InventoryMaster", headers, MASTER_LAST_ROW)
    ws.conditional_formatting.add(
        f"O{FIRST_DATA_ROW}:O{MASTER_LAST_ROW}",
        FormulaRule(formula=[f'O{FIRST_DATA_ROW}="OUT OF STOCK"'], fill=PatternFill("solid", fgColor=PALE_RED)),
    )
    ws.conditional_formatting.add(
        f"O{FIRST_DATA_ROW}:O{MASTER_LAST_ROW}",
        FormulaRule(formula=[f'O{FIRST_DATA_ROW}="REORDER"'], fill=PatternFill("solid", fgColor=PALE_YELLOW)),
    )
    ws.freeze_panes = "C4"


def _populate_register(ws, name: str, headers: list[str]) -> None:
    _set_title(ws, name, len(headers))
    _add_table(ws, "Register" + str(SHEET_NAMES.index(name) + 1), headers, REGISTER_LAST_ROW)

    for row in range(FIRST_DATA_ROW, REGISTER_LAST_ROW + 1):
        if name == "DAILY STOCK REGISTER":
            ws.cell(row, 4, _lookup_master(row, "M"))
            ws.cell(row, 6, f'=IF(OR(C{row}="",E{row}=""),"",E{row}-D{row})')
        elif name == "STOCK PURCHASES & RECEIVING":
            ws.cell(row, 9, f'=IF(OR(C{row}="",D{row}=""),"",D{row}*E{row})')
        elif name == "BAKERY PRODUCTION REGISTER":
            ws.cell(row, 5, _lookup_master(row, "B"))
            ws.cell(row, 8, _lookup_master(row, "C"))
            ws.cell(row, 9, f'=IF(OR(C{row}="",D{row}=""),"",D{row}*H{row})')
        elif name == "DAILY SALES & CONSUMPTION":
            ws.cell(row, 6, _lookup_master(row, "D"))
            ws.cell(row, 7, f'=IF(OR(C{row}="",D{row}=""),"",D{row}*F{row})')
            ws.cell(row, 8, _lookup_master(row, "C"))
            ws.cell(row, 9, f'=IF(OR(C{row}="",D{row}=""),"",D{row}*H{row})')
        elif name == "DAMAGES & ADJUSTMENTS":
            ws.cell(row, 8, _lookup_master(row, "C"))
            ws.cell(row, 9, f'=IF(OR(C{row}="",D{row}=""),"",D{row}*H{row})')

        for column in range(1, len(headers) + 1):
            cell = ws.cell(row, column)
            cell.font = BODY_FONT
            if column in (1,):
                cell.number_format = DATE_FORMAT
            if column in (4, 5, 6) and name in (
                "DAILY STOCK REGISTER", "STOCK PURCHASES & RECEIVING",
                "BAKERY PRODUCTION REGISTER", "DEPARTMENTAL TRANSFER REGISTER",
                "DAILY SALES & CONSUMPTION", "DAMAGES & ADJUSTMENTS",
            ):
                cell.number_format = QUANTITY_FORMAT

        money_columns = {
            "STOCK PURCHASES & RECEIVING": (5, 9),
            "BAKERY PRODUCTION REGISTER": (8, 9),
            "DAILY SALES & CONSUMPTION": (6, 7, 8, 9),
            "DAMAGES & ADJUSTMENTS": (8, 9),
        }.get(name, ())
        for column in money_columns:
            ws.cell(row, column).number_format = MONEY_FORMAT


def _populate_valuation(wb: Workbook) -> None:
    ws = wb["INVENTORY VALUATION"]
    headers = [
        "Menu Item", "Unit", "Closing Stock", "Unit Cost (RWF)",
        "Stock Value (RWF)", "Sales Price (RWF)", "Potential Sales Value (RWF)",
        "Stock Status",
    ]
    _set_title(ws, "INVENTORY VALUATION - COST AND SELLING PRICE", len(headers))
    _add_table(ws, "InventoryValuation", headers, MASTER_LAST_ROW)
    for row in range(FIRST_DATA_ROW, MASTER_LAST_ROW + 1):
        for column, source in enumerate(("A", "B", "M", "C", "N", "D"), start=1):
            ws.cell(row, column, f'=IF(\'INVENTORY MASTER\'!A{row}="","",\'INVENTORY MASTER\'!{source}{row})')
        ws.cell(row, 7, f'=IF(A{row}="","",C{row}*F{row})')
        ws.cell(row, 8, f'=IF(A{row}="","",\'INVENTORY MASTER\'!O{row})')
        for column in (4, 5, 6, 7):
            ws.cell(row, column).number_format = MONEY_FORMAT
        ws.cell(row, 3).number_format = QUANTITY_FORMAT
        for cell in ws[row]:
            cell.font = BODY_FONT


def _populate_alerts(wb: Workbook) -> None:
    ws = wb["STOCK ALERTS"]
    headers = [
        "Menu Item", "Unit", "Closing Stock", "Reorder Level", "Alert Status",
        "Suggested Order Qty", "Stock Value (RWF)", "Last Physical Count",
    ]
    _set_title(ws, "STOCK ALERTS - ITEMS REQUIRING ATTENTION", len(headers))
    _add_table(ws, "StockAlerts", headers, MASTER_LAST_ROW)
    sources = ("A", "B", "M", "H", "O", "P", "N", "Q")
    for row in range(FIRST_DATA_ROW, MASTER_LAST_ROW + 1):
        for column, source in enumerate(sources, start=1):
            ws.cell(row, column, f'=IF(\'INVENTORY MASTER\'!A{row}="","",\'INVENTORY MASTER\'!{source}{row})')
        ws.cell(row, 7).number_format = MONEY_FORMAT
        ws.cell(row, 3).number_format = QUANTITY_FORMAT
        ws.cell(row, 4).number_format = QUANTITY_FORMAT
        ws.cell(row, 6).number_format = QUANTITY_FORMAT
        ws.cell(row, 8).number_format = DATE_FORMAT
        for cell in ws[row]:
            cell.font = BODY_FONT
    ws.conditional_formatting.add(
        f"E{FIRST_DATA_ROW}:E{MASTER_LAST_ROW}",
        FormulaRule(formula=[f'OR(E{FIRST_DATA_ROW}="OUT OF STOCK",E{FIRST_DATA_ROW}="REORDER",E{FIRST_DATA_ROW}="LOW STOCK")'], fill=PatternFill("solid", fgColor=PALE_RED)),
    )


def _populate_dashboard(wb: Workbook) -> None:
    ws = wb["EXECUTIVE DASHBOARD"]
    ws.sheet_view.showGridLines = False
    ws.merge_cells("B2:M2")
    ws["B2"] = "KIVU COFFEE CUP - EXECUTIVE INVENTORY & BUSINESS INTELLIGENCE"
    ws["B2"].font = TITLE_FONT
    ws["B2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 32

    kpis = [
        ("Inventory Valuation (RWF)", "=SUM('INVENTORY MASTER'!N4:N103)", MONEY_FORMAT),
        ("Products Tracked", "=COUNTA('INVENTORY MASTER'!A4:A103)", "#,##0"),
        ("Items at Reorder Level", '=COUNTIF(\'INVENTORY MASTER\'!O4:O103,"REORDER")', "#,##0"),
        ("Out of Stock Items", '=COUNTIF(\'INVENTORY MASTER\'!O4:O103,"OUT OF STOCK")', "#,##0"),
        ("Sales Today (RWF)", f'=SUMIFS(\'DAILY SALES & CONSUMPTION\'!$G$4:$G${REGISTER_LAST_ROW},\'DAILY SALES & CONSUMPTION\'!$A$4:$A${REGISTER_LAST_ROW},TODAY())', MONEY_FORMAT),
        ("Purchases This Month (RWF)", f'=SUMIFS(\'STOCK PURCHASES & RECEIVING\'!$I$4:$I${REGISTER_LAST_ROW},\'STOCK PURCHASES & RECEIVING\'!$A$4:$A${REGISTER_LAST_ROW},">="&EOMONTH(TODAY(),-1)+1,\'STOCK PURCHASES & RECEIVING\'!$A$4:$A${REGISTER_LAST_ROW},"<"&EOMONTH(TODAY(),0)+1)', MONEY_FORMAT),
        ("Damages This Month (RWF)", f'=SUMIFS(\'DAMAGES & ADJUSTMENTS\'!$I$4:$I${REGISTER_LAST_ROW},\'DAMAGES & ADJUSTMENTS\'!$A$4:$A${REGISTER_LAST_ROW},">="&EOMONTH(TODAY(),-1)+1,\'DAMAGES & ADJUSTMENTS\'!$A$4:$A${REGISTER_LAST_ROW},"<"&EOMONTH(TODAY(),0)+1)', MONEY_FORMAT),
        ("Low / Reorder / Out of Stock", '=COUNTIF(\'INVENTORY MASTER\'!O4:O103,"LOW STOCK")+COUNTIF(\'INVENTORY MASTER\'!O4:O103,"REORDER")+COUNTIF(\'INVENTORY MASTER\'!O4:O103,"OUT OF STOCK")', "#,##0"),
    ]
    for index, (label, formula, number_format) in enumerate(kpis):
        row = 5 + index
        ws.cell(row, 2, label)
        ws.cell(row, 2).fill = BEIGE_FILL
        ws.cell(row, 2).font = BODY_FONT
        ws.cell(row, 2).border = THIN_BORDER
        ws.cell(row, 4, formula)
        ws.cell(row, 4).font = Font(name="Calibri", size=12, bold=True, color=NAVY)
        ws.cell(row, 4).number_format = number_format
        ws.cell(row, 4).border = THIN_BORDER
        ws.row_dimensions[row].height = 24

    chart = BarChart()
    chart.type = "bar"
    chart.style = 10
    chart.title = "Stock Value by Product (RWF)"
    chart.y_axis.title = "Menu Item"
    chart.x_axis.title = "Stock Value (RWF)"
    chart.height = 9
    chart.width = 18
    chart.add_data(
        Reference(wb["INVENTORY MASTER"], min_col=14, min_row=3, max_row=13),
        titles_from_data=True,
    )
    chart.set_categories(Reference(wb["INVENTORY MASTER"], min_col=1, min_row=4, max_row=13))
    ws.add_chart(chart, "F5")
    ws.freeze_panes = "B5"


def _populate_management_report(wb: Workbook) -> None:
    ws = wb["DAILY MANAGEMENT REPORT"]
    _set_title(ws, "DAILY MANAGEMENT REPORT", 5)
    ws["A3"] = "Report Date"
    ws["B3"] = "=TODAY()"
    ws["B3"].number_format = DATE_FORMAT
    ws["A3"].font = SECTION_FONT
    ws["B3"].font = Font(name="Calibri", size=11, bold=True, color=NAVY)
    metrics = [
        ("Sales Revenue (RWF)", "'DAILY SALES & CONSUMPTION'", "G", "A"),
        ("Cost of Sales / Consumption (RWF)", "'DAILY SALES & CONSUMPTION'", "I", "A"),
        ("Units Sold / Consumed", "'DAILY SALES & CONSUMPTION'", "D", "A"),
        ("Purchases Received (RWF)", "'STOCK PURCHASES & RECEIVING'", "I", "A"),
        ("Production Value (RWF)", "'BAKERY PRODUCTION REGISTER'", "I", "A"),
        ("Damages / Adjustments (RWF)", "'DAMAGES & ADJUSTMENTS'", "I", "A"),
    ]
    for row, (label, sheet, amount_column, date_column) in enumerate(metrics, start=5):
        ws.cell(row, 1, label)
        ws.cell(row, 1).fill = BEIGE_FILL
        ws.cell(row, 1).font = BODY_FONT
        ws.cell(row, 1).border = THIN_BORDER
        ws.cell(row, 2, f'=SUMIFS({sheet}!${amount_column}$4:${amount_column}${REGISTER_LAST_ROW},{sheet}!${date_column}$4:${date_column}${REGISTER_LAST_ROW},$B$3)')
        ws.cell(row, 2).font = Font(name="Calibri", size=11, bold=True, color=NAVY)
        ws.cell(row, 2).border = THIN_BORDER
        ws.cell(row, 2).number_format = QUANTITY_FORMAT if "Units" in label else MONEY_FORMAT


def _populate_period_analysis(wb: Workbook) -> None:
    ws = wb["WEEKLY & MONTHLY ANALYSIS"]
    _set_title(ws, "WEEKLY & MONTHLY BUSINESS ANALYSIS", 10)
    weekly_headers = ["Week Starting", "Sales (RWF)", "Units Sold / Used", "Purchases (RWF)", "Damages (RWF)"]
    monthly_headers = ["Month", "Sales (RWF)", "Units Sold / Used", "Purchases (RWF)", "Damages (RWF)"]
    for column, header in enumerate(weekly_headers, start=1):
        ws.cell(3, column, header)
    for column, header in enumerate(monthly_headers, start=7):
        ws.cell(3, column, header)
    for column in list(range(1, 6)) + list(range(7, 12)):
        cell = ws.cell(3, column)
        cell.fill = NAVY_FILL
        cell.font = WHITE_BOLD
        cell.alignment = Alignment(horizontal="center", wrap_text=True)

    for index in range(12):
        row = FIRST_DATA_ROW + index
        ws.cell(row, 1, "=TODAY()-WEEKDAY(TODAY(),2)+1" if index == 0 else f"=A{row-1}-7")
        ws.cell(row, 1).number_format = DATE_FORMAT
        ws.cell(row, 2, f'=SUMIFS(\'DAILY SALES & CONSUMPTION\'!$G$4:$G${REGISTER_LAST_ROW},\'DAILY SALES & CONSUMPTION\'!$A$4:$A${REGISTER_LAST_ROW},">="&A{row},\'DAILY SALES & CONSUMPTION\'!$A$4:$A${REGISTER_LAST_ROW},"<"&A{row}+7)')
        ws.cell(row, 3, f'=SUMIFS(\'DAILY SALES & CONSUMPTION\'!$D$4:$D${REGISTER_LAST_ROW},\'DAILY SALES & CONSUMPTION\'!$A$4:$A${REGISTER_LAST_ROW},">="&A{row},\'DAILY SALES & CONSUMPTION\'!$A$4:$A${REGISTER_LAST_ROW},"<"&A{row}+7)')
        ws.cell(row, 4, f'=SUMIFS(\'STOCK PURCHASES & RECEIVING\'!$I$4:$I${REGISTER_LAST_ROW},\'STOCK PURCHASES & RECEIVING\'!$A$4:$A${REGISTER_LAST_ROW},">="&A{row},\'STOCK PURCHASES & RECEIVING\'!$A$4:$A${REGISTER_LAST_ROW},"<"&A{row}+7)')
        ws.cell(row, 5, f'=SUMIFS(\'DAMAGES & ADJUSTMENTS\'!$I$4:$I${REGISTER_LAST_ROW},\'DAMAGES & ADJUSTMENTS\'!$A$4:$A${REGISTER_LAST_ROW},">="&A{row},\'DAMAGES & ADJUSTMENTS\'!$A$4:$A${REGISTER_LAST_ROW},"<"&A{row}+7)')

        month_row = row
        ws.cell(month_row, 7, "=DATE(YEAR(TODAY()),MONTH(TODAY()),1)" if index == 0 else f"=EDATE(G{month_row-1},-1)")
        ws.cell(month_row, 7).number_format = "mmm yyyy"
        ws.cell(month_row, 8, f'=SUMIFS(\'DAILY SALES & CONSUMPTION\'!$G$4:$G${REGISTER_LAST_ROW},\'DAILY SALES & CONSUMPTION\'!$A$4:$A${REGISTER_LAST_ROW},">="&G{month_row},\'DAILY SALES & CONSUMPTION\'!$A$4:$A${REGISTER_LAST_ROW},"<"&EDATE(G{month_row},1))')
        ws.cell(month_row, 9, f'=SUMIFS(\'DAILY SALES & CONSUMPTION\'!$D$4:$D${REGISTER_LAST_ROW},\'DAILY SALES & CONSUMPTION\'!$A$4:$A${REGISTER_LAST_ROW},">="&G{month_row},\'DAILY SALES & CONSUMPTION\'!$A$4:$A${REGISTER_LAST_ROW},"<"&EDATE(G{month_row},1))')
        ws.cell(month_row, 10, f'=SUMIFS(\'STOCK PURCHASES & RECEIVING\'!$I$4:$I${REGISTER_LAST_ROW},\'STOCK PURCHASES & RECEIVING\'!$A$4:$A${REGISTER_LAST_ROW},">="&G{month_row},\'STOCK PURCHASES & RECEIVING\'!$A$4:$A${REGISTER_LAST_ROW},"<"&EDATE(G{month_row},1))')
        ws.cell(month_row, 11, f'=SUMIFS(\'DAMAGES & ADJUSTMENTS\'!$I$4:$I${REGISTER_LAST_ROW},\'DAMAGES & ADJUSTMENTS\'!$A$4:$A${REGISTER_LAST_ROW},">="&G{month_row},\'DAMAGES & ADJUSTMENTS\'!$A$4:$A${REGISTER_LAST_ROW},"<"&EDATE(G{month_row},1))')

    for row in range(FIRST_DATA_ROW, FIRST_DATA_ROW + 12):
        for column in (2, 4, 5, 8, 10, 11):
            ws.cell(row, column).number_format = MONEY_FORMAT
        for column in (3, 9):
            ws.cell(row, column).number_format = QUANTITY_FORMAT
        for cell in ws[row]:
            cell.font = BODY_FONT
            cell.border = THIN_BORDER
    ws.freeze_panes = "A4"


def _populate_procurement(wb: Workbook) -> None:
    ws = wb["PROCUREMENT PLANNING"]
    headers = [
        "Menu Item", "On Hand", "Reorder Level", "Maximum Stock",
        "Avg Daily Usage (30d)", "Lead Time (Days)", "Safety Stock",
        "Suggested Order Qty", "Preferred Supplier", "Priority",
    ]
    _set_title(ws, "PROCUREMENT PLANNING - REPLENISHMENT RECOMMENDATIONS", len(headers))
    _add_table(ws, "ProcurementPlan", headers, MASTER_LAST_ROW)
    for row in range(FIRST_DATA_ROW, MASTER_LAST_ROW + 1):
        for column, source in enumerate(("A", "M", "H", "G"), start=1):
            ws.cell(row, column, f'=IF(\'INVENTORY MASTER\'!A{row}="","",\'INVENTORY MASTER\'!{source}{row})')
        ws.cell(row, 5, f'=IF(A{row}="","",SUMIFS(\'DAILY SALES & CONSUMPTION\'!$D$4:$D${REGISTER_LAST_ROW},\'DAILY SALES & CONSUMPTION\'!$C$4:$C${REGISTER_LAST_ROW},A{row},\'DAILY SALES & CONSUMPTION\'!$A$4:$A${REGISTER_LAST_ROW},">="&TODAY()-30)/30)')
        ws.cell(row, 8, f'=IF(A{row}="","",IF(B{row}<=C{row},MAX(0,D{row}-B{row},E{row}*IF(F{row}="",0,F{row})+G{row}-B{row}),0))')
        ws.cell(row, 10, f'=IF(A{row}="","",IF(B{row}<=0,"URGENT",IF(B{row}<=C{row},"ORDER","OK")))')
        for column in (2, 3, 4, 5, 6, 7, 8):
            ws.cell(row, column).number_format = QUANTITY_FORMAT
        for cell in ws[row]:
            cell.font = BODY_FONT


def _populate_settings(wb: Workbook) -> None:
    ws = wb["SETTINGS & USER CONTROL"]
    _set_title(ws, "SYSTEM SETTINGS & CONFIGURATION", 6)
    ws["A3"] = "Operational Departments"
    ws["C3"] = "Authorized Users"
    ws["E3"] = "Business Settings"
    for cell in (ws["A3"], ws["C3"], ws["E3"]):
        cell.font = SECTION_FONT
    for row, department in enumerate(DEPARTMENTS, start=4):
        ws.cell(row, 1, department)
    for row, user in enumerate(USERS, start=4):
        ws.cell(row, 3, user)
    settings = [
        ("Business Name", "Kivu Coffee Cup"),
        ("Currency", "RWF"),
        ("Default Report Date", "=TODAY()"),
        ("Workbook Version", "2.0"),
    ]
    for row, (label, value) in enumerate(settings, start=4):
        ws.cell(row, 5, label)
        ws.cell(row, 6, value)
    ws["F6"].number_format = DATE_FORMAT
    for row in range(3, max(4 + len(DEPARTMENTS), 4 + len(USERS), 4 + len(settings))):
        for column in (1, 3, 5, 6):
            ws.cell(row, column).border = THIN_BORDER
            ws.cell(row, column).font = BODY_FONT
    for cell in (ws["A3"], ws["C3"], ws["E3"]):
        cell.fill = GOLD_FILL
    wb.defined_names.add(
        DefinedName("InventoryItems", attr_text=f"'INVENTORY MASTER'!$A${FIRST_DATA_ROW}:$A${MASTER_LAST_ROW}")
    )
    wb.defined_names.add(
        DefinedName("DepartmentList", attr_text=f"'SETTINGS & USER CONTROL'!$A$4:$A${3 + len(DEPARTMENTS)}")
    )
    wb.defined_names.add(
        DefinedName("AuthorizedUsers", attr_text=f"'SETTINGS & USER CONTROL'!$C$4:$C${3 + len(USERS)}")
    )
    ws.freeze_panes = "A4"


def _add_validations(wb: Workbook) -> None:
    for sheet_name in REGISTER_HEADERS:
        ws = wb[sheet_name]
        item_validation = DataValidation(type="list", formula1="=InventoryItems", allow_blank=True)
        item_validation.error = "Select a menu item from INVENTORY MASTER."
        item_validation.errorTitle = "Invalid menu item"
        item_validation.prompt = "Select a menu item from the inventory list."
        item_validation.promptTitle = "Menu item"
        ws.add_data_validation(item_validation)

        item_column = next(
            (column for column, header in enumerate(REGISTER_HEADERS[sheet_name], start=1) if header == "Menu Item"),
            None,
        )
        if item_column is not None:
            item_validation.add(f"{get_column_letter(item_column)}{FIRST_DATA_ROW}:{get_column_letter(item_column)}{REGISTER_LAST_ROW}")

        if sheet_name in ("DEPARTMENTAL TRANSFER REGISTER", "DAILY SALES & CONSUMPTION", "DAMAGES & ADJUSTMENTS"):
            department_validation = DataValidation(type="list", formula1="=DepartmentList", allow_blank=True)
            ws.add_data_validation(department_validation)
            if sheet_name == "DEPARTMENTAL TRANSFER REGISTER":
                department_validation.add(f"E{FIRST_DATA_ROW}:F{REGISTER_LAST_ROW}")
            else:
                department_column = "E" if sheet_name == "DAILY SALES & CONSUMPTION" else "F"
                department_validation.add(f"{department_column}{FIRST_DATA_ROW}:{department_column}{REGISTER_LAST_ROW}")

        user_columns = {
            "DAILY STOCK REGISTER": ("G",),
            "STOCK PURCHASES & RECEIVING": ("G",),
            "BAKERY PRODUCTION REGISTER": ("F",),
            "DEPARTMENTAL TRANSFER REGISTER": ("G", "H"),
            "DAILY SALES & CONSUMPTION": ("J",),
            "DAMAGES & ADJUSTMENTS": ("G",),
        }.get(sheet_name, ())
        if user_columns:
            user_validation = DataValidation(type="list", formula1="=AuthorizedUsers", allow_blank=True)
            ws.add_data_validation(user_validation)
            for column in user_columns:
                user_validation.add(f"{column}{FIRST_DATA_ROW}:{column}{REGISTER_LAST_ROW}")

        for row in range(FIRST_DATA_ROW, REGISTER_LAST_ROW + 1):
            date_column = "A"
            ws[f"{date_column}{row}"].number_format = DATE_FORMAT
        positive_columns = {
            "DAILY STOCK REGISTER": ("E",),
            "STOCK PURCHASES & RECEIVING": ("D", "E"),
            "BAKERY PRODUCTION REGISTER": ("D",),
            "DEPARTMENTAL TRANSFER REGISTER": ("D",),
            "DAILY SALES & CONSUMPTION": ("D",),
            "DAMAGES & ADJUSTMENTS": ("D",),
        }[sheet_name]
        quantity_validation = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
        quantity_validation.error = "Enter a quantity or cost of zero or greater."
        quantity_validation.errorTitle = "Invalid number"
        ws.add_data_validation(quantity_validation)
        for column in positive_columns:
            quantity_validation.add(f"{column}{FIRST_DATA_ROW}:{column}{REGISTER_LAST_ROW}")

    master = wb["INVENTORY MASTER"]
    nonnegative = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
    nonnegative.error = "Enter a value of zero or greater."
    master.add_data_validation(nonnegative)
    for column in ("C", "D", "E", "F", "G", "H"):
        nonnegative.add(f"{column}{FIRST_DATA_ROW}:{column}{MASTER_LAST_ROW}")


def _style_workbook(wb: Workbook) -> None:
    widths = {
        "EXECUTIVE DASHBOARD": {"B": 36, "D": 22, "F": 18},
        "INVENTORY MASTER": {
            "A": 30, "B": 12, "C": 18, "D": 18, "E": 15, "F": 15,
            "G": 15, "H": 15, "I": 19, "J": 18, "K": 19, "L": 20,
            "M": 16, "N": 23, "O": 17, "P": 20, "Q": 19,
        },
        "DAILY STOCK REGISTER": {"A": 16, "B": 20, "C": 30, "G": 22, "H": 32},
        "STOCK PURCHASES & RECEIVING": {"A": 16, "B": 22, "C": 30, "F": 22, "G": 22, "H": 32},
        "BAKERY PRODUCTION REGISTER": {"A": 16, "B": 20, "C": 30, "F": 22, "G": 32},
        "DEPARTMENTAL TRANSFER REGISTER": {"A": 16, "B": 20, "C": 30, "E": 22, "F": 22, "G": 22, "H": 22, "I": 32},
        "DAILY SALES & CONSUMPTION": {"A": 16, "B": 22, "C": 30, "E": 22, "J": 22, "K": 32},
        "DAMAGES & ADJUSTMENTS": {"A": 16, "B": 22, "C": 30, "E": 26, "F": 22, "G": 22, "J": 32},
        "INVENTORY VALUATION": {"A": 30, "B": 12, "H": 20},
        "STOCK ALERTS": {"A": 30, "B": 12, "E": 20, "H": 20},
        "DAILY MANAGEMENT REPORT": {"A": 38, "B": 24},
        "WEEKLY & MONTHLY ANALYSIS": {"A": 18, "B": 22, "C": 20, "D": 22, "E": 22, "G": 18, "H": 22, "I": 20, "J": 22, "K": 22},
        "PROCUREMENT PLANNING": {"A": 30, "I": 24, "J": 16},
        "SETTINGS & USER CONTROL": {"A": 26, "C": 26, "E": 24, "F": 24},
    }
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.tabColor = NAVY if ws.title in ("EXECUTIVE DASHBOARD", "INVENTORY MASTER") else BROWN
        for column_cells in ws.columns:
            letter = get_column_letter(column_cells[0].column)
            if letter in widths.get(ws.title, {}):
                ws.column_dimensions[letter].width = widths[ws.title][letter]
            else:
                header_length = len(str(ws.cell(3, column_cells[0].column).value or ""))
                ws.column_dimensions[letter].width = min(max(header_length + 3, 14), 28)
        ws.sheet_view.zoomScale = 90
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is not None and cell.font == Font():
                    cell.font = BODY_FONT


def build_workbook(output_path: Path) -> Path:
    """Build and save the complete inventory workbook at ``output_path``."""
    wb = Workbook()
    wb.remove(wb.active)
    for name in SHEET_NAMES:
        wb.create_sheet(name)

    _populate_dashboard(wb)
    _populate_master(wb["INVENTORY MASTER"])
    for sheet_name, headers in REGISTER_HEADERS.items():
        _populate_register(wb[sheet_name], sheet_name, headers)
    _populate_valuation(wb)
    _populate_alerts(wb)
    _populate_management_report(wb)
    _populate_period_analysis(wb)
    _populate_procurement(wb)
    _populate_settings(wb)
    _add_validations(wb)
    _style_workbook(wb)

    wb.properties.title = "Kivu Coffee Cup Inventory Management System"
    wb.properties.subject = "Inventory control, valuation, procurement, and management reporting"
    wb.properties.creator = "Kivu Coffee Cup"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    wb.active = 0

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate the Kivu Coffee Cup inventory workbook.")
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=Path(__file__).with_name("KIVU_COFFEE_CUP_Inventory_System.xlsx"),
        help="Output .xlsx path (default: alongside this script).",
    )
    args = parser.parse_args()
    output_path = build_workbook(args.output.expanduser().resolve())
    print(f"Workbook created: {output_path} ({len(SHEET_NAMES)} sheets)")


if __name__ == "__main__":
    main()
