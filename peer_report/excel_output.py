"""Writes the comparison table as a formatted Excel sheet."""
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

SHEET = "Financial Analysis"
BLUE = "1f4e79"


def _fill(color):
    return PatternFill(start_color=color, end_color=color, fill_type="solid")


def _border(style, color):
    side = Side(style=style, color=color)
    return Border(left=side, right=side, top=side, bottom=side)


HEADER_FILL, ROW_FILL, WHITE_FILL, TITLE_FILL = map(_fill, (BLUE, "f8f9fa", "ffffff", "f2f2f2"))
THIN, THICK = _border("thin", "b0b0b0"), _border("medium", BLUE)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center")

# column type -> (minimum width, maximum width)
WIDTHS = {"Name": (25, 40), "RIC": (12, 15), "category": (15, 25),
          "metric": (12, 18), "other": (10, 30)}


def _kind(column):
    if column in ("Name", "RIC"):
        return column
    if column in ("Sub-Industry", "Focus"):
        return "category"
    if column in ("Peer_Group_Type", "Input_Row", "Sector"):
        return "other"
    return "metric"


def _format_cell(cell, kind):
    if kind in ("Name", "RIC"):
        cell.font = Font(name="Calibri", size=11 if kind == "Name" else 10, bold=True, color=BLUE)
        cell.alignment = LEFT
    elif kind == "category":
        cell.alignment = CENTER
    elif kind == "metric":
        cell.alignment = RIGHT
        if cell.value and str(cell.value).replace(".", "").replace("-", "").isdigit():
            try:
                cell.number_format = "#,##0.00" if abs(float(cell.value)) >= 1 else "0.0000"
            except ValueError:
                pass
    else:
        cell.alignment = LEFT


def write_report(table, path, company_count):
    """Write the table to an Excel file with title row, styling and footer."""
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        table.to_excel(writer, sheet_name=SHEET, index=False)
    workbook = load_workbook(path)
    sheet = workbook[SHEET]
    columns = list(table.columns)

    header_height = max(25, max(str(c).count("\n") + 1 for c in columns) * 15 + 10)
    for cell in sheet[1]:
        cell.fill, cell.alignment, cell.border = HEADER_FILL, CENTER, THICK
        cell.font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")

    for number in range(2, len(table) + 2):
        for column, cell in zip(columns, sheet[number]):
            cell.border = THIN
            cell.font = Font(name="Calibri", size=10, color="2f2f2f")
            cell.fill = ROW_FILL if number % 2 == 0 else WHITE_FILL
            _format_cell(cell, _kind(column))
        sheet.row_dimensions[number].height = 20

    for index, (column, cells) in enumerate(zip(columns, sheet.columns), 1):
        longest = max((len(str(c.value)) for c in cells if c.value), default=0)
        low, high = WIDTHS[_kind(column)]
        letter = sheet.cell(row=1, column=index).column_letter
        sheet.column_dimensions[letter].width = min(max(longest + 2, low), high)

    # title row above the header
    sheet.insert_rows(1)
    subject = table["Sub-Industry"].iloc[0] if "Sub-Industry" in table else "PEER ANALYSIS"
    title = sheet.cell(row=1, column=1, value=f"📊 FINANCIAL ANALYSIS REPORT - {subject}")
    title.font = Font(name="Calibri", size=16, bold=True, color=BLUE)
    title.alignment = Alignment(horizontal="center", vertical="center")
    sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(columns))
    for index in range(1, len(columns) + 1):
        sheet.cell(row=1, column=index).fill = TITLE_FILL
        sheet.cell(row=1, column=index).border = THICK
    sheet.row_dimensions[1].height = 35
    sheet.row_dimensions[2].height = header_height
    sheet.freeze_panes = "A3"

    footer_row = len(table) + 3
    footer = sheet.cell(row=footer_row, column=1, value=(
        f"📅 Generated: {pd.Timestamp.now():%Y-%m-%d %H:%M:%S} | 📊 Companies: {company_count}"))
    footer.font = Font(name="Calibri", size=9, italic=True, color="666666")
    footer.alignment = LEFT
    sheet.merge_cells(start_row=footer_row, start_column=1,
                      end_row=footer_row, end_column=min(6, len(columns)))
    workbook.save(path)
