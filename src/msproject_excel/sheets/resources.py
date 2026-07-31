"""`Resources` sheet: the resource list and a weekly workload matrix.

Each grid cell sums the hours every task assigned to that resource lands in that
week. Weeks are Monday-aligned so the five working days are days 0-4 of the
bucket, which is what makes the elementwise clamp in `formulas.res_load` an
exact working-day count.

Known limitation, also stated in the README: the workload view does not subtract
holidays, so a week containing one reads slightly high. Scheduling itself does
honour holidays.
"""

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

from .. import config as C
from .. import formulas as f
from ..styles import (BORDER_GRID, CENTER, FONT_NOTE, FONT_TITLE, LEFT, fill,
                      style_calc, style_header, style_input)


def build(wb):
    ws = wb.create_sheet(C.SH_RESOURCES)

    title = ws.cell(row=1, column=1, value="Resources & Workload")
    title.font = FONT_TITLE
    note = ws.cell(row=2, column=1)
    note.value = ("Hours booked per person per week. Red means more hours than "
                  "that person has in a five-day week.")
    note.font = FONT_NOTE
    note.alignment = LEFT
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=7)

    _headers(ws)
    _week_headers(ws)
    for row in range(C.RES_ROW_FIRST, C.RES_ROW_LAST + 1):
        _row(ws, row)

    _layout(ws)
    _validation(ws)
    _formatting(ws)
    return ws


def _headers(ws):
    for col, (title, _width) in C.RES_HEADERS.items():
        cell = ws.cell(row=C.RES_ROW_HEADER, column=col, value=title)
        style_header(cell, align=LEFT if col <= C.RES_COL_ROLE else CENTER)


def _week_headers(ws):
    for i in range(C.RESOURCE_WEEKS):
        col = C.RES_COL_GRID_FIRST + i
        cell = ws.cell(row=C.RES_ROW_HEADER, column=col)
        prev = f"{L(col - 1)}${C.RES_ROW_HEADER}"
        cell.value = f.res_week_first() if i == 0 else f.res_week_next(prev)
        style_header(cell, align=CENTER)
        cell.font = Font(bold=True, size=7, color=C.CLR_HEADER_FG)
        cell.number_format = "d mmm"


def _row(ws, row):
    for col in C.RES_INPUT_COLS:
        fmt = None
        if col == C.RES_COL_CAPACITY:
            fmt = "0.0"
        elif col == C.RES_COL_RATE:
            fmt = C.FMT_MONEY
        style_input(ws.cell(row=row, column=col), number_format=fmt,
                    align=LEFT if col <= C.RES_COL_ROLE else CENTER)

    style_calc(ws.cell(row=row, column=C.RES_COL_TASKS, value=f.res_task_count(row)))
    style_calc(ws.cell(row=row, column=C.RES_COL_WORK, value=f.res_work(row)),
               number_format=C.FMT_HOURS)
    style_calc(ws.cell(row=row, column=C.RES_COL_COST, value=f.res_cost(row)),
               number_format=C.FMT_MONEY)

    for i in range(C.RESOURCE_WEEKS):
        col = C.RES_COL_GRID_FIRST + i
        cell = ws.cell(row=row, column=col, value=f.res_load(row, col))
        cell.number_format = "0;;"          # hide zeros, keep the grid readable
        cell.font = Font(size=8)
        cell.alignment = CENTER
        cell.border = BORDER_GRID


def _layout(ws):
    for col, (_title, width) in C.RES_HEADERS.items():
        ws.column_dimensions[L(col)].width = width
    ws.column_dimensions[L(C.RES_COL_GRID_FIRST - 1)].width = 1.5
    for i in range(C.RESOURCE_WEEKS):
        ws.column_dimensions[L(C.RES_COL_GRID_FIRST + i)].width = 4.6
    ws.row_dimensions[C.RES_ROW_HEADER].height = 24
    ws.freeze_panes = ws.cell(row=C.RES_ROW_FIRST, column=C.RES_COL_GRID_FIRST)
    ws.sheet_view.showGridLines = False


def _validation(ws):
    capacity = DataValidation(type="decimal", operator="between",
                              formula1="0", formula2="24", allow_blank=True)
    capacity.errorTitle = "Hours per day"
    capacity.error = "Enter the hours this person works in a day, 0 to 24."
    ws.add_data_validation(capacity)
    capacity.add(f"{L(C.RES_COL_CAPACITY)}{C.RES_ROW_FIRST}:"
                 f"{L(C.RES_COL_CAPACITY)}{C.RES_ROW_LAST}")

    rate = DataValidation(type="decimal", operator="greaterThanOrEqual",
                          formula1="0", allow_blank=True)
    rate.errorTitle = "Rate"
    rate.error = "Enter a cost per hour, or leave blank."
    ws.add_data_validation(rate)
    rate.add(f"{L(C.RES_COL_RATE)}{C.RES_ROW_FIRST}:"
             f"{L(C.RES_COL_RATE)}{C.RES_ROW_LAST}")


def _formatting(ws):
    row, col = C.RES_ROW_FIRST, C.RES_COL_GRID_FIRST
    area = (f"{L(C.RES_COL_GRID_FIRST)}{C.RES_ROW_FIRST}:"
            f"{L(C.RES_COL_GRID_LAST)}{C.RES_ROW_LAST}")

    ws.conditional_formatting.add(
        area,
        FormulaRule(formula=[f.cf_overallocated(row, col)[1:]],
                    fill=fill(C.CLR_OVERALLOC),
                    font=Font(color=C.CLR_OVERALLOC_FG, bold=True, size=8),
                    stopIfTrue=True))
    ws.conditional_formatting.add(
        area,
        FormulaRule(formula=[f.cf_allocated(row, col)[1:]],
                    fill=fill(C.CLR_LOAD),
                    font=Font(color=C.CLR_LOAD_FG, size=8),
                    stopIfTrue=True))
