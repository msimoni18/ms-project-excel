"""`Plan` sheet: the task table and the Gantt chart, sharing one set of rows.

Columns A-J are typed in, K-P compute, and the timeline starts at column R.
Freezing panes at the first timeline column gives the MS Project split: the
table stays put while the chart scrolls.

The chart itself is conditional formatting over an empty date grid -- no shapes,
no macros. Two header rows carry each column's bucket start and bucket end, and
every bar rule is written as "does the task's range overlap this bucket?", which
is why one rule set serves Day, Week and Month scales alike.
"""

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

from .. import config as C
from .. import formulas as f
from ..styles import (BORDER_GRID, CENTER, CENTER_WRAP, FILL_BAND, FONT_BAND,
                      FONT_NOTE, FONT_TITLE, LEFT, fill, style_calc,
                      style_header, style_input)
from . import lists

GANTT_COL_WIDTH = {"Day": 3.0, "Week": 4.2, "Month": 5.0}


def build(wb):
    ws = wb.create_sheet(C.SH_PLAN)

    _title(ws)
    _timeline_headers(ws)
    _table_headers(ws)
    for row in range(C.ROW_FIRST, C.ROW_LAST + 1):
        _task_row(ws, row)

    _layout(ws)
    _validation(ws)
    _table_formatting(ws)
    _gantt_formatting(ws)
    _print_setup(ws)
    return ws


# ---------------------------------------------------------------------------
# Headers
# ---------------------------------------------------------------------------

def _title(ws):
    cell = ws.cell(row=C.ROW_TITLE, column=C.COL_ID, value=f.plan_title())
    cell.font = FONT_TITLE
    cell.alignment = LEFT
    ws.merge_cells(start_row=C.ROW_TITLE, start_column=C.COL_ID,
                   end_row=C.ROW_TITLE, end_column=C.COL_PRED)

    hint = ws.cell(row=C.ROW_TITLE, column=C.COL_SNET)
    hint.value = ("Type in the tinted columns. Everything else, and the whole "
                  "chart, recalculates itself.")
    hint.font = FONT_NOTE
    hint.alignment = LEFT
    ws.merge_cells(start_row=C.ROW_TITLE, start_column=C.COL_SNET,
                   end_row=C.ROW_TITLE, end_column=C.COL_STATUS)

    for span, text in ((("A", "J"), "ENTER"), (("K", "P"), "CALCULATED")):
        first, last = span
        cell = ws[f"{first}{C.ROW_BAND}"]
        cell.value = text
        cell.font = FONT_BAND
        cell.fill = FILL_BAND
        cell.alignment = CENTER
        ws.merge_cells(f"{first}{C.ROW_BAND}:{last}{C.ROW_BAND}")


def _timeline_headers(ws):
    """Bucket start dates (row 3), bucket end dates (row 4, hidden), the
    month band (row 2) and the in-column labels (row 5)."""
    for i in range(C.GANTT_BUCKETS):
        col = C.COL_GANTT_FIRST + i
        letter = L(col)
        prev = f"{L(col - 1)}${C.ROW_BUCKET_START}"
        this_start = f"{letter}${C.ROW_BUCKET_START}"

        start_cell = ws.cell(row=C.ROW_BUCKET_START, column=col)
        start_cell.value = (f.bucket_start_first() if i == 0
                            else f.bucket_start_next(prev))
        start_cell.number_format = "dd-mmm-yy"
        start_cell.font = Font(size=7, color=C.CLR_CALC_FG)
        start_cell.alignment = CENTER

        end_cell = ws.cell(row=C.ROW_BUCKET_END, column=col)
        end_cell.value = f.bucket_end(this_start)
        end_cell.number_format = "dd-mmm-yy"
        end_cell.font = Font(size=7, color=C.CLR_CALC_FG)

        band = ws.cell(row=C.ROW_BAND, column=col)
        band.value = f.bucket_band(this_start, None if i == 0 else prev)
        band.font = FONT_BAND
        band.fill = FILL_BAND
        band.alignment = LEFT

        header = ws.cell(row=C.ROW_HEADER, column=col)
        header.value = f.bucket_header(this_start)
        style_header(header, align=CENTER)
        header.font = Font(bold=True, size=8, color=C.CLR_HEADER_FG)

    ws.row_dimensions[C.ROW_BUCKET_START].hidden = True
    ws.row_dimensions[C.ROW_BUCKET_END].hidden = True


def _table_headers(ws):
    for col, (title, _width) in C.PLAN_HEADERS.items():
        cell = ws.cell(row=C.ROW_HEADER, column=col, value=title)
        style_header(cell, align=LEFT if col == C.COL_NAME else CENTER_WRAP)


# ---------------------------------------------------------------------------
# Task rows
# ---------------------------------------------------------------------------

def _task_row(ws, row):
    def calc(col, formula, fmt=None, align=None):
        cell = ws.cell(row=row, column=col, value=formula)
        style_calc(cell, number_format=fmt, align=align)
        return cell

    def inp(col, fmt=None, align=None):
        cell = ws.cell(row=row, column=col)
        style_input(cell, number_format=fmt, align=align)
        return cell

    calc(C.COL_ID, f.task_id(row))
    inp(C.COL_LEVEL)
    calc(C.COL_WBS, f.wbs(row))
    inp(C.COL_NAME, align=LEFT)
    inp(C.COL_DURATION, fmt=C.FMT_DAYS)
    inp(C.COL_PRED)
    inp(C.COL_SNET, fmt=C.FMT_DATE)
    inp(C.COL_PCT_IN, fmt=C.FMT_PCT)
    inp(C.COL_RESOURCE, align=LEFT)
    inp(C.COL_UNITS, fmt=C.FMT_PCT)

    calc(C.COL_START, f.start(row), fmt=C.FMT_DATE)
    calc(C.COL_FINISH, f.finish(row), fmt=C.FMT_DATE)
    calc(C.COL_SPAN, f.span(row), fmt=C.FMT_DAYS)
    calc(C.COL_DONE, f.done(row), fmt=C.FMT_PCT)
    calc(C.COL_WORK, f.work(row), fmt=C.FMT_HOURS)
    calc(C.COL_STATUS, f.status(row), align=LEFT)

    for i in range(C.GANTT_BUCKETS):
        cell = ws.cell(row=row, column=C.COL_GANTT_FIRST + i)
        cell.border = BORDER_GRID


# ---------------------------------------------------------------------------
# Layout
# ---------------------------------------------------------------------------

def _layout(ws):
    for col, (_title, width) in C.PLAN_HEADERS.items():
        ws.column_dimensions[L(col)].width = width
    ws.column_dimensions[L(C.COL_SPACER)].width = 1.5

    width = GANTT_COL_WIDTH[C.DEFAULT_SCALE]
    for i in range(C.GANTT_BUCKETS):
        ws.column_dimensions[L(C.COL_GANTT_FIRST + i)].width = width

    ws.row_dimensions[C.ROW_TITLE].height = 22
    ws.row_dimensions[C.ROW_HEADER].height = 30
    ws.freeze_panes = ws.cell(row=C.ROW_FIRST, column=C.COL_GANTT_FIRST)
    ws.sheet_view.showGridLines = False


def _print_setup(ws):
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = f"{C.ROW_TITLE}:{C.ROW_HEADER}"
    ws.print_title_cols = f"A:{L(C.COL_STATUS)}"


# ---------------------------------------------------------------------------
# Data validation
# ---------------------------------------------------------------------------

def _rows(col):
    letter = L(col)
    return f"{letter}{C.ROW_FIRST}:{letter}{C.ROW_LAST}"


def _validation(ws):
    level = DataValidation(type="list", formula1=lists.level_ref(),
                           allow_blank=True, showDropDown=False)
    level.errorTitle = "Outline level"
    level.error = f"Use a whole number from 1 to {C.MAX_LEVEL}."
    ws.add_data_validation(level)
    level.add(_rows(C.COL_LEVEL))

    duration = DataValidation(type="decimal", operator="greaterThanOrEqual",
                              formula1="0", allow_blank=True)
    duration.errorTitle = "Duration"
    duration.error = "Duration is in working days. Use 0 for a milestone."
    ws.add_data_validation(duration)
    duration.add(_rows(C.COL_DURATION))

    pct = DataValidation(type="decimal", operator="between",
                         formula1="0", formula2="1", allow_blank=True)
    pct.errorTitle = "% complete"
    pct.error = "Enter a percentage between 0% and 100%."
    ws.add_data_validation(pct)
    pct.add(_rows(C.COL_PCT_IN))

    units = DataValidation(type="decimal", operator="between",
                           formula1="0", formula2="10", allow_blank=True)
    units.errorTitle = "Units"
    units.error = "Units is the share of a person on this task, e.g. 50% or 100%."
    ws.add_data_validation(units)
    units.add(_rows(C.COL_UNITS))

    snet = DataValidation(type="date", operator="greaterThan",
                          formula1="DATE(1990,1,1)", allow_blank=True)
    snet.errorTitle = "Start no earlier than"
    snet.error = "Enter a date, or leave blank to let predecessors decide."
    ws.add_data_validation(snet)
    snet.add(_rows(C.COL_SNET))

    resource = DataValidation(
        type="list",
        formula1=(f"'{C.SH_RESOURCES}'!$A${C.RES_ROW_FIRST}"
                  f":$A${C.RES_ROW_LAST}"),
        allow_blank=True, showDropDown=False)
    resource.errorTitle = "Resource"
    resource.error = "Pick a name from the Resources sheet, or add it there first."
    ws.add_data_validation(resource)
    resource.add(_rows(C.COL_RESOURCE))


# ---------------------------------------------------------------------------
# Conditional formatting
# ---------------------------------------------------------------------------

def _table_formatting(ws):
    """Summary-row tinting, status colours, and greying the leaf-only inputs."""
    row = C.ROW_FIRST
    table = f"A{C.ROW_FIRST}:{L(C.COL_STATUS)}{C.ROW_LAST}"

    ws.conditional_formatting.add(
        table,
        FormulaRule(formula=[f.cf_summary_row(row)[1:]],
                    fill=fill(C.CLR_SUMMARY_ROW),
                    font=Font(bold=True, size=10)))

    # Duration and % are entered on leaf rows only; on a summary row the value
    # is rolled up, so grey the input cells out as a hint.
    for col in (C.COL_DURATION, C.COL_PCT_IN):
        ws.conditional_formatting.add(
            _rows(col),
            FormulaRule(formula=[f.cf_locked_input(row)[1:]],
                        fill=fill(C.CLR_LOCKED_BG),
                        font=Font(color="A6A6A6", size=10)))

    status_colors = [
        ("Complete", C.CLR_DONE, C.CLR_DONE_FG),
        ("Late", C.CLR_LATE, C.CLR_LATE_FG),
    ]
    for text, bg, fg in status_colors:
        ws.conditional_formatting.add(
            _rows(C.COL_STATUS),
            FormulaRule(formula=[f.cf_status_equals(row, text)[1:]],
                        fill=fill(bg), font=Font(color=fg, size=10)))


def _gantt_formatting(ws):
    """The chart. Rules are added most-specific first; openpyxl assigns
    priority in insertion order, and Excel applies the first match that sets a
    given property.

    The today marker sets only a border and does not stop, so a bar can still
    paint underneath it. Every bar rule stops, so the first one that matches
    wins the fill.
    """
    row, col = C.ROW_FIRST, C.COL_GANTT_FIRST
    area = (f"{L(C.COL_GANTT_FIRST)}{C.ROW_FIRST}:"
            f"{L(C.COL_GANTT_LAST)}{C.ROW_LAST}")
    today_side = Side(style="medium", color=C.CLR_TODAY)

    rules = [
        (f.cf_today(row, col), None,
         Border(left=today_side, right=today_side), False),
        (f.cf_milestone(row, col), fill(C.CLR_MILESTONE), None, True),
        (f.cf_progress(row, col), fill(C.CLR_BAR_DONE), None, True),
        (f.cf_summary_bar(row, col), fill(C.CLR_SUMMARY), None, True),
        (f.cf_task_bar(row, col), fill(C.CLR_BAR), None, True),
        (f.cf_nonworking(col), fill(C.CLR_NONWORKING), None, True),
    ]
    for formula, bg, border, stop in rules:
        ws.conditional_formatting.add(
            area,
            FormulaRule(formula=[formula[1:]], fill=bg, border=border,
                        stopIfTrue=stop))


__all__ = ["build", "PatternFill"]
