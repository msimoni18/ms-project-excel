"""`Plan` sheet: the task table and the Gantt chart, sharing one set of rows.

Columns A-I are typed in, J-N compute, and the timeline starts at column P.
Freezing panes at the first timeline column gives the MS Project split: the
table stays put while the chart scrolls.

Dates are typed, not derived: a task carries a start plus either an end date or
a duration. A level-1 row with tasks beneath it is a project, and its computed
columns roll up from those tasks -- which is why the typed and computed dates
are separate columns. A cell cannot be both.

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
    for row in (C.ROW_SPAN_FIRST, C.ROW_SPAN_LAST):
        _sentinel_row(ws, row)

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
                   end_row=C.ROW_TITLE, end_column=C.COL_NAME)

    hint = ws.cell(row=C.ROW_TITLE, column=C.COL_START_IN)
    hint.value = ("Type in the tinted columns: a start date plus either an end "
                  "date or a duration.  To insert a task, copy a blank row by "
                  "its row number and Insert Copied Cells where you want it.")
    hint.font = FONT_NOTE
    hint.alignment = LEFT
    ws.merge_cells(start_row=C.ROW_TITLE, start_column=C.COL_START_IN,
                   end_row=C.ROW_TITLE, end_column=C.COL_STATUS)

    bands = ((C.COL_ID, C.COL_PCT_IN, "ENTER"),
             (C.COL_START, C.COL_STATUS, "CALCULATED"))
    for first_col, last_col, text in bands:
        first, last = L(first_col), L(last_col)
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
    inp(C.COL_OWNER, align=LEFT)
    inp(C.COL_START_IN, fmt=C.FMT_DATE)
    inp(C.COL_END_IN, fmt=C.FMT_DATE)
    inp(C.COL_DURATION, fmt=C.FMT_DAYS)
    inp(C.COL_PCT_IN, fmt=C.FMT_PCT)

    calc(C.COL_START, f.start(row), fmt=C.FMT_DATE)
    calc(C.COL_FINISH, f.finish(row), fmt=C.FMT_DATE)
    calc(C.COL_SPAN, f.span(row), fmt=C.FMT_DAYS)
    calc(C.COL_DONE, f.done(row), fmt=C.FMT_PCT)
    calc(C.COL_STATUS, f.status(row), align=LEFT)

    for i in range(C.GANTT_BUCKETS):
        cell = ws.cell(row=row, column=C.COL_GANTT_FIRST + i)
        cell.border = BORDER_GRID

    # Hidden helper columns. These carry the whole outline structure, so a row
    # is only complete once they are filled -- which is why `f.status` and
    # `f.cf_needs_formulas` both shout when they are blank.
    for col, formula in (
            (C.COL_PARENT_ROW, f.parent_row(row)),
            (C.COL_DESC_COUNT, f.desc_count(row)),
            (C.COL_IS_SUMMARY, f.is_summary(row)),
            (C.COL_LEAF_DUR, f.leaf_dur(row)),
            (C.COL_LEAF_PCT, f.leaf_pct(row)),
            (C.COL_LEAF_START, f.leaf_start(row)),
            (C.COL_LEAF_FINISH, f.leaf_finish(row)),
            (C.COL_PROGRESS_END, f.progress_end(row)),
    ):
        ws.cell(row=row, column=col, value=formula)


def _sentinel_row(ws, row):
    """A blank row bracketing the task band -- styled, but never given formulas.

    It has to look like a task row so that a row inserted next to it inherits
    the right tints and borders, and it has to stay empty so that the outline
    scans in `parent_row` and `desc_count` terminate on it. See the geometry
    note in config.py for why both ends need one.
    """
    for col in C.INPUT_COLS:
        style_input(ws.cell(row=row, column=col),
                    align=LEFT if col in (C.COL_NAME, C.COL_OWNER) else CENTER)
    for col in C.CALC_COLS:
        style_calc(ws.cell(row=row, column=col))
    for i in range(C.GANTT_BUCKETS):
        ws.cell(row=row, column=C.COL_GANTT_FIRST + i).border = BORDER_GRID
    ws.row_dimensions[row].hidden = True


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

    for col, title in C.HELP_HEADERS.items():
        cell = ws.cell(row=C.ROW_HEADER, column=col, value=title)
        cell.font = FONT_NOTE
        ws.column_dimensions[L(col)].width = 11
        ws.column_dimensions[L(col)].hidden = True
    note = ws.cell(row=C.ROW_TITLE, column=C.COL_HELP_FIRST)
    note.value = ("Working columns -- leave these alone. They are part of every "
                  "task row, so copy rows by their row number, not by dragging "
                  "across the table.")
    note.font = FONT_NOTE

    ws.row_dimensions[C.ROW_TITLE].height = 22
    ws.row_dimensions[C.ROW_HEADER].height = 30
    ws.freeze_panes = ws.cell(row=C.ROW_SPAN_FIRST, column=C.COL_GANTT_FIRST)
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
    """One column across the whole task band, sentinels included.

    Validation and conditional-formatting areas span the sentinels for the same
    reason the formula ranges do: Excel only widens an area when the inserted
    row is strictly inside it, so an area that stopped at the first or last task
    row would quietly fail to cover a row inserted there.
    """
    letter = L(col)
    return f"{letter}{C.ROW_SPAN_FIRST}:{letter}{C.ROW_SPAN_LAST}"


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
    duration.error = ("Duration is in working days. Use 0 for a milestone, or "
                      "leave it blank and enter an end date instead.")
    ws.add_data_validation(duration)
    duration.add(_rows(C.COL_DURATION))

    pct = DataValidation(type="decimal", operator="between",
                         formula1="0", formula2="1", allow_blank=True)
    pct.errorTitle = "% complete"
    pct.error = "Enter a percentage between 0% and 100%."
    ws.add_data_validation(pct)
    pct.add(_rows(C.COL_PCT_IN))

    for col, title, message in (
            (C.COL_START_IN, "Start",
             "Enter the date this task starts. Weekend dates roll forward."),
            (C.COL_END_IN, "End",
             "Enter the date this task ends, or leave blank and use Dur.")):
        dv = DataValidation(type="date", operator="greaterThan",
                            formula1="DATE(1990,1,1)", allow_blank=True)
        dv.errorTitle = title
        dv.error = message
        ws.add_data_validation(dv)
        dv.add(_rows(col))


# ---------------------------------------------------------------------------
# Conditional formatting
# ---------------------------------------------------------------------------

def _table_formatting(ws):
    """Summary-row tinting, status colours, and greying the leaf-only inputs.

    Every rule formula is generated for `ROW_SPAN_FIRST` because openpyxl
    anchors a FormulaRule at the top-left of the area it is applied to and
    Excel offsets it from there. The anchor row and the area must move together
    or every rule is off by one row.
    """
    row = C.ROW_SPAN_FIRST
    table = f"A{C.ROW_SPAN_FIRST}:{L(C.COL_STATUS)}{C.ROW_SPAN_LAST}"

    # First and stopping: a named row with no helper formulas behind it is
    # broken in a way that would otherwise look like an ordinary unscheduled
    # task. See f.cf_needs_formulas.
    ws.conditional_formatting.add(
        table,
        FormulaRule(formula=[f.cf_needs_formulas(row)[1:]],
                    fill=fill(C.CLR_LATE),
                    font=Font(color=C.CLR_LATE_FG, bold=True, size=10),
                    stopIfTrue=True))

    ws.conditional_formatting.add(
        table,
        FormulaRule(formula=[f.cf_summary_row(row)[1:]],
                    fill=fill(C.CLR_SUMMARY_ROW),
                    font=Font(bold=True, size=10)))

    # Dates, duration and % are entered on leaf rows only; on a summary row the
    # value is rolled up, so grey the input cells out as a hint.
    for col in C.LEAF_INPUT_COLS:
        ws.conditional_formatting.add(
            _rows(col),
            FormulaRule(formula=[f.cf_locked_input(row)[1:]],
                        fill=fill(C.CLR_LOCKED_BG),
                        font=Font(color="A6A6A6", size=10)))

    # An end date before the start date is clamped to one day rather than drawn
    # backwards, so flag it here or the mistake is invisible.
    ws.conditional_formatting.add(
        _rows(C.COL_END_IN),
        FormulaRule(formula=[f.cf_bad_range(row)[1:]],
                    fill=fill(C.CLR_LATE),
                    font=Font(color=C.CLR_LATE_FG, bold=True, size=10)))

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
    row, col = C.ROW_SPAN_FIRST, C.COL_GANTT_FIRST
    area = (f"{L(C.COL_GANTT_FIRST)}{C.ROW_SPAN_FIRST}:"
            f"{L(C.COL_GANTT_LAST)}{C.ROW_SPAN_LAST}")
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
