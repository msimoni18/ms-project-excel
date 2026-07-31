"""`Setup` sheet: the calendar, timeline controls, and project headline figures.

Everything downstream reads these through named ranges, so retuning the working
week or scrolling the chart is a single-cell edit.
"""

import datetime as dt

from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

from .. import config as C
from .. import formulas as f
from ..styles import (BORDER_BOX, CENTER, FILL_INPUT, FONT_LABEL, FONT_NOTE,
                      FONT_TITLE, LEFT, UNLOCKED, style_calc, style_header)
from . import lists

SUMMARY_ROWS = [
    ("Tasks", "tasks", None),
    ("Starts", "start", C.FMT_DATE),
    ("Finishes", "finish", C.FMT_DATE),
    ("Complete", "done", C.FMT_PCT),
    ("Total work (h)", "work", C.FMT_HOURS),
]

DEFAULTS = {
    "ProjectTitle": "New Project",
    "HoursPerDay": 8,
    "WeekendCode": "0000011",
    "ScaleMode": C.DEFAULT_SCALE,
}


def build(wb, project_start=None, defaults=None):
    ws = wb.create_sheet(C.SH_SETUP)
    values = dict(DEFAULTS)
    if defaults:
        values.update(defaults)
    project_start = project_start or _next_monday()

    ws["B2"] = "Project Setup"
    ws["B2"].font = FONT_TITLE

    _settings(ws, values, project_start)
    _holidays(ws)
    _summary(ws)
    _legend(ws)
    _validation(ws)

    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 26
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 52
    ws.column_dimensions["F"].width = 20
    ws.column_dimensions["G"].width = 16
    ws.sheet_view.showGridLines = False
    return ws


def _settings(ws, values, project_start):
    for name, label, cell_ref, note in C.SETUP_FIELDS:
        row = int(cell_ref[1:])
        label_cell = ws[f"{C.SETUP_LABEL_COL}{row}"]
        label_cell.value = label
        label_cell.font = FONT_LABEL
        label_cell.alignment = LEFT

        cell = ws[cell_ref]
        cell.fill = FILL_INPUT
        cell.border = BORDER_BOX
        cell.protection = UNLOCKED
        cell.alignment = CENTER

        if name == "ProjStart":
            cell.value = project_start
            cell.number_format = C.FMT_DATE
        elif name == "TimelineStart":
            cell.value = project_start
            cell.number_format = C.FMT_DATE
        elif name == "WeekendCode":
            cell.number_format = "@"
            cell.value = values["WeekendCode"]
        else:
            cell.value = values.get(name)

        note_cell = ws[f"D{row}"]
        note_cell.value = note
        note_cell.font = FONT_NOTE
        note_cell.alignment = LEFT


def _holidays(ws):
    header = ws[f"{C.SETUP_HOLIDAY_COL}{C.SETUP_HOLIDAY_HEADER_ROW}"]
    header.value = "Holidays (non-working)"
    style_header(header, align=LEFT)

    note = ws[f"D{C.SETUP_HOLIDAY_HEADER_ROW}"]
    note.value = ("Dates listed here are skipped when scheduling, and shaded on "
                  "the chart at Day scale.")
    note.font = FONT_NOTE
    note.alignment = LEFT

    for row in range(C.SETUP_HOLIDAY_FIRST, C.SETUP_HOLIDAY_LAST + 1):
        cell = ws[f"{C.SETUP_HOLIDAY_COL}{row}"]
        cell.fill = FILL_INPUT
        cell.border = BORDER_BOX
        cell.protection = UNLOCKED
        cell.number_format = C.FMT_DATE
        cell.alignment = CENTER


def _summary(ws):
    ws["F3"] = "Project Summary"
    ws["F3"].font = FONT_LABEL

    for i, (label, kind, fmt) in enumerate(SUMMARY_ROWS):
        row = 4 + i
        label_cell = ws[f"F{row}"]
        label_cell.value = label
        label_cell.font = FONT_NOTE
        label_cell.alignment = LEFT

        cell = ws[f"G{row}"]
        cell.value = f.setup_summary(kind)
        style_calc(cell, number_format=fmt)


def _legend(ws):
    row = C.SETUP_HOLIDAY_HEADER_ROW
    ws[f"F{row}"] = "Chart Legend"
    ws[f"F{row}"].font = FONT_LABEL

    from ..styles import fill
    entries = [
        ("Task bar", C.CLR_BAR),
        ("Completed", C.CLR_BAR_DONE),
        ("Summary", C.CLR_SUMMARY),
        ("Milestone", C.CLR_MILESTONE),
        ("Today", C.CLR_TODAY),
        ("Non-working", C.CLR_NONWORKING),
    ]
    for i, (label, color) in enumerate(entries):
        r = row + 1 + i
        swatch = ws[f"F{r}"]
        swatch.fill = fill(color)
        swatch.border = BORDER_BOX
        text = ws[f"G{r}"]
        text.value = label
        text.font = FONT_NOTE
        text.alignment = LEFT


def _validation(ws):
    scale_dv = DataValidation(type="list", formula1=lists.scale_ref(),
                              allow_blank=False, showDropDown=False)
    scale_dv.error = "Pick Day, Week or Month."
    scale_dv.errorTitle = "Timeline scale"
    ws.add_data_validation(scale_dv)
    scale_dv.add(ws[_field_cell("ScaleMode")])

    for name in ("ProjStart", "TimelineStart"):
        dv = DataValidation(type="date", operator="greaterThan",
                            formula1="DATE(1990,1,1)", allow_blank=False)
        dv.error = "Enter a date."
        dv.errorTitle = name
        ws.add_data_validation(dv)
        dv.add(ws[_field_cell(name)])

    hours = DataValidation(type="decimal", operator="between",
                           formula1="1", formula2="24", allow_blank=False)
    hours.error = "Hours per working day must be between 1 and 24."
    hours.errorTitle = "Hours per day"
    ws.add_data_validation(hours)
    hours.add(ws[_field_cell("HoursPerDay")])

    holidays = DataValidation(type="date", operator="greaterThan",
                              formula1="DATE(1990,1,1)", allow_blank=True)
    holidays.error = "Enter a date, or leave blank."
    holidays.errorTitle = "Holiday"
    ws.add_data_validation(holidays)
    holidays.add(f"{C.SETUP_HOLIDAY_COL}{C.SETUP_HOLIDAY_FIRST}:"
                 f"{C.SETUP_HOLIDAY_COL}{C.SETUP_HOLIDAY_LAST}")


def _field_cell(name):
    for n, _label, ref, _note in C.SETUP_FIELDS:
        if n == name:
            return ref
    raise KeyError(name)


def defined_names():
    """Named ranges this sheet publishes, as {name: absolute reference}."""
    out = {}
    for name, _label, ref, _note in C.SETUP_FIELDS:
        col = ref[0]
        row = ref[1:]
        out[name] = f"{C.SH_SETUP}!${col}${row}"
    out["Holidays"] = (f"{C.SH_SETUP}!${C.SETUP_HOLIDAY_COL}${C.SETUP_HOLIDAY_FIRST}"
                       f":${C.SETUP_HOLIDAY_COL}${C.SETUP_HOLIDAY_LAST}")
    return out


def _next_monday(today=None):
    today = today or dt.date.today()
    return today + dt.timedelta(days=(7 - today.weekday()) % 7 or 7)


__all__ = ["build", "defined_names", "L"]
