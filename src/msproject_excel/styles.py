"""Shared fills, fonts, borders and helpers for styling the workbook."""

from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side

from . import config as C


def fill(hex_color):
    return PatternFill("solid", start_color=hex_color, end_color=hex_color)


THIN = Side(style="thin", color=C.CLR_GRID)
HAIR = Side(style="hair", color=C.CLR_GRID)

BORDER_BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BORDER_GRID = Border(left=HAIR, right=HAIR, top=HAIR, bottom=HAIR)

FONT_TITLE = Font(bold=True, size=16, color=C.CLR_SUMMARY)
FONT_HEADER = Font(bold=True, size=9, color=C.CLR_HEADER_FG)
FONT_INPUT = Font(size=10)
FONT_CALC = Font(size=10, color=C.CLR_CALC_FG)
FONT_LABEL = Font(bold=True, size=10, color=C.CLR_SUMMARY)
FONT_NOTE = Font(size=9, italic=True, color="808080")
FONT_BAND = Font(bold=True, size=9, color=C.CLR_SUMMARY)
FONT_TINY = Font(size=8, color=C.CLR_CALC_FG)

FILL_HEADER = fill(C.CLR_HEADER_BG)
FILL_INPUT = fill(C.CLR_INPUT_BG)
FILL_BAND = fill(C.CLR_BAND)

CENTER = Alignment(horizontal="center", vertical="center")
CENTER_WRAP = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center")
RIGHT = Alignment(horizontal="right", vertical="center")

UNLOCKED = Protection(locked=False)
LOCKED = Protection(locked=True)


def style_header(cell, align=None):
    cell.font = FONT_HEADER
    cell.fill = FILL_HEADER
    cell.alignment = align or CENTER_WRAP
    cell.border = BORDER_BOX


def style_input(cell, number_format=None, align=None):
    cell.font = FONT_INPUT
    cell.fill = FILL_INPUT
    cell.border = BORDER_BOX
    cell.protection = UNLOCKED
    cell.alignment = align or CENTER
    if number_format:
        cell.number_format = number_format


def style_calc(cell, number_format=None, align=None):
    cell.font = FONT_CALC
    cell.border = BORDER_BOX
    cell.protection = LOCKED
    cell.alignment = align or CENTER
    if number_format:
        cell.number_format = number_format
