"""Hidden `_Lists` sheet: sources for the data-validation dropdowns."""

from .. import config as C
from ..styles import FONT_LABEL


def build(wb):
    ws = wb.create_sheet(C.SH_LISTS)
    ws.sheet_state = "hidden"

    ws["A1"] = "Timeline scale"
    ws["A1"].font = FONT_LABEL
    for i, mode in enumerate(C.SCALE_MODES, start=2):
        ws.cell(row=i, column=1, value=mode)

    ws["C1"] = "Outline level"
    ws["C1"].font = FONT_LABEL
    for i, lvl in enumerate(range(1, C.MAX_LEVEL + 1), start=2):
        ws.cell(row=i, column=3, value=lvl)

    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["C"].width = 16
    return ws


def scale_ref():
    return f"'{C.SH_LISTS}'!$A$2:$A${1 + len(C.SCALE_MODES)}"


def level_ref():
    return f"'{C.SH_LISTS}'!$C$2:$C${1 + C.MAX_LEVEL}"
