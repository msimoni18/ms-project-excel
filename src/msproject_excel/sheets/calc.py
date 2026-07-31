"""Hidden `_Calc` sheet: one helper row per Plan task row.

Excel 2016 has no LET, so every intermediate value in the scheduler needs a cell
of its own. This sheet holds them: parsed predecessor links, the outline
structure (parent row, subtree extent, summary flag), and each leaf task's
computed start, finish and work.

Numeric columns emit 0 rather than "" -- SUMPRODUCT raises #VALUE! on text, and
every consumer masks rows by the descendant/leaf condition anyway, so a
placeholder zero is never actually read.
"""

from openpyxl.utils import get_column_letter as L

from .. import config as C
from .. import formulas as f
from ..formulas import CC
from ..styles import FONT_LABEL, FONT_TINY

HEADERS = {}


def _headers():
    if HEADERS:
        return HEADERS
    for k in range(1, C.MAX_PREDS + 1):
        p = CC.pred[k - 1]
        HEADERS[p["raw"]] = f"P{k} raw"
        HEADERS[p["id"]] = f"P{k} id"
        HEADERS[p["type"]] = f"P{k} type"
        HEADERS[p["lag"]] = f"P{k} lag"
    for k, col in enumerate(CC.pred_es, start=1):
        HEADERS[col] = f"P{k} early start"
    HEADERS.update({
        CC.early_start: "Early start",
        CC.parent_row: "Parent row",
        CC.last_desc: "Last descendant",
        CC.is_summary: "Is summary",
        CC.leaf_dur: "Leaf duration",
        CC.leaf_pct: "Leaf % done",
        CC.leaf_start: "Leaf start",
        CC.leaf_finish: "Leaf finish",
        CC.leaf_work: "Leaf work",
        CC.progress_end: "Progress end",
        CC.daily_hours: "Daily hours",
    })
    return HEADERS


def build(wb):
    ws = wb.create_sheet(C.SH_CALC)
    ws.sheet_state = "hidden"

    note = ws.cell(row=1, column=1)
    note.value = ("Helper sheet - generated. Do not edit; every cell here is "
                  "derived from the Plan and Setup sheets.")
    note.font = FONT_LABEL

    headers = _headers()
    for col, title in headers.items():
        cell = ws.cell(row=C.ROW_HEADER, column=col, value=title)
        cell.font = FONT_TINY

    for row in range(C.ROW_FIRST, C.ROW_LAST + 1):
        _row(ws, row)

    for col in range(1, CC.last + 1):
        ws.column_dimensions[L(col)].width = 11
    ws.freeze_panes = ws.cell(row=C.ROW_FIRST, column=1)
    return ws


def _row(ws, row):
    def put(col, formula):
        ws.cell(row=row, column=col, value=formula)

    for k in range(1, C.MAX_PREDS + 1):
        p = CC.pred[k - 1]
        put(p["raw"], f.pred_raw(k, row))
        put(p["id"], f.pred_id(k, row))
        put(p["type"], f.pred_type(k, row))
        put(p["lag"], f.pred_lag(k, row))
    for k, col in enumerate(CC.pred_es, start=1):
        put(col, f.pred_early_start(k, row))

    put(CC.early_start, f.early_start(row))
    put(CC.parent_row, f.parent_row(row))
    put(CC.last_desc, f.last_desc(row))
    put(CC.is_summary, f.is_summary(row))
    put(CC.leaf_dur, f.leaf_dur(row))
    put(CC.leaf_pct, f.leaf_pct(row))
    put(CC.leaf_start, f.leaf_start(row))
    put(CC.leaf_finish, f.leaf_finish(row))
    put(CC.leaf_work, f.leaf_work(row))
    put(CC.progress_end, f.progress_end(row))
    put(CC.daily_hours, f.daily_hours(row))
