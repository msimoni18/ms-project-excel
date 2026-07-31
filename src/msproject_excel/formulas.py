"""Formula builders for the generated workbook.

Everything here returns an Excel formula string beginning with "=", and every
formula is routed through `F()` so `lint.py` can audit the complete set before
the workbook is saved. No formula is written to a cell any other way.

Design notes that matter when reading this file:

* **No LET/LAMBDA** (Excel 365 only), so intermediate results live in helper
  columns on the hidden `_Calc` sheet -- see `CalcCols` for the layout.
* **No MINIFS/MAXIFS** (Excel 2019+), so a conditional min/max is written as
  `AGGREGATE(15|14, 6, range/(condition), 1)`. Dividing by a 0/1 condition turns
  non-matching rows into #DIV/0!, and option 6 tells AGGREGATE to ignore errors.
  This needs no Ctrl+Shift+Enter, unlike the MIN(IF(...)) idiom.
* **Summary rollups read descendant leaves directly**, using a per-row
  "last descendant row" marker. A summary's start is the min start over the
  leaves beneath it, which is the same answer as recursing level by level but
  needs no recursion -- so there is no depth limit and, critically, no formula
  ever reads the column it lives in (which is what Excel reports as a circular
  reference).
* **Numeric `_Calc` columns emit 0, never ""**, because SUMPRODUCT raises
  #VALUE! on text. Zeros are safe: every consumer filters rows by the
  descendant/leaf condition, so a placeholder 0 is never in scope.
"""

from openpyxl.utils import get_column_letter as L

from . import config as C
from . import lint

PLAN = f"'{C.SH_PLAN}'"
CALC = f"'{C.SH_CALC}'"
RES = f"'{C.SH_RESOURCES}'"


def F(formula, where=""):
    """Record a formula for the compatibility audit and return it with '='.

    Applies the `_xlfn.` prefix that the file format demands for post-2007
    functions (see lint.FUTURE). Doing it here rather than at each call site
    means a formula cannot be written without it -- getting this wrong makes
    Excel declare the whole workbook corrupt.
    """
    formula = lint.apply_future_prefixes(formula)
    lint.record(formula, where)
    return "=" + formula


# ---------------------------------------------------------------------------
# _Calc sheet column layout
# ---------------------------------------------------------------------------

class CalcCols:
    """Column indices for the hidden helper sheet, assigned in one place.

    Per-predecessor blocks come first (4 columns each), then the shared
    scheduling helpers.
    """

    def __init__(self):
        i = 1
        self.pred = []
        for _ in range(C.MAX_PREDS):
            self.pred.append({"raw": i, "id": i + 1, "type": i + 2, "lag": i + 3})
            i += 4
        self.pred_es = []
        for _ in range(C.MAX_PREDS):
            self.pred_es.append(i)
            i += 1
        for name in ("early_start", "parent_row", "last_desc", "is_summary",
                     "leaf_dur", "leaf_pct", "leaf_start", "leaf_finish",
                     "leaf_work", "progress_end", "daily_hours"):
            setattr(self, name, i)
            i += 1
        self.last = i - 1

    def letter(self, col):
        return L(col)

    def cell(self, col, row, absolute_col=True):
        """A cell on _Calc, addressed from another sheet."""
        dollar = "$" if absolute_col else ""
        return f"{CALC}!{dollar}{L(col)}{row}"

    def rng(self, col):
        """The full task-row range of one _Calc column, addressed cross-sheet."""
        c = L(col)
        return f"{CALC}!${c}${C.ROW_FIRST}:${c}${C.ROW_LAST}"

    def local(self, col, row):
        """A cell on _Calc, addressed from _Calc itself."""
        return f"${L(col)}{row}"


CC = CalcCols()


# ---------------------------------------------------------------------------
# Small reference helpers
# ---------------------------------------------------------------------------

def plan_cell(col, row):
    """A Plan cell addressed from another sheet."""
    return f"{PLAN}!${L(col)}{row}"


def plan_rng(col):
    c = L(col)
    return f"{PLAN}!${c}${C.ROW_FIRST}:${c}${C.ROW_LAST}"


def local_cell(col, row):
    return f"${L(col)}{row}"


def local_rng(col, first=None, last=None):
    c = L(col)
    return f"${c}${first or C.ROW_FIRST}:${c}${last or C.ROW_LAST}"


def offset_by_id(col, id_expr, sheet=None):
    """A single cell in a task column, picked by task ID.

    INDEX over the whole column would be the obvious way to write this, but
    Excel tracks dependencies at *range* level: a formula that feeds column K
    while referencing K6:K205 is reported as a circular reference even though
    the row it actually reads is a different one. OFFSET resolves to one cell at
    calculation time, so the dependency is on that cell alone.

    Anchored on the header row (row 5), which sits outside the task range, so
    task ID n -- which is row n + ROW_FIRST - 1 -- is simply offset n.
    """
    prefix = f"{sheet}!" if sheet else ""
    anchor = f"{prefix}${L(col)}${C.ROW_FIRST - 1}"
    return f"OFFSET({anchor},{id_expr},0)"


def _lvl(row, sheet_prefix=""):
    """Outline level of a row, defaulting a blank level to 1."""
    ref = f"{sheet_prefix}${L(C.COL_LEVEL)}{row}"
    return f'IF({ref}="",1,{ref})'


# ---------------------------------------------------------------------------
# _Calc: predecessor parsing
# ---------------------------------------------------------------------------

def pred_raw(k, row):
    """Token k of the comma-separated predecessor string.

    Splits without TEXTSPLIT by padding each comma out to PAD spaces and slicing
    a fixed-width window -- the standard pre-365 technique.
    """
    src = plan_cell(C.COL_PRED, row)
    start = (k - 1) * C.PAD + 1
    return F(
        f'IF({src}="","",'
        f'TRIM(MID(SUBSTITUTE({src},",",REPT(" ",{C.PAD})),{start},{C.PAD})))',
        f"_Calc pred{k}.raw r{row}",
    )


def pred_id(k, row):
    """Leading digits of the token -- the predecessor's task ID.

    LOOKUP against a huge value over the array of progressively longer left
    substrings returns the last one that is still numeric.
    """
    raw = CC.local(CC.pred[k - 1]["raw"], row)
    return F(
        f'IF({raw}="",0,'
        f'IFERROR(LOOKUP({C.BIG},--LEFT({raw},ROW(INDIRECT("1:"&LEN({raw}))))),0))',
        f"_Calc pred{k}.id r{row}",
    )


def pred_type(k, row):
    """Link type: SS, FF, SF, or FS (the default when unspecified)."""
    raw = CC.local(CC.pred[k - 1]["raw"], row)
    return F(
        f'IF({raw}="","",'
        f'IF(ISNUMBER(SEARCH("SS",{raw})),"SS",'
        f'IF(ISNUMBER(SEARCH("FF",{raw})),"FF",'
        f'IF(ISNUMBER(SEARCH("SF",{raw})),"SF","FS"))))',
        f"_Calc pred{k}.type r{row}",
    )


def pred_lag(k, row):
    """Signed lag in working days: the +n / -n suffix, 0 when absent.

    Slicing from the sign character keeps it, so VALUE("-2") gives -2.
    """
    raw = CC.local(CC.pred[k - 1]["raw"], row)
    pos = f'MIN(IFERROR(FIND("+",{raw}),999),IFERROR(FIND("-",{raw}),999))'
    body = f'MID({raw},{pos},20)'
    return F(
        f'IF({raw}="",0,'
        f'IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE({body},"d",""),"D","")),0))',
        f"_Calc pred{k}.lag r{row}",
    )


def pred_early_start(k, row):
    """The earliest start this one link allows.

    FS: the working day after the predecessor finishes (plus lag).
    SS: the predecessor's start, shifted by lag.
    FF/SF: pin the *finish* against the predecessor, then back off this task's
           own duration to get an implied start.
    Task IDs equal row positions, so the predecessor's row needs no MATCH -- see
    `offset_by_id` for why this is OFFSET rather than INDEX. A bad ID or an
    empty predecessor row falls through IFERROR to 0 ("no constraint").
    """
    p = CC.pred[k - 1]
    tid = CC.local(p["id"], row)
    typ = CC.local(p["type"], row)
    lag = CC.local(p["lag"], row)
    pred_start = offset_by_id(C.COL_START, tid, sheet=PLAN)
    pred_finish = offset_by_id(C.COL_FINISH, tid, sheet=PLAN)
    back_off = f'-MAX(0,N({plan_cell(C.COL_DURATION, row)})-1)'
    wd = "WeekendCode,Holidays"

    fs = f'WORKDAY.INTL({pred_finish},1+{lag},{wd})'
    ss = f'WORKDAY.INTL({pred_start},{lag},{wd})'
    ff = f'WORKDAY.INTL(WORKDAY.INTL({pred_finish},{lag},{wd}),{back_off},{wd})'
    sf = f'WORKDAY.INTL(WORKDAY.INTL({pred_start},{lag},{wd}),{back_off},{wd})'

    return F(
        f'IF(OR({tid}<1,{tid}>{C.MAX_TASKS}),0,IFERROR('
        f'IF({typ}="SS",{ss},'
        f'IF({typ}="FF",{ff},'
        f'IF({typ}="SF",{sf},{fs}))),0))',
        f"_Calc pred{k}.es r{row}",
    )


def early_start(row):
    """The binding constraint across all of a task's predecessor links."""
    parts = ",".join(CC.local(c, row) for c in CC.pred_es)
    return F(f'MAX({parts})', f"_Calc early_start r{row}")


# ---------------------------------------------------------------------------
# _Calc: outline structure
# ---------------------------------------------------------------------------

def parent_row(row):
    """Row number of the nearest task above sitting one outline level up.

    LOOKUP(2, 1/(condition), rows) is the pre-365 "last matching row" idiom:
    non-matches become #DIV/0! and LOOKUP walks back to the last real 1.
    """
    if row == C.ROW_FIRST:
        return F("0", f"_Calc parent_row r{row}")
    name = plan_cell(C.COL_NAME, row)
    lvl = _lvl(row, f"{PLAN}!")
    lvl_above = f"{PLAN}!${L(C.COL_LEVEL)}${C.ROW_FIRST}:${L(C.COL_LEVEL)}{row - 1}"
    name_above = f"{PLAN}!${L(C.COL_NAME)}${C.ROW_FIRST}:${L(C.COL_NAME)}{row - 1}"
    return F(
        f'IF(OR({name}="",{lvl}<=1),0,'
        f'IFERROR(LOOKUP(2,1/(({lvl_above}={lvl}-1)*({name_above}<>"")),'
        f'ROW({lvl_above})),0))',
        f"_Calc parent_row r{row}",
    )


def last_desc(row):
    """Last row of this task's subtree; the row itself when it has no children.

    Finds the first row below that is back at or above this task's own level.
    INDEX(array, 0) hands MATCH a real array without needing Ctrl+Shift+Enter.
    """
    name = plan_cell(C.COL_NAME, row)
    if row >= C.ROW_LAST:
        return F(f'{row}', f"_Calc last_desc r{row}")
    lvl = _lvl(row, f"{PLAN}!")
    nm = f"{PLAN}!${L(C.COL_NAME)}{row + 1}:${L(C.COL_NAME)}${C.ROW_LAST}"
    lv = f"{PLAN}!${L(C.COL_LEVEL)}{row + 1}:${L(C.COL_LEVEL)}${C.ROW_LAST}"
    return F(
        f'IF({name}="",{row},'
        f'IFERROR(MATCH(1,INDEX(({nm}<>"")*({lv}<={lvl}),0),0)+{row}-1,{C.ROW_LAST}))',
        f"_Calc last_desc r{row}",
    )


def is_summary(row):
    """A task is a summary exactly when its subtree extends past its own row."""
    name = plan_cell(C.COL_NAME, row)
    ld = CC.local(CC.last_desc, row)
    return F(f'IF({name}="",FALSE,{ld}>{row})', f"_Calc is_summary r{row}")


# ---------------------------------------------------------------------------
# _Calc: leaf scheduling
# ---------------------------------------------------------------------------

def leaf_dur(row):
    return F(f'N({plan_cell(C.COL_DURATION, row)})', f"_Calc leaf_dur r{row}")


def leaf_pct(row):
    return F(f'N({plan_cell(C.COL_PCT_IN, row)})', f"_Calc leaf_pct r{row}")


def leaf_start(row):
    """A leaf starts at the latest of its links, its SNET constraint, and the
    project start -- then rolls forward to the next working day.

    WORKDAY.INTL(d-1, 1) is the idiom for "snap to a working day": it returns d
    unchanged if d is already one, and the next working day otherwise.
    """
    name = plan_cell(C.COL_NAME, row)
    summ = CC.local(CC.is_summary, row)
    es = CC.local(CC.early_start, row)
    snet = f'N({plan_cell(C.COL_SNET, row)})'
    return F(
        f'IF(OR({name}="",{summ}),0,'
        f'WORKDAY.INTL(MAX({es},{snet},ProjStart)-1,1,WeekendCode,Holidays))',
        f"_Calc leaf_start r{row}",
    )


def leaf_finish(row):
    """Finish = start plus duration in working days. Duration 0 = milestone."""
    ls = CC.local(CC.leaf_start, row)
    dur = CC.local(CC.leaf_dur, row)
    return F(
        f'IF({ls}=0,0,IF({dur}<=0,{ls},'
        f'WORKDAY.INTL({ls},{dur}-1,WeekendCode,Holidays)))',
        f"_Calc leaf_finish r{row}",
    )


def leaf_work(row):
    """Work hours implied by duration, the working day length, and units."""
    ls = CC.local(CC.leaf_start, row)
    dur = CC.local(CC.leaf_dur, row)
    units = plan_cell(C.COL_UNITS, row)
    return F(
        f'IF({ls}=0,0,{dur}*HoursPerDay*IF({units}="",1,{units}))',
        f"_Calc leaf_work r{row}",
    )


def daily_hours(row):
    """Work spread evenly across the task's working days."""
    w = CC.local(CC.leaf_work, row)
    ls = CC.local(CC.leaf_start, row)
    lf = CC.local(CC.leaf_finish, row)
    return F(
        f'IF({w}=0,0,{w}/MAX(1,NETWORKDAYS.INTL({ls},{lf},WeekendCode,Holidays)))',
        f"_Calc daily_hours r{row}",
    )


def progress_end(row):
    """Last day covered by the completed portion of the bar.

    Reads the *rolled-up* start/span/percent, so summary bars show progress too.
    At 0% this lands before the start, so no progress cell paints.
    """
    name = plan_cell(C.COL_NAME, row)
    start = plan_cell(C.COL_START, row)
    span = f'N({plan_cell(C.COL_SPAN, row)})'
    done = f'N({plan_cell(C.COL_DONE, row)})'
    return F(
        f'IF({name}="",0,IFERROR('
        f'WORKDAY.INTL({start},ROUND({done}*{span},0)-1,WeekendCode,Holidays),0))',
        f"_Calc progress_end r{row}",
    )


# ---------------------------------------------------------------------------
# Rollup condition: "leaf rows strictly beneath this summary"
# ---------------------------------------------------------------------------

def subtree_window(row, col, sheet=None):
    """A range covering exactly this task's descendant rows in one column.

    Rollups must not be written against the full task range. Excel builds its
    dependency graph from *every* reference in a formula -- including branches
    of an IF that will not be taken -- and at range granularity. A summary's
    start reading all 200 leaf starts would therefore depend on the start of
    every task, while each linked task's start depends (through its
    predecessor) on that summary. Excel sees a cycle and reports a circular
    reference, even though no individual value is genuinely self-referential.

    An OFFSET window resolves at calculation time to just rows
    `row+1 .. last_descendant`, so a summary depends only on the tasks actually
    beneath it. A task that really does depend on its own parent still trips
    Excel's detector -- which is correct, because that is a genuine cycle.

    The window is anchored on the header row and stepped down, rather than
    written directly as `$V$<row+1>`: an OFFSET anchor *is* a static reference,
    so anchoring inside the task rows would make every task depend on the row
    below it -- and "this task follows the one above" is the most common link
    there is. The header row sits outside the data, so it is inert.
    """
    ld = CC.cell(CC.last_desc, row)
    height = f'MAX(1,{ld}-{row})'
    prefix = f"{sheet}!" if sheet else ""
    anchor = f"{prefix}${L(col)}${C.ROW_FIRST - 1}"
    step = row - C.ROW_FIRST + 2
    return f'OFFSET({anchor},{step},0,{height},1)'


def leaf_mask(row):
    """0/1 over the subtree window, selecting real leaf rows.

    Summaries are dropped so additive rollups cannot double-count; for min/max
    rollups it makes no difference to the answer.
    """
    summ = subtree_window(row, CC.is_summary, sheet=CALC)
    name = subtree_window(row, C.COL_NAME, sheet=PLAN)
    return f'({summ}=FALSE)*({name}<>"")'


# ---------------------------------------------------------------------------
# Plan sheet: task table
# ---------------------------------------------------------------------------

def task_id(row):
    name = local_cell(C.COL_NAME, row)
    return F(f'IF({name}="","",{row - C.ROW_FIRST + 1})', f"Plan id r{row}")


def wbs(row):
    """Outline code: 1, 1.1, 1.1.2 ... built from the parent's code plus the
    task's position among its siblings."""
    name = local_cell(C.COL_NAME, row)
    lvl = _lvl(row)
    parent = CC.cell(CC.parent_row, row)
    lvl_to_here = local_rng(C.COL_LEVEL, last=row)
    name_to_here = local_rng(C.COL_NAME, last=row)

    top_index = f'SUMPRODUCT(({lvl_to_here}=1)*({name_to_here}<>""))'
    sibling_index = (f'SUMPRODUCT((ROW({name_to_here})>{parent})'
                     f'*({lvl_to_here}={lvl})*({name_to_here}<>""))')
    # OFFSET, not INDEX: this formula lives in the WBS column, so referencing
    # the whole WBS range would read as a circular reference. See offset_by_id.
    parent_code = offset_by_id(C.COL_WBS, f'{parent}-{C.ROW_FIRST - 1}')

    return F(
        f'IF({name}="","",'
        f'IF({lvl}=1,{top_index}&"",'
        f'IF({parent}=0,"?",{parent_code}&"."&{sibling_index})))',
        f"Plan wbs r{row}",
    )


def start(row):
    """Summary: earliest start among its leaves. Leaf: its own computed start.

    AGGREGATE(15, 6, ...) is SMALL-ignoring-errors: dividing by the 0/1 mask
    turns non-leaf rows into #DIV/0! which option 6 skips. This is the Excel
    2016 stand-in for MINIFS, and unlike MIN(IF(...)) it needs no
    Ctrl+Shift+Enter.
    """
    name = local_cell(C.COL_NAME, row)
    summ = CC.cell(CC.is_summary, row)
    window = subtree_window(row, CC.leaf_start, sheet=CALC)
    roll = f'IFERROR(AGGREGATE(15,6,{window}/({leaf_mask(row)}),1),"")'
    return F(
        f'IF({name}="","",IF({summ},{roll},{CC.cell(CC.leaf_start, row)}))',
        f"Plan start r{row}",
    )


def finish(row):
    """Summary: latest finish among its leaves. Leaf: its own computed finish."""
    name = local_cell(C.COL_NAME, row)
    summ = CC.cell(CC.is_summary, row)
    window = subtree_window(row, CC.leaf_finish, sheet=CALC)
    roll = f'IFERROR(AGGREGATE(14,6,{window}/({leaf_mask(row)}),1),"")'
    return F(
        f'IF({name}="","",IF({summ},{roll},{CC.cell(CC.leaf_finish, row)}))',
        f"Plan finish r{row}",
    )


def span(row):
    """Working days actually covered, so summaries show a real duration."""
    name = local_cell(C.COL_NAME, row)
    st = local_cell(C.COL_START, row)
    fi = local_cell(C.COL_FINISH, row)
    summ = CC.cell(CC.is_summary, row)
    dur = CC.cell(CC.leaf_dur, row)
    return F(
        f'IF({name}="","",IF({st}="","",'
        f'IF(AND(NOT({summ}),{dur}<=0),0,'
        f'NETWORKDAYS.INTL({st},{fi},WeekendCode,Holidays))))',
        f"Plan span r{row}",
    )


def done(row):
    """Summary: duration-weighted average over its leaves. Leaf: what you typed.

    Weighting by duration means a two-day task finishing does not move the
    parent as much as a two-week one, which is how MS Project rolls progress up.
    """
    name = local_cell(C.COL_NAME, row)
    summ = CC.cell(CC.is_summary, row)
    mask = leaf_mask(row)
    durs = subtree_window(row, CC.leaf_dur, sheet=CALC)
    pcts = subtree_window(row, CC.leaf_pct, sheet=CALC)
    weighted = (f'SUMPRODUCT({durs}*{pcts}*({mask}))'
                f'/SUMPRODUCT({durs}*({mask}))')
    return F(
        f'IF({name}="","",IF({summ},IFERROR({weighted},0),'
        f'{CC.cell(CC.leaf_pct, row)}))',
        f"Plan done r{row}",
    )


def work(row):
    """Work hours; additive, so a summary is the plain sum of its leaves."""
    name = local_cell(C.COL_NAME, row)
    summ = CC.cell(CC.is_summary, row)
    window = subtree_window(row, CC.leaf_work, sheet=CALC)
    roll = f'SUMPRODUCT({window}*({leaf_mask(row)}))'
    return F(
        f'IF({name}="","",IF({summ},{roll},{CC.cell(CC.leaf_work, row)}))',
        f"Plan work r{row}",
    )


def status(row):
    name = local_cell(C.COL_NAME, row)
    st = local_cell(C.COL_START, row)
    fi = local_cell(C.COL_FINISH, row)
    dn = local_cell(C.COL_DONE, row)
    return F(
        f'IF({name}="","",'
        f'IF(N({dn})>=1,"Complete",'
        f'IF(AND({fi}<>"",{fi}<TODAY()),"Late",'
        f'IF(AND({st}<>"",{st}<=TODAY()),"In progress","Not started"))))',
        f"Plan status r{row}",
    )


# ---------------------------------------------------------------------------
# Plan sheet: Gantt timeline headers
# ---------------------------------------------------------------------------

def bucket_start_first():
    """First timeline bucket, snapped to the start of a week or month.

    WEEKDAY(d, 3) is 0 on Monday, so subtracting it lands on that week's Monday.
    """
    return F(
        'IF(ScaleMode="Week",TimelineStart-WEEKDAY(TimelineStart,3),'
        'IF(ScaleMode="Month",DATE(YEAR(TimelineStart),MONTH(TimelineStart),1),'
        'TimelineStart))',
        "Plan bucket start (first)",
    )


def bucket_start_next(prev):
    return F(
        f'IF(ScaleMode="Day",{prev}+1,'
        f'IF(ScaleMode="Week",{prev}+7,EDATE({prev},1)))',
        "Plan bucket start",
    )


def bucket_end(start_ref):
    """Last date inside the bucket. Month buckets use EDATE so 28/30/31-day
    months all come out right, which is what lets one set of chart rules serve
    every scale."""
    return F(
        f'IF(ScaleMode="Day",{start_ref},'
        f'IF(ScaleMode="Week",{start_ref}+6,EDATE({start_ref},1)-1))',
        "Plan bucket end",
    )


def bucket_band(this_ref, prev_ref):
    """Month/year label, printed only when it changes from the bucket before."""
    label = f'TEXT({this_ref},"mmm yyyy")'
    if prev_ref is None:
        return F(f'IF({this_ref}="","",{label})', "Plan band")
    return F(
        f'IF({this_ref}="","",'
        f'IF({label}=TEXT({prev_ref},"mmm yyyy"),"",{label}))',
        "Plan band",
    )


def bucket_header(start_ref):
    """Short in-column label: day number, week-start date, or month initial."""
    return F(
        f'IF({start_ref}="","",'
        f'IF(ScaleMode="Day",TEXT({start_ref},"d"),'
        f'IF(ScaleMode="Week",TEXT({start_ref},"d mmm"),TEXT({start_ref},"mmm"))))',
        "Plan bucket header",
    )


# ---------------------------------------------------------------------------
# Plan sheet: Gantt conditional formatting rules
# ---------------------------------------------------------------------------

def _bar_overlap(row, col):
    """True when the task's date range intersects this bucket."""
    st = local_cell(C.COL_START, row)
    fi = local_cell(C.COL_FINISH, row)
    bs = f'{L(col)}${C.ROW_BUCKET_START}'
    be = f'{L(col)}${C.ROW_BUCKET_END}'
    return f'{st}<>"",{st}<={be},{fi}>={bs}'


def cf_today(row, col):
    bs = f'{L(col)}${C.ROW_BUCKET_START}'
    be = f'{L(col)}${C.ROW_BUCKET_END}'
    return F(f'AND({bs}<>"",TODAY()>={bs},TODAY()<={be})', "CF today")


def cf_milestone(row, col):
    name = local_cell(C.COL_NAME, row)
    fi = local_cell(C.COL_FINISH, row)
    bs = f'{L(col)}${C.ROW_BUCKET_START}'
    be = f'{L(col)}${C.ROW_BUCKET_END}'
    summ = CC.cell(CC.is_summary, row)
    dur = CC.cell(CC.leaf_dur, row)
    return F(
        f'AND({name}<>"",NOT({summ}),{dur}<=0,{fi}>={bs},{fi}<={be})',
        "CF milestone",
    )


def cf_progress(row, col):
    name = local_cell(C.COL_NAME, row)
    bs = f'{L(col)}${C.ROW_BUCKET_START}'
    pe = CC.cell(CC.progress_end, row)
    return F(
        f'AND({name}<>"",{_bar_overlap(row, col)},{bs}<={pe})',
        "CF progress",
    )


def cf_summary_bar(row, col):
    name = local_cell(C.COL_NAME, row)
    summ = CC.cell(CC.is_summary, row)
    return F(f'AND({name}<>"",{summ},{_bar_overlap(row, col)})', "CF summary bar")


def cf_task_bar(row, col):
    name = local_cell(C.COL_NAME, row)
    return F(f'AND({name}<>"",{_bar_overlap(row, col)})', "CF task bar")


def cf_nonworking(col):
    """Weekend/holiday shading, only meaningful at day scale."""
    bs = f'{L(col)}${C.ROW_BUCKET_START}'
    return F(
        f'AND(ScaleMode="Day",{bs}<>"",'
        f'OR(WEEKDAY({bs},2)>5,COUNTIF(Holidays,{bs})>0))',
        "CF non-working",
    )


def cf_summary_row(row):
    """Tints the whole table row for summary tasks."""
    name = local_cell(C.COL_NAME, row)
    summ = CC.cell(CC.is_summary, row)
    return F(f'AND({name}<>"",{summ})', "CF summary row")


def cf_locked_input(row):
    """Greys the leaf-only input cells on summary rows -- 'don't type here'."""
    name = local_cell(C.COL_NAME, row)
    summ = CC.cell(CC.is_summary, row)
    return F(f'AND({name}<>"",{summ})', "CF locked input")


def cf_status_equals(row, text):
    return F(f'{local_cell(C.COL_STATUS, row)}="{text}"', f"CF status {text}")


# ---------------------------------------------------------------------------
# Resources sheet
# ---------------------------------------------------------------------------

def res_week_first():
    return F("TimelineStart-WEEKDAY(TimelineStart,3)", "Res week 1")


def res_week_next(prev):
    return F(f'{prev}+7', "Res week n")


def res_task_count(row):
    name = local_cell(C.RES_COL_NAME, row)
    return F(
        f'IF({name}="","",COUNTIF({plan_rng(C.COL_RESOURCE)},{name}))',
        f"Res tasks r{row}",
    )


def res_work(row):
    name = local_cell(C.RES_COL_NAME, row)
    return F(
        f'IF({name}="","",'
        f'SUMPRODUCT(({plan_rng(C.COL_RESOURCE)}={name})*{CC.rng(CC.leaf_work)}))',
        f"Res work r{row}",
    )


def res_cost(row):
    name = local_cell(C.RES_COL_NAME, row)
    hours = local_cell(C.RES_COL_WORK, row)
    rate = local_cell(C.RES_COL_RATE, row)
    return F(f'IF({name}="","",N({hours})*N({rate}))', f"Res cost r{row}")


def _clamp_low(value_rng, bound):
    """Elementwise MAX(value, bound). MIN/MAX collapse an array to one number
    inside SUMPRODUCT, so the comparison has to be written arithmetically."""
    return f'(({value_rng}>{bound})*{value_rng}+({value_rng}<={bound})*{bound})'


def _clamp_high(value_rng, bound):
    """Elementwise MIN(value, bound)."""
    return f'(({value_rng}<{bound})*{value_rng}+({value_rng}>={bound})*{bound})'


def res_load(row, col):
    """Hours this resource owes in this week.

    Weeks are Monday-aligned, so the five working days are days 0-4 of the
    bucket. Clamping the task's span into [Mon, Fri] therefore counts working
    days exactly with plain arithmetic -- no NETWORKDAYS needed, which matters
    because NETWORKDAYS cannot be applied elementwise inside SUMPRODUCT.
    """
    name = local_cell(C.RES_COL_NAME, row)
    week = f'{L(col)}${C.RES_ROW_HEADER}'
    starts = CC.rng(CC.leaf_start)
    finishes = CC.rng(CC.leaf_finish)
    lo = _clamp_low(starts, week)
    hi = _clamp_high(finishes, f'({week}+4)')
    overlap = f'({hi}-{lo}+1)*({hi}>={lo})'
    return F(
        f'IF({name}="","",IF({week}="","",'
        f'SUMPRODUCT(({plan_rng(C.COL_RESOURCE)}={name})'
        f'*{CC.rng(CC.daily_hours)}*{overlap})))',
        f"Res load r{row}",
    )


def cf_overallocated(row, col):
    """More hours booked than the resource has in a five-day week."""
    name = local_cell(C.RES_COL_NAME, row)
    cap = local_cell(C.RES_COL_CAPACITY, row)
    cell = f'{L(col)}{row}'
    return F(
        f'AND({name}<>"",N({cap})>0,N({cell})>N({cap})*5)',
        "CF over-allocated",
    )


def cf_allocated(row, col):
    name = local_cell(C.RES_COL_NAME, row)
    cell = f'{L(col)}{row}'
    return F(f'AND({name}<>"",N({cell})>0)', "CF allocated")


# ---------------------------------------------------------------------------
# Setup sheet
# ---------------------------------------------------------------------------

def plan_title():
    return F('IF(ProjectTitle="","Project Plan",ProjectTitle)', "Plan title")


def setup_summary(kind):
    """Small headline figures on the Setup sheet."""
    names = plan_rng(C.COL_NAME)
    summ = CC.rng(CC.is_summary)
    if kind == "tasks":
        return F(f'SUMPRODUCT(({names}<>"")*({summ}=FALSE))', "Setup task count")
    if kind == "start":
        return F(
            f'IFERROR(AGGREGATE(15,6,{CC.rng(CC.leaf_start)}'
            f'/(({names}<>"")*({summ}=FALSE)),1),"")',
            "Setup project start",
        )
    if kind == "finish":
        return F(
            f'IFERROR(AGGREGATE(14,6,{CC.rng(CC.leaf_finish)}'
            f'/(({names}<>"")*({summ}=FALSE)),1),"")',
            "Setup project finish",
        )
    if kind == "done":
        weighted = (f'SUMPRODUCT({CC.rng(CC.leaf_dur)}*{CC.rng(CC.leaf_pct)})'
                    f'/SUMPRODUCT({CC.rng(CC.leaf_dur)})')
        return F(f'IFERROR({weighted},0)', "Setup percent done")
    if kind == "work":
        return F(f'SUMPRODUCT({CC.rng(CC.leaf_work)})', "Setup total work")
    raise ValueError(kind)
