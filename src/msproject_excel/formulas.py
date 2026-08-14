"""Formula builders for the generated workbook.

Everything here returns an Excel formula string beginning with "=", and every
formula is routed through `F()` so `lint.py` can audit the complete set before
the workbook is saved. No formula is written to a cell any other way.

Design notes that matter when reading this file:

* **Dates are typed, not derived.** A leaf task carries a start date plus either
  an end date or a duration in working days; `leaf_dur` decides which of the two
  is in force. Nothing reads another task's dates, so the only cross-row
  arithmetic left is the summary rollup.
* **No LET/LAMBDA** (Excel 365 only), so intermediate results live in the hidden
  helper columns EF:EM on the Plan sheet -- see `config.HELP_COLS`.
* **No MINIFS/MAXIFS** (Excel 2019+), so a conditional min/max is written as
  `AGGREGATE(15|14, 6, range/(condition), 1)`. Dividing by a 0/1 condition turns
  non-matching rows into #DIV/0!, and option 6 tells AGGREGATE to ignore errors.
  This needs no Ctrl+Shift+Enter, unlike the MIN(IF(...)) idiom.
* **Summary rollups read descendant leaves directly**, using a per-row
  "descendant count". A project's start is the min start over the leaves beneath
  it, which is the same answer as recursing level by level but needs no
  recursion -- so there is no depth limit and, critically, no formula ever reads
  the column it lives in (which is what Excel reports as a circular reference).
* **Numeric helper columns emit 0, never ""**, because SUMPRODUCT raises
  #VALUE! on text. Zeros are safe: every consumer filters rows by the
  descendant/leaf condition, so a placeholder 0 is never in scope.
* **Every formula is row-position-independent.** Nothing here bakes its own row
  number into the string: a row's position is always read back with `ROW()`, and
  the ranges that grow with the row use a relative endpoint so Excel shifts them
  itself. That is what lets a user insert a row and copy a blank one into it --
  the copied formula is correct at its new position. `tests/test_workbook.py`
  proves the property directly by shifting row N's formula and comparing it to
  the generated formula for row N+1, so it cannot regress silently.
"""

from openpyxl.utils import get_column_letter as L

from . import config as C
from . import lint

PLAN = f"'{C.SH_PLAN}'"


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
# Small reference helpers
# ---------------------------------------------------------------------------
#
# Every task-row reference is written column-absolute / row-relative ($D7), so
# Excel shifts the row -- and only the row -- when the formula is filled or
# copied down. The three range helpers differ only in which endpoint is pinned,
# and that choice is load-bearing: a pinned endpoint will not follow a fill.

def plan_rng(col):
    """A whole task column including both sentinels, addressed cross-sheet.

    Used only by the Setup headline figures. Every array in one of those
    formulas must be a range of this exact shape, or a row insert grows some of
    them and not others and SUMPRODUCT returns #VALUE!.
    """
    c = L(col)
    return f"{PLAN}!${c}${C.ROW_SPAN_FIRST}:${c}${C.ROW_SPAN_LAST}"


def local_cell(col, row):
    return f"${L(col)}{row}"


def local_rng(col):
    """The whole task column, both endpoints pinned."""
    c = L(col)
    return f"${c}${C.ROW_SPAN_FIRST}:${c}${C.ROW_SPAN_LAST}"


def local_rows():
    """The row number of every cell in the task band, as an array."""
    return f'ROW({local_rng(C.COL_NAME)})'


def above():
    """Mask over the task band selecting the rows above this formula's own."""
    return f'({local_rows()}<ROW())'


def below():
    """Mask over the task band selecting the rows below this formula's own."""
    return f'({local_rows()}>ROW())'


def offset_by_row(col, row_expr):
    """A single cell in a task column, picked by absolute row number.

    INDEX over the whole column would be the obvious way to write this, but
    Excel tracks dependencies at *range* level: a formula that feeds column C
    while referencing the whole of column C is reported as a circular reference
    even though the row it actually reads is a different one. OFFSET resolves to
    one cell at calculation time, so the dependency is on that cell alone.

    Anchored on the header row, which sits outside the task rows and so is
    inert. The anchor row cancels out -- offsetting from row H by (target - H)
    lands on `target` for any H -- so the only real constraint is that the
    anchor stays above the data.
    """
    anchor = f"${L(col)}${C.ROW_HEADER}"
    return f"OFFSET({anchor},{row_expr}-{C.ROW_HEADER},0)"


def _lvl(row):
    """Outline level of a row, defaulting a blank level to 1."""
    ref = local_cell(C.COL_LEVEL, row)
    return f'IF({ref}="",1,{ref})'


# ---------------------------------------------------------------------------
# Helper columns: outline structure
# ---------------------------------------------------------------------------

def parent_row(row):
    """Row number of the nearest task above sitting one outline level up.

    LOOKUP(2, 1/(condition), rows) is the pre-365 "last matching row" idiom:
    non-matches become #DIV/0! and LOOKUP walks back to the last real 1.

    "Above me" is a `ROW() < ROW()` mask over the whole task band, not a range
    that stops at the row above. A stopping endpoint is fill-safe but *not*
    insert-safe: Excel widens a range only when the new row lands strictly
    inside it, so `$B$6:$B49` in the row that ends up just below an insert at
    row 50 stays `$B$6:$B49` and never sees the row that was just inserted --
    which is precisely the row the user is adding. A pinned range plus a
    positional mask has no endpoint to get stale.

    At the first task row the mask selects only the blank sentinel above, which
    matches nothing and falls through to 0 -- so this needs no special case for
    the top of the sheet either.
    """
    name = local_cell(C.COL_NAME, row)
    lvl = _lvl(row)
    lvls = local_rng(C.COL_LEVEL)
    names = local_rng(C.COL_NAME)
    return F(
        f'IF(OR({name}="",{lvl}<=1),0,'
        f'IFERROR(LOOKUP(2,1/(({lvls}={lvl}-1)*({names}<>"")*{above()}),'
        f'{local_rows()}),0))',
        f"Plan parent_row r{row}",
    )


def desc_count(row):
    """How many rows immediately below this one are its descendants.

    Finds the first row below that is back at or above this task's own level;
    everything between is the subtree. INDEX(array, 0) hands MATCH a real array
    without needing Ctrl+Shift+Enter.

    A *count* rather than the absolute row of the last descendant, which is what
    this used to be. The count is a relative quantity, so `is_summary` needs no
    `ROW()` and -- what matters more -- neither does the OFFSET height in
    `subtree_window`, which keeps that OFFSET call to a single level of nesting.
    That is all the circular-reference guard in the tests can parse, and it
    fails open rather than loudly.

    "Below me" is a mask rather than a range starting at the row beneath, for
    the mirror image of the reason given in `parent_row`: a range starting at
    `row + 1` is shifted wholesale by an insert on the row above it, so the
    parent immediately above an inserted task would skip straight over it.

    When nothing below is at or above this level -- the last project in the
    sheet, and every task inside it -- the subtree can only run to the last row
    that has a name at all. Falling back to the last *possible* row instead
    would make the final task look like a summary with 200 empty descendants,
    which is what `is_summary` keys off.
    """
    name = local_cell(C.COL_NAME, row)
    lvl = _lvl(row)
    nm = local_rng(C.COL_NAME)
    lv = local_rng(C.COL_LEVEL)
    named_below = f'({nm}<>"")*{below()}'
    # MATCH indexes from the top of the band, so the absolute row of the first
    # non-descendant is `match + ROW_SPAN_FIRST - 1`, and the last descendant is
    # the row before that.
    first_outside = f'MATCH(1,INDEX({named_below}*({lv}<={lvl}),0),0)'
    last_named = f'IFERROR(LOOKUP(2,1/({named_below}),{local_rows()})-ROW(),0)'
    return F(
        f'IF({name}="",0,'
        f'IFERROR({first_outside}+{C.ROW_SPAN_FIRST - 2}-ROW(),'
        f'{last_named}))',
        f"Plan desc_count r{row}",
    )


def is_summary(row):
    """A task is a summary exactly when something below it is a descendant.

    A level-1 row with tasks beneath it is what this workbook calls a project;
    structurally it is just a summary like any other.
    """
    name = local_cell(C.COL_NAME, row)
    dc = local_cell(C.COL_DESC_COUNT, row)
    return F(f'IF({name}="",FALSE,{dc}>0)', f"Plan is_summary r{row}")


# ---------------------------------------------------------------------------
# Helper columns: leaf dates
# ---------------------------------------------------------------------------

def leaf_dur(row):
    """Duration in working days, resolved from what was typed.

    An End date takes precedence over a typed duration, so filling End in later
    simply moves the finish. NETWORKDAYS counts both endpoints and skips
    non-working days, which is the same unit the Dur column is in -- and it
    reads the *typed* start rather than the snapped one, which makes no
    difference to the count and keeps this column independent of `leaf_start`.

    MAX(1, ...) keeps an End earlier than the Start from producing a negative
    span; `cf_bad_range` flags that case in the sheet instead.
    """
    name = local_cell(C.COL_NAME, row)
    summ = local_cell(C.COL_IS_SUMMARY, row)
    st = local_cell(C.COL_START_IN, row)
    en = local_cell(C.COL_END_IN, row)
    dur = local_cell(C.COL_DURATION, row)
    from_end = f'MAX(1,NETWORKDAYS.INTL({st},{en},WeekendCode,Holidays))'
    typed = f'IF({dur}="",1,N({dur}))'
    return F(
        f'IF(OR({name}="",{summ}),0,'
        f'IF(AND({st}<>"",{en}<>""),{from_end},{typed}))',
        f"Plan leaf_dur r{row}",
    )


def leaf_pct(row):
    return F(f'N({local_cell(C.COL_PCT_IN, row)})', f"Plan leaf_pct r{row}")


def leaf_start(row):
    """The typed start, rolled forward to the next working day.

    WORKDAY.INTL(d-1, 1) is the idiom for "snap to a working day": it returns d
    unchanged if d is already one, and the next working day otherwise. A leaf
    with no start date typed is unscheduled and emits 0, so no bar paints.
    """
    name = local_cell(C.COL_NAME, row)
    summ = local_cell(C.COL_IS_SUMMARY, row)
    st = local_cell(C.COL_START_IN, row)
    return F(
        f'IF(OR({name}="",{summ},{st}=""),0,'
        f'WORKDAY.INTL(N({st})-1,1,WeekendCode,Holidays))',
        f"Plan leaf_start r{row}",
    )


def leaf_finish(row):
    """Finish = start plus duration in working days. Duration 0 = milestone.

    When an End date drove the duration this lands on the last working day at or
    before that date, so an End falling on a weekend shows the bar ending on the
    Friday.
    """
    ls = local_cell(C.COL_LEAF_START, row)
    dur = local_cell(C.COL_LEAF_DUR, row)
    return F(
        f'IF({ls}=0,0,IF({dur}<=0,{ls},'
        f'WORKDAY.INTL({ls},{dur}-1,WeekendCode,Holidays)))',
        f"Plan leaf_finish r{row}",
    )


def progress_end(row):
    """Last day covered by the completed portion of the bar.

    Reads the *rolled-up* start/span/percent, so project bars show progress too.
    At 0% this lands before the start, so no progress cell paints.
    """
    name = local_cell(C.COL_NAME, row)
    start = local_cell(C.COL_START, row)
    span = f'N({local_cell(C.COL_SPAN, row)})'
    done = f'N({local_cell(C.COL_DONE, row)})'
    return F(
        f'IF({name}="",0,IFERROR('
        f'WORKDAY.INTL({start},ROUND({done}*{span},0)-1,WeekendCode,Holidays),0))',
        f"Plan progress_end r{row}",
    )


# ---------------------------------------------------------------------------
# Rollup condition: "leaf rows strictly beneath this summary"
# ---------------------------------------------------------------------------

def subtree_window(row, col):
    """A range covering exactly this task's descendant rows in one column.

    Rollups must not be written against the full task range. Excel builds its
    dependency graph from *every* reference in a formula -- including branches
    of an IF that will not be taken -- and at range granularity. A project's
    start reading all 200 leaf starts would therefore depend on the start of
    every task in the workbook, including tasks under other projects. An OFFSET
    window resolves at calculation time to just rows `row+1 .. row+descendants`,
    so a project depends only on the tasks actually beneath it.

    The window is anchored on the header row and stepped down, rather than
    written directly as `$V$<row+1>`: an OFFSET anchor *is* a static reference,
    so anchoring inside the task rows would make every task depend on the row
    below it. The header row sits outside the data, so it is inert.

    `ROW()` supplies the step, which is what makes the window follow the formula
    when it is copied to another row. The height stays a plain reference to the
    descendant count -- see `desc_count` for why keeping `ROW()` out of it
    matters.
    """
    height = f'MAX(1,{local_cell(C.COL_DESC_COUNT, row)})'
    anchor = f"${L(col)}${C.ROW_HEADER}"
    step = f'ROW()-{C.ROW_HEADER - 1}'
    return f'OFFSET({anchor},{step},0,{height},1)'


def leaf_mask(row):
    """0/1 over the subtree window, selecting real leaf rows.

    Summaries are dropped so additive rollups cannot double-count; for min/max
    rollups it makes no difference to the answer.
    """
    summ = subtree_window(row, C.COL_IS_SUMMARY)
    name = subtree_window(row, C.COL_NAME)
    return f'({summ}=FALSE)*({name}<>"")'


# ---------------------------------------------------------------------------
# Plan sheet: task table
# ---------------------------------------------------------------------------

def task_id(row):
    """Position in the sheet. Not a stable key -- inserting a row renumbers
    everything below it, which is why nothing else in the workbook reads it."""
    name = local_cell(C.COL_NAME, row)
    return F(f'IF({name}="","",ROW()-{C.ROW_FIRST - 1})', f"Plan id r{row}")


def wbs(row):
    """Outline code: 1, 1.1, 1.1.2 ... built from the parent's code plus the
    task's position among its siblings. A top-level code is the project number."""
    name = local_cell(C.COL_NAME, row)
    lvl = _lvl(row)
    parent = local_cell(C.COL_PARENT_ROW, row)
    lvls = local_rng(C.COL_LEVEL)
    names = local_rng(C.COL_NAME)
    # "At or above me" -- again a mask rather than a range ending at this row,
    # so that inserting a sibling directly above renumbers the ones below it.
    to_here = f'({local_rows()}<=ROW())'

    top_index = f'SUMPRODUCT(({lvls}=1)*({names}<>"")*{to_here})'
    sibling_index = (f'SUMPRODUCT(({local_rows()}>{parent})*{to_here}'
                     f'*({lvls}={lvl})*({names}<>""))')
    # OFFSET, not INDEX: this formula lives in the WBS column, so referencing
    # the whole WBS range would read as a circular reference. See offset_by_row.
    parent_code = offset_by_row(C.COL_WBS, parent)

    return F(
        f'IF({name}="","",'
        f'IF({lvl}=1,{top_index}&"",'
        f'IF({parent}=0,"?",{parent_code}&"."&{sibling_index})))',
        f"Plan wbs r{row}",
    )


def start(row):
    """Summary: earliest start among its leaves. Leaf: its own resolved start.

    AGGREGATE(15, 6, ...) is SMALL-ignoring-errors: dividing by the 0/1 mask
    turns non-leaf rows into #DIV/0! which option 6 skips. This is the Excel
    2016 stand-in for MINIFS, and unlike MIN(IF(...)) it needs no
    Ctrl+Shift+Enter. Unscheduled leaves emit 0, so they are filtered out here
    rather than dragging a project's start back to 1900.
    """
    name = local_cell(C.COL_NAME, row)
    summ = local_cell(C.COL_IS_SUMMARY, row)
    window = subtree_window(row, C.COL_LEAF_START)
    scheduled = f'({window}>0)'
    roll = f'IFERROR(AGGREGATE(15,6,{window}/(({leaf_mask(row)})*{scheduled}),1),"")'
    own = local_cell(C.COL_LEAF_START, row)
    return F(
        f'IF({name}="","",IF({summ},{roll},IF({own}=0,"",{own})))',
        f"Plan start r{row}",
    )


def finish(row):
    """Summary: latest finish among its leaves. Leaf: its own resolved finish."""
    name = local_cell(C.COL_NAME, row)
    summ = local_cell(C.COL_IS_SUMMARY, row)
    window = subtree_window(row, C.COL_LEAF_FINISH)
    roll = f'IFERROR(AGGREGATE(14,6,{window}/({leaf_mask(row)}),1),"")'
    own = local_cell(C.COL_LEAF_FINISH, row)
    return F(
        f'IF({name}="","",IF({summ},IF({roll}=0,"",{roll}),IF({own}=0,"",{own})))',
        f"Plan finish r{row}",
    )


def span(row):
    """Working days actually covered, so a project shows a real duration."""
    name = local_cell(C.COL_NAME, row)
    st = local_cell(C.COL_START, row)
    fi = local_cell(C.COL_FINISH, row)
    summ = local_cell(C.COL_IS_SUMMARY, row)
    dur = local_cell(C.COL_LEAF_DUR, row)
    return F(
        f'IF({name}="","",IF(OR({st}="",{fi}=""),"",'
        f'IF(AND(NOT({summ}),{dur}<=0),0,'
        f'NETWORKDAYS.INTL({st},{fi},WeekendCode,Holidays))))',
        f"Plan span r{row}",
    )


def done(row):
    """Summary: duration-weighted average over its leaves. Leaf: what you typed.

    Weighting by duration means a two-day task finishing does not move the
    project as much as a two-week one.
    """
    name = local_cell(C.COL_NAME, row)
    summ = local_cell(C.COL_IS_SUMMARY, row)
    mask = leaf_mask(row)
    durs = subtree_window(row, C.COL_LEAF_DUR)
    pcts = subtree_window(row, C.COL_LEAF_PCT)
    weighted = (f'SUMPRODUCT({durs}*{pcts}*({mask}))'
                f'/SUMPRODUCT({durs}*({mask}))')
    return F(
        f'IF({name}="","",IF({summ},IFERROR({weighted},0),'
        f'{local_cell(C.COL_LEAF_PCT, row)}))',
        f"Plan done r{row}",
    )


def status(row):
    """Not started / In progress / Late / Complete, or Unscheduled with no date.

    The ISBLANK arm catches a half-copied row. The helper columns are hidden, so
    a selection made by dragging across the visible table never includes them --
    fill that into an inserted row and you get a named task with no helper
    formulas behind it, which would otherwise read as a plausible
    "Unscheduled". `cf_needs_formulas` paints the same condition red.
    """
    name = local_cell(C.COL_NAME, row)
    st = local_cell(C.COL_START, row)
    fi = local_cell(C.COL_FINISH, row)
    dn = local_cell(C.COL_DONE, row)
    dc = local_cell(C.COL_DESC_COUNT, row)
    return F(
        f'IF({name}="","",'
        f'IF(ISBLANK({dc}),"Copy formulas",'
        f'IF({st}="","Unscheduled",'
        f'IF(N({dn})>=1,"Complete",'
        f'IF(AND({fi}<>"",{fi}<TODAY()),"Late",'
        f'IF({st}<=TODAY(),"In progress","Not started"))))))',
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
    summ = local_cell(C.COL_IS_SUMMARY, row)
    dur = local_cell(C.COL_LEAF_DUR, row)
    return F(
        f'AND({name}<>"",NOT({summ}),{dur}<=0,{fi}<>"",{fi}>={bs},{fi}<={be})',
        "CF milestone",
    )


def cf_progress(row, col):
    name = local_cell(C.COL_NAME, row)
    bs = f'{L(col)}${C.ROW_BUCKET_START}'
    pe = local_cell(C.COL_PROGRESS_END, row)
    return F(
        f'AND({name}<>"",{_bar_overlap(row, col)},{bs}<={pe})',
        "CF progress",
    )


def cf_summary_bar(row, col):
    name = local_cell(C.COL_NAME, row)
    summ = local_cell(C.COL_IS_SUMMARY, row)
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
    """Tints the whole table row for summary (project) tasks."""
    name = local_cell(C.COL_NAME, row)
    summ = local_cell(C.COL_IS_SUMMARY, row)
    return F(f'AND({name}<>"",{summ})', "CF summary row")


def cf_locked_input(row):
    """Greys the leaf-only input cells on summary rows -- 'don't type here'."""
    name = local_cell(C.COL_NAME, row)
    summ = local_cell(C.COL_IS_SUMMARY, row)
    return F(f'AND({name}<>"",{summ})', "CF locked input")


def cf_needs_formulas(row):
    """Flags a named row whose hidden helper cells are empty.

    That is what a half-copied row looks like: the helper columns cannot be
    included in a selection dragged across the visible table, so filling only
    A:N into an inserted row leaves them blank. See `status`.
    """
    name = local_cell(C.COL_NAME, row)
    dc = local_cell(C.COL_DESC_COUNT, row)
    return F(f'AND({name}<>"",ISBLANK({dc}))', "CF needs formulas")


def cf_bad_range(row):
    """Flags an End date that falls before the Start date.

    `leaf_dur` clamps such a range to one day rather than drawing a bar
    backwards, so without this the mistake would be silent.
    """
    st = local_cell(C.COL_START_IN, row)
    en = local_cell(C.COL_END_IN, row)
    return F(f'AND({st}<>"",{en}<>"",{en}<{st})', "CF bad date range")


def cf_status_equals(row, text):
    return F(f'{local_cell(C.COL_STATUS, row)}="{text}"', f"CF status {text}")


# ---------------------------------------------------------------------------
# Setup sheet
# ---------------------------------------------------------------------------

def plan_title():
    return F('IF(ProjectTitle="","Project Plan",ProjectTitle)', "Plan title")


def setup_summary(kind):
    """Small headline figures on the Setup sheet.

    Every range here is a `plan_rng`, so all of them span the same rows and a
    row insert on Plan grows all of them together. Mixing in a range from a
    second sheet -- which is what these did when the helper columns lived on
    `_Calc` -- left the arrays different heights after an insert and every
    SUMPRODUCT here returned #VALUE!.
    """
    names = plan_rng(C.COL_NAME)
    levels = plan_rng(C.COL_LEVEL)
    summ = plan_rng(C.COL_IS_SUMMARY)
    starts = plan_rng(C.COL_LEAF_START)
    durs = plan_rng(C.COL_LEAF_DUR)
    leaves = f'(({names}<>"")*({summ}=FALSE))'
    if kind == "projects":
        return F(f'SUMPRODUCT(({names}<>"")*({levels}=1))', "Setup project count")
    if kind == "tasks":
        return F(f'SUMPRODUCT({leaves})', "Setup task count")
    if kind == "start":
        return F(
            f'IFERROR(AGGREGATE(15,6,{starts}'
            f'/({leaves}*({starts}>0)),1),"")',
            "Setup earliest start",
        )
    if kind == "finish":
        return F(
            f'IFERROR(AGGREGATE(14,6,{plan_rng(C.COL_LEAF_FINISH)}/{leaves},1),"")',
            "Setup latest finish",
        )
    if kind == "done":
        weighted = (f'SUMPRODUCT({durs}*{plan_rng(C.COL_LEAF_PCT)})'
                    f'/SUMPRODUCT({durs})')
        return F(f'IFERROR({weighted},0)', "Setup percent done")
    raise ValueError(kind)
