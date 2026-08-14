"""Layout constants, palette, and named-range names for the generated workbook.

Every other module derives its cell addresses from here, so changing a capacity
(more task rows, a longer timeline) is a one-line edit followed by `make build`.
"""

from openpyxl.utils import get_column_letter as L  # noqa: N812  (re-exported)

# --- Capacities ------------------------------------------------------------

MAX_TASKS = 200          # pre-filled task rows on the Plan sheet
MAX_LEVEL = 5            # selectable WBS outline depth
GANTT_BUCKETS = 120      # timeline columns on the Plan sheet
MAX_HOLIDAYS = 40        # holiday rows on the Setup sheet

# --- Sheet names -----------------------------------------------------------

SH_SETUP = "Setup"
SH_PLAN = "Plan"
SH_LISTS = "_Lists"

# --- Plan sheet geometry ---------------------------------------------------

ROW_TITLE = 1            # project title
ROW_BAND = 2             # month/year band over the timeline; section labels over the table
ROW_BUCKET_START = 3     # first date of each timeline bucket
ROW_BUCKET_END = 4       # last date of each bucket (hidden; makes scale switching work)
ROW_HEADER = 5           # column headers

# Two permanently blank hidden rows bracket the task band, and every range,
# conditional-format area and validation area spans them rather than the task
# rows. They are what makes inserting a row safe:
#
# * Excel only *expands* a range when the insert is strictly interior to it.
#   Without a row above the first task row, inserting there would shift
#   $D$7:$D$206 down to $D$8:$D$207 and the new row would fall outside every
#   range, every CF area and every validation -- silently.
# * The outline scans (`parent_row` looks up, `desc_count` looks down) can then
#   always terminate on a genuinely blank row, which removes the special-cased
#   first and last rows that used to emit a hard-coded row number.
# * Deleting a row becomes safe for the same reason.
ROW_SPAN_FIRST = 6       # blank sentinel above the first task
ROW_FIRST = 7            # first task row
ROW_LAST = ROW_FIRST + MAX_TASKS - 1
ROW_SPAN_LAST = ROW_LAST + 1   # blank sentinel below the last task

# Task table columns (1-based). Columns A-I are what you type; J-N compute.
COL_ID = 1               # A  stable task id (= row position)      calc
COL_LEVEL = 2            # B  outline level 1..MAX_LEVEL           INPUT
COL_WBS = 3              # C  1.2.3 outline code                   calc
COL_NAME = 4             # D  task name                            INPUT
COL_OWNER = 5            # E  free-text owner                      INPUT
COL_START_IN = 6         # F  typed start date                     INPUT (leaf rows)
COL_END_IN = 7           # G  typed end date, optional             INPUT (leaf rows)
COL_DURATION = 8         # H  working days; 0 = milestone          INPUT (leaf rows)
COL_PCT_IN = 9           # I  % complete                           INPUT (leaf rows)
COL_START = 10           # J  resolved start (rolls up)            calc
COL_FINISH = 11          # K  resolved finish (rolls up)           calc
COL_SPAN = 12            # L  working days covered (rolls up)      calc
COL_DONE = 13            # M  % complete (rolls up)                calc
COL_STATUS = 14          # N  status text                          calc
COL_SPACER = 15          # O  narrow gutter before the chart
COL_GANTT_FIRST = 16     # P  first timeline column
COL_GANTT_LAST = COL_GANTT_FIRST + GANTT_BUCKETS - 1

# Hidden helper columns, parked immediately right of the chart (EF:EM). These
# hold the intermediate results that LET would hold in Excel 365. They live on
# Plan rather than on a sheet of their own so that a task row carries *all* of
# its own formulas: inserting a Plan row and copying a blank one into it then
# produces a complete, correct row, and Excel adjusts every range in the
# workbook by the same amount because they are all Plan references.
COL_HELP_FIRST = COL_GANTT_LAST + 1
COL_PARENT_ROW = COL_HELP_FIRST + 0      # EF  row of the nearest task one level up
COL_DESC_COUNT = COL_HELP_FIRST + 1      # EG  how many rows below are descendants
COL_IS_SUMMARY = COL_HELP_FIRST + 2      # EH  has descendants
COL_LEAF_DUR = COL_HELP_FIRST + 3        # EI  resolved working-day duration
COL_LEAF_PCT = COL_HELP_FIRST + 4        # EJ  typed % as a number
COL_LEAF_START = COL_HELP_FIRST + 5      # EK  typed start snapped to a working day
COL_LEAF_FINISH = COL_HELP_FIRST + 6     # EL  leaf start + duration
COL_PROGRESS_END = COL_HELP_FIRST + 7    # EM  last day of the completed portion
COL_HELP_LAST = COL_PROGRESS_END

COL_TABLE_LAST = COL_STATUS
INPUT_COLS = (COL_LEVEL, COL_NAME, COL_OWNER, COL_START_IN, COL_END_IN,
              COL_DURATION, COL_PCT_IN)
# Date/duration/% cells belong to leaf rows only; a summary rolls them up.
LEAF_INPUT_COLS = (COL_START_IN, COL_END_IN, COL_DURATION, COL_PCT_IN)
CALC_COLS = (COL_ID, COL_WBS, COL_START, COL_FINISH, COL_SPAN,
             COL_DONE, COL_STATUS)
HELP_COLS = (COL_PARENT_ROW, COL_DESC_COUNT, COL_IS_SUMMARY, COL_LEAF_DUR,
             COL_LEAF_PCT, COL_LEAF_START, COL_LEAF_FINISH, COL_PROGRESS_END)

HELP_HEADERS = {
    COL_PARENT_ROW: "Parent row",
    COL_DESC_COUNT: "Descendants",
    COL_IS_SUMMARY: "Is summary",
    COL_LEAF_DUR: "Leaf duration",
    COL_LEAF_PCT: "Leaf % done",
    COL_LEAF_START: "Leaf start",
    COL_LEAF_FINISH: "Leaf finish",
    COL_PROGRESS_END: "Progress end",
}

# Column headers and widths, keyed by column index.
PLAN_HEADERS = {
    COL_ID: ("ID", 5),
    COL_LEVEL: ("Lvl", 5),
    COL_WBS: ("WBS", 8),
    COL_NAME: ("Task Name", 38),
    COL_OWNER: ("Owner", 14),
    COL_START_IN: ("Start", 13),
    COL_END_IN: ("End", 13),
    COL_DURATION: ("Dur\n(d)", 6),
    COL_PCT_IN: ("%\nDone", 6),
    COL_START: ("Start\n(calc)", 13),
    COL_FINISH: ("Finish\n(calc)", 13),
    COL_SPAN: ("Days", 6),
    COL_DONE: ("Done", 6),
    COL_STATUS: ("Status", 12),
}

# --- Setup sheet geometry --------------------------------------------------

# name -> (label, value_cell, comment)
SETUP_FIELDS = [
    ("ProjectTitle", "Workbook title", "C4", "Shown at the top of the Plan sheet"),
    ("WeekendCode", "Weekend pattern", "C5",
     "7 digits, Mon-Sun. 1 = non-working. 0000011 = Sat+Sun off"),
    ("TimelineStart", "Timeline start", "C6", "Left edge of the Gantt chart - change this to scroll"),
    ("ScaleMode", "Timeline scale", "C7", "Day, Week or Month"),
]
SETUP_LABEL_COL = "B"
SETUP_HOLIDAY_HEADER_ROW = 10
SETUP_HOLIDAY_COL = "B"
SETUP_HOLIDAY_FIRST = 11
SETUP_HOLIDAY_LAST = SETUP_HOLIDAY_FIRST + MAX_HOLIDAYS - 1

# --- Scale ----------------------------------------------------------------

SCALE_MODES = ["Day", "Week", "Month"]
DEFAULT_SCALE = "Week"

# --- Palette (RGB hex, no alpha) ------------------------------------------

CLR_BAR = "8EB4E3"            # leaf task bar
CLR_BAR_DONE = "1F4E79"       # completed portion of a bar
CLR_SUMMARY = "44546A"        # summary (project) bar
CLR_MILESTONE = "C00000"      # milestone marker
CLR_TODAY = "ED7D31"          # today line
CLR_NONWORKING = "EFEFEF"     # weekend / holiday shading
CLR_HEADER_BG = "44546A"      # header row fill
CLR_HEADER_FG = "FFFFFF"
CLR_INPUT_BG = "FFFBEA"       # editable cell tint
CLR_LOCKED_BG = "E8E8E8"      # "don't type here" tint on summary rows
CLR_CALC_FG = "404040"        # computed cell text
CLR_BAND = "D9E2F3"           # timeline band row
CLR_SUMMARY_ROW = "EDF1F8"    # summary task row tint in the table
CLR_LATE = "FFC7CE"           # late task status; also a bad date range
CLR_LATE_FG = "9C0006"
CLR_DONE = "C6EFCE"           # complete task status
CLR_DONE_FG = "006100"
CLR_GRID = "BFBFBF"
CLR_ACCENT = "2E5C8A"

# --- Number formats -------------------------------------------------------

FMT_DATE = "ddd dd-mmm-yy"
FMT_PCT = "0%"
FMT_DAYS = "0"

__all__ = [n for n in dir() if not n.startswith("_")]
