"""Layout constants, palette, and named-range names for the generated workbook.

Every other module derives its cell addresses from here, so changing a capacity
(more task rows, a longer timeline) is a one-line edit followed by `make build`.
"""

from openpyxl.utils import get_column_letter as L  # noqa: N812  (re-exported)

# --- Capacities ------------------------------------------------------------

MAX_TASKS = 200          # pre-filled task rows on the Plan sheet
MAX_LEVEL = 5            # selectable WBS outline depth
MAX_PREDS = 3            # predecessor links parsed per task
GANTT_BUCKETS = 120      # timeline columns on the Plan sheet
MAX_RESOURCES = 30       # resource rows on the Resources sheet
RESOURCE_WEEKS = 52      # workload matrix columns
MAX_HOLIDAYS = 40        # holiday rows on the Setup sheet

# --- Sheet names -----------------------------------------------------------

SH_SETUP = "Setup"
SH_PLAN = "Plan"
SH_RESOURCES = "Resources"
SH_CALC = "_Calc"
SH_LISTS = "_Lists"

# --- Plan sheet geometry ---------------------------------------------------

ROW_TITLE = 1            # project title
ROW_BAND = 2             # month/year band over the timeline; section labels over the table
ROW_BUCKET_START = 3     # first date of each timeline bucket
ROW_BUCKET_END = 4       # last date of each bucket (hidden; makes scale switching work)
ROW_HEADER = 5           # column headers
ROW_FIRST = 6            # first task row
ROW_LAST = ROW_FIRST + MAX_TASKS - 1

# Task table columns (1-based). Columns A-J are what you type; K-P compute.
COL_ID = 1               # A  stable task id (= row position)      calc
COL_LEVEL = 2            # B  outline level 1..MAX_LEVEL           INPUT
COL_WBS = 3              # C  1.2.3 outline code                   calc
COL_NAME = 4             # D  task name                            INPUT
COL_DURATION = 5         # E  working days; 0 = milestone           INPUT (leaf rows)
COL_PRED = 6             # F  "3, 5FS+2, 7SS-1"                    INPUT
COL_SNET = 7             # G  start-no-earlier-than constraint     INPUT (optional)
COL_PCT_IN = 8           # H  % complete                           INPUT (leaf rows)
COL_RESOURCE = 9         # I  assigned resource                    INPUT
COL_UNITS = 10           # J  assignment units %                   INPUT
COL_START = 11           # K  scheduled start                      calc
COL_FINISH = 12          # L  scheduled finish                     calc
COL_SPAN = 13            # M  effective duration (rolls up)        calc
COL_DONE = 14            # N  % complete (rolls up)                calc
COL_WORK = 15            # O  work hours (rolls up)                calc
COL_STATUS = 16          # P  status text                          calc
COL_SPACER = 17          # Q  narrow gutter before the chart
COL_GANTT_FIRST = 18     # R  first timeline column
COL_GANTT_LAST = COL_GANTT_FIRST + GANTT_BUCKETS - 1

COL_TABLE_LAST = COL_STATUS
INPUT_COLS = (COL_LEVEL, COL_NAME, COL_DURATION, COL_PRED, COL_SNET,
              COL_PCT_IN, COL_RESOURCE, COL_UNITS)
CALC_COLS = (COL_ID, COL_WBS, COL_START, COL_FINISH, COL_SPAN,
             COL_DONE, COL_WORK, COL_STATUS)

# Column headers and widths, keyed by column index.
PLAN_HEADERS = {
    COL_ID: ("ID", 5),
    COL_LEVEL: ("Lvl", 5),
    COL_WBS: ("WBS", 8),
    COL_NAME: ("Task Name", 38),
    COL_DURATION: ("Dur\n(d)", 6),
    COL_PRED: ("Predecessors", 14),
    COL_SNET: ("Start No\nEarlier Than", 13),
    COL_PCT_IN: ("%\nDone", 6),
    COL_RESOURCE: ("Resource", 14),
    COL_UNITS: ("Units", 6),
    COL_START: ("Start", 14),
    COL_FINISH: ("Finish", 14),
    COL_SPAN: ("Span\n(d)", 6),
    COL_DONE: ("Done", 6),
    COL_WORK: ("Work\n(h)", 7),
    COL_STATUS: ("Status", 12),
}

# --- Setup sheet geometry --------------------------------------------------

# name -> (label, value_cell, comment)
SETUP_FIELDS = [
    ("ProjectTitle", "Project title", "C4", "Shown at the top of the Plan sheet"),
    ("ProjStart", "Project start", "C5", "No task is scheduled before this date"),
    ("HoursPerDay", "Hours per working day", "C6", "Used to turn durations into work hours"),
    ("WeekendCode", "Weekend pattern", "C7",
     "7 digits, Mon-Sun. 1 = non-working. 0000011 = Sat+Sun off"),
    ("TimelineStart", "Timeline start", "C8", "Left edge of the Gantt chart - change this to scroll"),
    ("ScaleMode", "Timeline scale", "C9", "Day, Week or Month"),
]
SETUP_LABEL_COL = "B"
SETUP_HOLIDAY_HEADER_ROW = 12
SETUP_HOLIDAY_COL = "B"
SETUP_HOLIDAY_FIRST = 13
SETUP_HOLIDAY_LAST = SETUP_HOLIDAY_FIRST + MAX_HOLIDAYS - 1

# --- Resources sheet geometry ---------------------------------------------

RES_ROW_HEADER = 4
RES_ROW_FIRST = 5
RES_ROW_LAST = RES_ROW_FIRST + MAX_RESOURCES - 1
RES_COL_NAME = 1         # A
RES_COL_ROLE = 2         # B
RES_COL_CAPACITY = 3     # C  hours per working day
RES_COL_RATE = 4         # D  cost per hour
RES_COL_TASKS = 5        # E  assigned task count (calc)
RES_COL_WORK = 6         # F  total work hours (calc)
RES_COL_COST = 7         # G  total cost (calc)
RES_COL_GRID_FIRST = 9   # I  first workload week
RES_COL_GRID_LAST = RES_COL_GRID_FIRST + RESOURCE_WEEKS - 1

RES_HEADERS = {
    RES_COL_NAME: ("Resource", 20),
    RES_COL_ROLE: ("Role", 18),
    RES_COL_CAPACITY: ("Hrs/Day", 9),
    RES_COL_RATE: ("Rate", 9),
    RES_COL_TASKS: ("Tasks", 8),
    RES_COL_WORK: ("Work (h)", 10),
    RES_COL_COST: ("Cost", 12),
}
RES_INPUT_COLS = (RES_COL_NAME, RES_COL_ROLE, RES_COL_CAPACITY, RES_COL_RATE)

# --- Scale ----------------------------------------------------------------

SCALE_MODES = ["Day", "Week", "Month"]
DEFAULT_SCALE = "Week"

# --- Palette (RGB hex, no alpha) ------------------------------------------

CLR_BAR = "8EB4E3"            # leaf task bar
CLR_BAR_DONE = "1F4E79"       # completed portion of a bar
CLR_SUMMARY = "44546A"        # summary task bar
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
CLR_OVERALLOC = "FFC7CE"      # resource over-allocation
CLR_OVERALLOC_FG = "9C0006"
CLR_LOAD = "C6EFCE"           # normal resource load
CLR_LOAD_FG = "006100"
CLR_LATE = "FFC7CE"           # late task status
CLR_LATE_FG = "9C0006"
CLR_DONE = "C6EFCE"           # complete task status
CLR_DONE_FG = "006100"
CLR_GRID = "BFBFBF"
CLR_ACCENT = "2E5C8A"

# --- Number formats -------------------------------------------------------

FMT_DATE = "ddd dd-mmm-yy"
FMT_PCT = "0%"
FMT_DAYS = "0"
FMT_HOURS = "0"
FMT_MONEY = "#,##0"

# --- Formula sentinels ----------------------------------------------------

BIG = "9.99E+307"        # LOOKUP ceiling used to pull leading digits from text
PAD = 200                # padding width for the SUBSTITUTE/REPT comma-split trick

__all__ = [n for n in dir() if not n.startswith("_")]
