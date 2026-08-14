# Project Planner in Excel

A personal planner that is just an Excel file. List your projects and the tasks
under each, type a start date and either a duration or an end date, and the
Gantt chart draws itself.

No macros. The chart is conditional formatting over a date grid, so the workbook
opens without a security prompt and works in Excel desktop, Excel on the web,
Google Sheets and Numbers.

**Build it:** `make build` → `dist/ProjectPlanner.xlsx`

---

## Using the workbook

The **Plan** sheet is the whole tool. Columns A–I are tinted — those are yours to
type in. Columns J–N and the entire chart are computed; leave them alone.

| Column | | What it does |
| --- | --- | --- |
| A | ID | Where the row sits in the sheet. Insert a row and the ones below renumber. |
| B | Lvl | Outline level, 1–5. A level-1 row is a project. |
| C | WBS | Outline code (1, 1.1, 1.2.3), derived from the levels. |
| D | Task Name | |
| E | Owner | Free text — whoever it is on. |
| F | Start | The date the task starts. |
| G | End | Optional. Fill this in *or* Dur, not both. |
| H | Dur (d) | Length in **working** days. `0` makes it a milestone. |
| I | % Done | 0–100% on tasks; projects average theirs. |
| J–N | Start, Finish, Days, Done, Status | Computed. |

Rows 7–206 are pre-filled with formulas that stay invisible until a row has a
name, so adding a task at the end is just typing in the first empty row —
nothing to copy down.

### Adding a task in the middle

A task's place in the outline *is* its position in the sheet, so a new level-3
task has to go directly under the level-2 row it belongs to. To make room:

1. Click the **row number** of any blank row further down and press `Ctrl+C`.
2. Right-click the **row number** where the task belongs and choose
   **Insert Copied Cells**.

The new row arrives with every formula already in place and nothing typed in
it — then fill in Lvl, Task Name and dates as usual. WBS codes renumber
themselves and the parent project's dates take the new task into account.

Two things worth knowing:

- **Select rows by their row number, not by dragging across the table.** Each
  row carries hidden working columns off to the right, and a selection dragged
  across A–N leaves them out. If that happens the row turns red and its Status
  reads `Copy formulas`; redo the copy from the row number and it clears.
- **Insert and delete rows freely, but don't cut and paste them to reorder.**
  Excel rewrites references to follow cells that move, so a row dragged
  somewhere else keeps pointing at where it used to be. To move a task, insert
  a row where you want it and delete the old one.

### Entering dates

Every task needs a **Start**. After that, pick whichever of the two is easier to
say:

| You know | Type |
| --- | --- |
| It takes four days | Start + `4` in Dur |
| It has to be done by the 14th | Start + `14 Mar` in End |
| It is a single event | Start + `0` in Dur — a red milestone |
| Not scheduled yet | Name it, leave Start blank — it reads `Unscheduled` |

If both End and Dur are filled in, **End wins**, so pinning a deadline later
just moves the finish. Days in column L is always the working-day count, so a
task spanning a weekend or a holiday reads shorter than the calendar gap.

A start date landing on a weekend or holiday rolls forward to the next working
day. An End date before the Start turns the cell red — the bar is clamped to one
day rather than drawn backwards.

Tasks do not push each other. Nothing here links task to task: moving one leaves
the rest where they are, which is the trade for never having to think about
dependency chains in a personal plan.

### Projects

A level-1 row is a project. Set the rows beneath it to level 2 (or deeper) and
they become its tasks — the project row then shows the earliest start, the
latest finish, the total working days and the duration-weighted % done of
everything under it, and draws as one dark bar across the chart.

Leave Start, End, Dur and % Done **blank on project rows** — they roll up, and
the workbook greys those cells out as a reminder. The Setup sheet totals the
same figures across every project.

Nesting goes five deep, so a big project can have phases with tasks inside them.

### The chart

Set **Timeline start** on the Setup sheet to scroll the chart, and **Timeline
scale** to switch between Day, Week and Month. Bars, the today marker and
weekend shading all re-bucket automatically.

| | |
| --- | --- |
| Light blue | task bar |
| Dark blue | completed portion |
| Dark slate | project or phase |
| Red | milestone |
| Orange line | today |
| Grey | weekend or holiday (Day scale only) |

### Calendar

On the **Setup** sheet:

- **Weekend pattern** — seven digits, Monday to Sunday, `1` = non-working.
  `0000011` is Sat + Sun off; `0000001` gives a six-day week.
- **Holidays** — list dates in column B. Durations step over them.

## Known limits

- 200 task rows across all projects, 120 timeline columns, 5 outline levels.
  All are single constants in `src/msproject_excel/config.py`; change one and
  rebuild.
- No dependency links, no critical path, no slack. Dates are what you typed.
- No resource levelling or effort tracking — the planner tracks dates, not
  hours.
- The sheets ship unprotected so the outline is easy to restructure. To lock the
  computed columns: Review → Protect Sheet (input cells are already flagged
  unlocked).

---

## Developing

The workbook is generated, not hand-edited — the design lives in Python and is
reviewable in git.

```
.venv/bin/pip install -r requirements.txt
make lint     # every formula checked against the Excel 2016 allowlist
make test     # structure, sample data, circular-reference guards
make build    # -> dist/ProjectPlanner.xlsx
make open     # build and open it
```

| File | |
| --- | --- |
| `config.py` | All geometry, capacities, palette. Every other module reads from here. |
| `formulas.py` | Every formula in the workbook, with the reasoning behind each. |
| `lint.py` | Excel 2016 compatibility allowlist. |
| `sheets/` | One module per worksheet. |
| `sample_data.py` | The demo projects that ship in the file. |

### Excel 2016 compatibility

Hard requirement: every function must predate Excel 2016. `lint.py` enforces an
allowlist and the build refuses to write a file that violates it, so
`XLOOKUP`, `LET`, `LAMBDA`, `TEXTJOIN`, `IFS`, `MAXIFS`/`MINIFS`, `FILTER` and
the rest of the dynamic-array family cannot slip in. Two consequences shape the
whole design:

- **No `MINIFS`/`MAXIFS`.** A project's start is the earliest start among its
  tasks, written `AGGREGATE(15|14, 6, range/(condition), 1)` — dividing by a 0/1
  condition turns non-matches into errors, which option 6 ignores. No
  Ctrl+Shift+Enter needed, unlike `MIN(IF(...))`.
- **No `LET`.** Intermediate values need real cells, so the outline structure
  and each task's resolved duration, start and finish live in hidden working
  columns out past the chart. They sit on the `Plan` sheet rather than a sheet
  of their own so that a task row carries *all* of its own formulas — which is
  what makes inserting a row work (see below).

### Why a row can be inserted

Every formula is written so that it is correct wherever it ends up: a row never
refers to its own position by number, only through `ROW()`. Copy a blank row
into a new position and it is right by construction.

The subtler half is ranges. Excel widens a range only when the inserted row
lands *strictly inside* it, so anything written to stop at the row above —
`$B$6:$B49` — is left untouched by an insert at row 50 and never sees the row
that was just added, which is precisely the row you were adding. So the scans
that walk up and down the outline use a pinned range plus a `ROW()` mask, which
has no endpoint to go stale. Two permanently blank hidden rows bracket the task
band for the same reason: they keep an insert at the first or last task row
interior to every range, area and validation on the sheet.

None of this can be checked by calculating, since nothing here runs Excel. It is
checked by transforming the formula text the way Excel would — filling a row
down, and simulating an insert — and asserting the result is what the generator
writes for that position.

### Future functions and `_xlfn.`

Separate from *availability* is *encoding*. Functions added after the original
ECMA-376 file format must be written `_xlfn.AGGREGATE(...)` inside the `.xlsx`;
Excel displays them unprefixed. Get it wrong and Excel calls the whole workbook
corrupt, strips the formulas, and names only the sheet — it never says which
function was at fault.

This is a property of the format, not the function's age: `WORKDAY.INTL` and
`NETWORKDAYS.INTL` shipped in Excel 2010 alongside `AGGREGATE` yet are in the
base spec, so prefixing *them* breaks it just as badly. `formulas.F()` applies
the prefix so no call site can forget, and `lint.FUTURE` is cross-checked
against openpyxl's list of base-spec names, so adding a function to the
allowlist that needs the prefix fails the tests instead of shipping.

### Why so much OFFSET

Excel builds its dependency graph from *every* reference in a formula —
including branches of an `IF` that will not be taken — and it does so at **range**
granularity, not cell granularity. Two consequences bit during development, and
both are covered by tests:

1. A formula in column C that reads the whole of column C is circular, even if
   the row it wants is a different one. The WBS code looks up its parent's code
   with `OFFSET`, which resolves to a single cell at calculation time.
2. A project rollup reading the full task column would depend on every task in
   the workbook, including tasks in other projects. Rollups use an `OFFSET`
   window covering only that project's own rows — anchored on the header row,
   because an `OFFSET` anchor is itself a static reference and anchoring inside
   the task rows would make each task depend on its neighbour.

The cost is volatility: those cells recalculate on every edit. At this size it
is not noticeable.

### Testing

`make test` covers structure, validation, chart rules, the sample projects, and
the circular-reference invariants above. What it *cannot* do is prove the
arithmetic — there is no Excel here to recalculate with. Opening the file is the
last step of verification.
