# MS Project in Excel

A Microsoft Project–style planner that is just an Excel file. Enter tasks with
durations and predecessor links; start dates, finish dates, summary rollups and
the Gantt chart all compute themselves.

No macros. The chart is conditional formatting over a date grid, so the workbook
opens without a security prompt and works in Excel desktop, Excel on the web,
Google Sheets and Numbers.

**Build it:** `make build` → `dist/ProjectPlanner.xlsx`

---

## Using the workbook

The **Plan** sheet is the whole tool. Columns A–J are tinted — those are yours to
type in. Columns K–P and the entire chart are computed; leave them alone.

| Column | | What it does |
| --- | --- | --- |
| A | ID | Fixed task number. This is what predecessors refer to. |
| B | Lvl | Outline level, 1–5. A task with deeper tasks below it becomes a summary. |
| C | WBS | Outline code (1, 1.1, 1.2.3), derived from the levels. |
| D | Task Name | |
| E | Dur (d) | Duration in **working** days. `0` makes it a milestone. |
| F | Predecessors | See below. |
| G | Start No Earlier Than | Optional pin. Leave blank to let predecessors decide. |
| H | % Done | 0–100% on leaf tasks. |
| I | Resource | Dropdown, sourced from the Resources sheet. |
| J | Units | Share of a person on this task, e.g. `50%`. Blank means 100%. |
| K–P | Start, Finish, Span, Done, Work, Status | Computed. |

Rows 6–205 are pre-filled with formulas that stay invisible until a row has a
name, so adding a task is just typing in the first empty row — nothing to copy
down.

### Predecessors

Comma-separated, up to three per task:

```
3              task 3 must finish before this one starts
5FS+2          start 2 working days after task 5 finishes
7SS            start when task 7 starts
7SS-1          start 1 working day before task 7 starts
12FF           finish when task 12 finishes
4, 9FS+1       both, whichever is later wins
```

`FS` (finish-to-start) is the default and can be omitted. `SS`, `FF` and `SF` are
all supported. Lag is in working days and may be negative.

### Summary tasks

Set a task's level deeper than the row above it and that row above becomes a
summary. Its start, finish, span, work and % complete roll up from the tasks
beneath it, so **leave Duration and % Done blank on summary rows** — the workbook
greys those cells out as a reminder.

### The chart

Set **Timeline start** on the Setup sheet to scroll the chart, and **Timeline
scale** to switch between Day, Week and Month. Bars, the today marker and
weekend shading all re-bucket automatically.

| | |
| --- | --- |
| Light blue | task bar |
| Dark blue | completed portion |
| Dark slate | summary task |
| Red | milestone |
| Orange line | today |
| Grey | weekend or holiday (Day scale only) |

### Calendar

On the **Setup** sheet:

- **Weekend pattern** — seven digits, Monday to Sunday, `1` = non-working.
  `0000011` is Sat + Sun off; `0000001` gives a six-day week.
- **Holidays** — list dates in column B. Scheduling steps over them.
- **Hours per working day** — converts durations into work hours.

### Resources

Add people on the **Resources** sheet; they appear in the Plan dropdown. The grid
to the right shows hours booked per person per week — green is allocated, red
means more hours than that person has in a five-day week.

## Known limits

- Three predecessors per task, 200 task rows, 120 timeline columns, 30 resources.
  All are single constants in `src/msproject_excel/config.py`; change one and
  rebuild.
- The workload grid does not subtract holidays, so a week containing one reads
  slightly high. Scheduling itself does honour them.
- No critical path or slack — deliberately out of scope for this version.
- Predecessor IDs are row positions. Inserting or deleting rows renumbers the
  tasks below, and links point at the new occupant of that row. Add tasks in the
  blank rows at the bottom rather than inserting in the middle.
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
| `sample_data.py` | The demo project that ships in the file. |

### Excel 2016 compatibility

Hard requirement: every function must predate Excel 2016. `lint.py` enforces an
allowlist and the build refuses to write a file that violates it, so
`XLOOKUP`, `LET`, `LAMBDA`, `TEXTJOIN`, `IFS`, `MAXIFS`/`MINIFS`, `FILTER` and
the rest of the dynamic-array family cannot slip in. Two consequences shape the
whole design:

- **No `MINIFS`/`MAXIFS`.** Conditional min/max is
  `AGGREGATE(15|14, 6, range/(condition), 1)` — dividing by a 0/1 condition
  turns non-matches into errors, which option 6 ignores. No Ctrl+Shift+Enter
  needed, unlike `MIN(IF(...))`.
- **No `LET`.** Intermediate values need real cells, so the scheduler's working
  is spread across the hidden `_Calc` sheet: parsed links, outline structure,
  and each leaf's computed dates.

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
granularity, not cell granularity. Three consequences bit during development,
and all three are now covered by tests:

1. A formula in column K that reads `K6:K205` is circular, even if the row it
   wants is a different one. Predecessor lookups use `OFFSET` to resolve a
   single cell at calculation time.
2. A summary rollup reading the full leaf-start column depends on *every* task's
   start, while every linked task depends on that summary through its
   predecessor — a cycle. Rollups use an `OFFSET` window covering only the
   task's own descendants.
3. An `OFFSET` anchor is itself a static reference, so anchoring inside the task
   rows makes a task depend on its neighbour — and "follows the row above" is
   the most common link in any plan. Every window is anchored on the header row.

The cost is volatility: those cells recalculate on every edit. At this size it
is not noticeable.

### Testing

`make test` covers structure, validation, chart rules, the sample project, and
the circular-reference invariants above. What it *cannot* do is prove the
arithmetic — there is no Excel here to recalculate with. Opening the file is the
last step of verification; see the checklist in the plan.
