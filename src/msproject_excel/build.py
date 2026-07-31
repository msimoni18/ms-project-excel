"""Build the workbook.

    python -m msproject_excel.build -o dist/ProjectPlanner.xlsx

Sheet order matters: `_Lists` and `Resources` exist before `Plan` needs them for
data validation, and `_Calc` is written last because it only reads.
"""

import argparse
import datetime as dt
import os
import sys

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

from . import config as C
from . import lint, sample_data
from .sheets import calc, lists, plan, resources, setup


def build_workbook(with_sample=True, project_start=None):
    """Assemble the whole workbook in memory and return it."""
    wb = Workbook()
    wb.remove(wb.active)

    project_start = project_start or _next_monday()
    defaults = {"ProjectTitle": sample_data.PROJECT_TITLE} if with_sample else None

    lists.build(wb)
    setup_ws = setup.build(wb, project_start=project_start, defaults=defaults)
    resources_ws = resources.build(wb)
    plan_ws = plan.build(wb)
    calc.build(wb)

    for name, ref in setup.defined_names().items():
        wb.defined_names[name] = DefinedName(name, attr_text=ref)

    if with_sample:
        _fill_sample(plan_ws, resources_ws, setup_ws, project_start)

    wb.active = wb.index(plan_ws)
    return wb


def _fill_sample(plan_ws, resources_ws, setup_ws, project_start):
    for i, (level, name, duration, preds, snet, pct, res, units) in enumerate(
            sample_data.TASKS):
        row = C.ROW_FIRST + i
        plan_ws.cell(row=row, column=C.COL_LEVEL).value = level
        plan_ws.cell(row=row, column=C.COL_NAME).value = name
        if duration is not None:
            plan_ws.cell(row=row, column=C.COL_DURATION).value = duration
        if preds:
            plan_ws.cell(row=row, column=C.COL_PRED).value = preds
        if snet is not None:
            plan_ws.cell(row=row, column=C.COL_SNET).value = snet
        if pct is not None:
            plan_ws.cell(row=row, column=C.COL_PCT_IN).value = pct
        if res:
            plan_ws.cell(row=row, column=C.COL_RESOURCE).value = res
        if units is not None:
            plan_ws.cell(row=row, column=C.COL_UNITS).value = units

    for i, (name, role, capacity, rate) in enumerate(sample_data.RESOURCES):
        row = C.RES_ROW_FIRST + i
        resources_ws.cell(row=row, column=C.RES_COL_NAME).value = name
        resources_ws.cell(row=row, column=C.RES_COL_ROLE).value = role
        resources_ws.cell(row=row, column=C.RES_COL_CAPACITY).value = capacity
        resources_ws.cell(row=row, column=C.RES_COL_RATE).value = rate

    for i, day in enumerate(sample_data.holidays(project_start)):
        setup_ws.cell(row=C.SETUP_HOLIDAY_FIRST + i,
                      column=2).value = day


def _next_monday(today=None):
    today = today or dt.date.today()
    return today + dt.timedelta(days=(7 - today.weekday()) % 7 or 7)


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("-o", "--output", default="dist/ProjectPlanner.xlsx")
    parser.add_argument("--empty", action="store_true",
                        help="build without the sample project")
    args = parser.parse_args(argv)

    lint.reset()
    wb = build_workbook(with_sample=not args.empty)

    problems = lint.check_recorded(raise_on_error=False)
    if problems:
        print(f"Refusing to write {args.output}: "
              f"{len(problems)} Excel 2016 compatibility problem(s)",
              file=sys.stderr)
        for p in problems[:20]:
            print(f"  {p}", file=sys.stderr)
        return 1

    directory = os.path.dirname(args.output)
    if directory:
        os.makedirs(directory, exist_ok=True)
    wb.save(args.output)

    size = os.path.getsize(args.output) / 1024
    print(f"Wrote {args.output} ({size:.0f} KB) -- "
          f"{lint.recorded_count()} formulas, all Excel 2016 compatible.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
