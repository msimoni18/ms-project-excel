"""Re-record the formula snapshot that `tests/test_workbook.py` diffs against.

    make golden

The snapshot pins the exact text of every generated formula on the first task
row. It is the only check in the suite that looks at the strings themselves
rather than at a property of them, which is what makes it able to catch a wrong
column letter -- a mistake that leaves the workbook structurally perfect and
numerically wrong, and that nothing here can evaluate its way to.

So this is a review tool, not a fixer: run it after you have read the diff and
decided the new formulas are right.
"""

import pathlib
import sys

from openpyxl.utils import get_column_letter as L

from . import build, config as C, lint

SNAPSHOT = (pathlib.Path(__file__).resolve().parents[2]
            / "tests" / "golden_first_row.txt")

HEADER = [
    "# Every generated formula on the first task row, exactly as written to "
    "the file.",
    "# Regenerate with:  make golden",
    "# A diff here means the shape of a formula changed -- review it, do not "
    "just accept it.",
    "",
]


def render():
    lint.reset()
    ws = build.build_workbook(with_sample=False)[C.SH_PLAN]
    lines = list(HEADER)
    for col in C.CALC_COLS + C.HELP_COLS:
        lines.append(f"{L(col)}\t{ws.cell(row=C.ROW_FIRST, column=col).value}")
    return "\n".join(lines) + "\n"


def main():
    new = render()
    old = SNAPSHOT.read_text() if SNAPSHOT.exists() else ""
    SNAPSHOT.write_text(new)
    changed = sum(1 for a, b in zip(old.splitlines(), new.splitlines()) if a != b)
    if old == new:
        print(f"{SNAPSHOT.name} is unchanged.")
    else:
        print(f"{SNAPSHOT.name} rewritten ({changed} lines differ). "
              f"Read the diff before committing.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
