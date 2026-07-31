"""Excel 2016 (v16) compatibility linter.

The workbook must open and calculate in Excel 2016 with no `#NAME?` errors, so
every function reaching a cell has to predate that release. This module is the
enforcement point: `formulas.F()` records each formula it builds, and the build
runs `check_recorded()` before saving. A banned function fails the build rather
than shipping a workbook that silently breaks on an older Excel.

Run standalone (`make lint`) to build the workbook in-memory and audit it.
"""

import re
import sys

# Functions available in Excel 2016 and earlier. Anything not on this list is
# rejected -- an allowlist fails closed, which is what we want here.
ALLOWED = {
    # logic
    "IF", "IFERROR", "IFNA", "AND", "OR", "NOT", "TRUE", "FALSE",
    # lookup
    "INDEX", "MATCH", "LOOKUP", "VLOOKUP", "HLOOKUP", "OFFSET", "INDIRECT",
    "ROW", "ROWS", "COLUMN", "COLUMNS", "ADDRESS",
    # math / stats
    "SUM", "SUMPRODUCT", "SUMIF", "SUMIFS", "COUNT", "COUNTA", "COUNTBLANK",
    "COUNTIF", "COUNTIFS", "AGGREGATE", "SUBTOTAL", "MIN", "MAX", "AVERAGE",
    "ROUND", "ROUNDUP", "ROUNDDOWN", "INT", "ABS", "MOD", "SIGN", "N",
    # text
    "TEXT", "LEFT", "RIGHT", "MID", "LEN", "FIND", "SEARCH", "SUBSTITUTE",
    "REPLACE", "REPT", "TRIM", "UPPER", "LOWER", "PROPER", "VALUE",
    "CONCATENATE", "CHAR", "CODE",
    # dates
    "TODAY", "NOW", "DATE", "YEAR", "MONTH", "DAY", "WEEKDAY", "WEEKNUM",
    "EDATE", "EOMONTH", "DATEVALUE", "WORKDAY", "WORKDAY.INTL",
    "NETWORKDAYS", "NETWORKDAYS.INTL", "DAYS",
    # info
    "ISNUMBER", "ISBLANK", "ISERROR", "ISERR", "ISTEXT", "ISNA", "NA",
}

# Explicitly named so the error message can explain *why*, rather than just
# "unknown function". These are the ones a modern Excel habit reaches for.
BANNED = {
    "XLOOKUP": "Excel 365 only",
    "XMATCH": "Excel 365 only",
    "FILTER": "dynamic arrays, Excel 365 only",
    "SORT": "dynamic arrays, Excel 365 only",
    "SORTBY": "dynamic arrays, Excel 365 only",
    "UNIQUE": "dynamic arrays, Excel 365 only",
    "SEQUENCE": "dynamic arrays, Excel 365 only",
    "RANDARRAY": "dynamic arrays, Excel 365 only",
    "LET": "Excel 365 only",
    "LAMBDA": "Excel 365 only",
    "TEXTJOIN": "Excel 2019+",
    "TEXTSPLIT": "Excel 365 only",
    "TEXTBEFORE": "Excel 365 only",
    "TEXTAFTER": "Excel 365 only",
    "IFS": "Excel 2019+",
    "SWITCH": "Excel 2019+",
    "MAXIFS": "Excel 2019+ -- use AGGREGATE(14,6,range/(cond),1)",
    "MINIFS": "Excel 2019+ -- use AGGREGATE(15,6,range/(cond),1)",
    "CONCAT": "Excel 2019+ -- use CONCATENATE or &",
    "FILTERXML": "Windows-only, absent on Mac Excel",
    "WEBSERVICE": "Windows-only, absent on Mac Excel",
    "ARRAYTOTEXT": "Excel 365 only",
    "VSTACK": "Excel 365 only",
    "HSTACK": "Excel 365 only",
    "TOCOL": "Excel 365 only",
    "TOROW": "Excel 365 only",
}

# Functions that post-date the original ECMA-376 file format. Excel 2010 and
# later have them, so they are fine for our target -- but the .xlsx *format*
# requires them to be written "_xlfn.AGGREGATE". Written bare, Excel declares
# the file corrupt and strips the formula on open, with no clue as to which
# function was at fault.
#
# Note this is a property of the file format, not of the function's age:
# WORKDAY.INTL and NETWORKDAYS.INTL arrived alongside AGGREGATE in Excel 2010
# yet are in the base spec, so they must NOT be prefixed. `formulas.F()` applies
# the prefix, and `test_future_functions` cross-checks this set against
# openpyxl's list of base-spec names.
FUTURE = {
    "AGGREGATE",
    "DAYS",
    "IFNA",
}

XLFN = "_xlfn."

# A function call: a name (letters, digits, dot, underscore) followed by "(".
# Excluded: anything inside a string literal, handled by _strip_strings.
_CALL = re.compile(r"(?<![A-Za-z0-9.])(_?[A-Za-z][A-Za-z0-9_.]*)\s*\(")

_recorded = []


class CompatError(Exception):
    """Raised when a formula uses a function Excel 2016 does not have."""


def record(formula, where=""):
    """Register a formula for auditing. Called by formulas.F()."""
    _recorded.append((formula, where))
    return formula


def reset():
    _recorded.clear()


def _strip_strings(formula):
    """Blank out "quoted text" so words inside labels are not read as calls."""
    return re.sub(r'"[^"]*"', '""', formula)


def apply_future_prefixes(formula):
    """Encode future functions the way the .xlsx format requires.

    Excel shows them unprefixed in the UI; the prefix exists only in the file.
    """
    for name in FUTURE:
        formula = re.sub(rf"(?<![A-Za-z0-9_.]){name}\s*\(",
                         f"{XLFN}{name}(", formula)
    return formula


def check(formula, where=""):
    """Return a list of human-readable problems with one formula."""
    problems = []
    body = _strip_strings(formula)

    for name in _CALL.findall(body):
        prefixed = name.upper().startswith(XLFN.upper())
        upper = name.upper()[len(XLFN):] if prefixed else name.upper()

        if upper in BANNED:
            problems.append(f"{where}: {upper}() is not available -- {BANNED[upper]}")
        elif upper not in ALLOWED:
            problems.append(
                f"{where}: {upper}() is not on the Excel 2016 allowlist "
                f"(add it to lint.ALLOWED if it genuinely predates Excel 2016)"
            )
        elif upper in FUTURE and not prefixed:
            problems.append(
                f"{where}: {upper}() must be written {XLFN}{upper}() in the "
                f"file, or Excel will report the workbook as corrupt and strip "
                f"the formula on open"
            )
        elif prefixed and upper not in FUTURE:
            problems.append(
                f"{where}: {upper}() is in the base file format and must NOT "
                f"carry the {XLFN} prefix"
            )
    return problems


def check_all(formulas):
    """Check an iterable of (formula, where) pairs. Returns list of problems."""
    problems = []
    for formula, where in formulas:
        problems.extend(check(formula, where))
    return problems


def check_recorded(raise_on_error=True):
    """Audit every formula built so far. Returns the problem list."""
    problems = check_all(_recorded)
    if problems and raise_on_error:
        raise CompatError(
            f"{len(problems)} Excel 2016 compatibility problem(s):\n  "
            + "\n  ".join(problems)
        )
    return problems


def recorded_count():
    return len(_recorded)


def main():
    """Build the workbook in memory, then audit every formula it produced."""
    # `python -m msproject_excel.lint` runs this file as __main__, which is a
    # *separate* module object from the msproject_excel.lint that formulas.py
    # records into. Go through the package import so we audit the real list.
    from . import build
    from . import lint as canonical

    canonical.reset()
    build.build_workbook()
    problems = canonical.check_recorded(raise_on_error=False)

    if problems:
        print(f"FAIL: {len(problems)} Excel 2016 compatibility problem(s)\n")
        for p in problems:
            print(f"  {p}")
        return 1

    recorded = canonical._recorded
    functions = sorted({
        m.upper()
        for formula, _ in recorded
        for m in _CALL.findall(_strip_strings(formula))
    })
    print(f"OK: {len(recorded)} formulas checked, all Excel 2016 compatible.")
    print(f"Functions used ({len(functions)}): {', '.join(functions)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
