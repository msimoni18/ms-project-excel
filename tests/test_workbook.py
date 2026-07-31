"""Structural checks on the generated workbook.

These cannot prove the arithmetic is right -- only Excel can do that -- but they
do catch the failure modes that are invisible until someone opens the file:
formulas that reference their own column (a circular reference), broken named
ranges, missing validation, and chart rules applied to the wrong area.
"""

import re

import pytest
from openpyxl.utils import column_index_from_string as col_index

from msproject_excel import build, config as C, lint, sample_data


@pytest.fixture(scope="module")
def wb():
    lint.reset()
    book = build.build_workbook()
    lint.check_recorded()
    return book


# ---------------------------------------------------------------------------
# Structure
# ---------------------------------------------------------------------------

def test_expected_sheets_exist(wb):
    assert set(wb.sheetnames) == {
        C.SH_LISTS, C.SH_SETUP, C.SH_PLAN, C.SH_CALC}


def test_helper_sheets_are_hidden(wb):
    assert wb[C.SH_CALC].sheet_state == "hidden"
    assert wb[C.SH_LISTS].sheet_state == "hidden"


def test_plan_opens_first(wb):
    assert wb.active.title == C.SH_PLAN


def test_named_ranges_defined(wb):
    for name in ("WeekendCode", "TimelineStart", "ScaleMode", "ProjectTitle",
                 "Holidays"):
        assert name in wb.defined_names, f"missing named range {name}"


def test_every_task_row_has_its_formulas(wb):
    plan, calc = wb[C.SH_PLAN], wb[C.SH_CALC]
    for row in (C.ROW_FIRST, C.ROW_FIRST + 50, C.ROW_LAST):
        for col in C.CALC_COLS:
            value = plan.cell(row=row, column=col).value
            assert isinstance(value, str) and value.startswith("="), \
                f"Plan {col}{row} is not a formula"
        assert calc.cell(row=row, column=1).value.startswith("=")


def test_input_cells_are_left_empty_and_unlocked(wb):
    plan = wb[C.SH_PLAN]
    row = C.ROW_LAST                       # past the sample data
    for col in C.INPUT_COLS:
        cell = plan.cell(row=row, column=col)
        assert cell.value is None, f"input cell {col}{row} should start empty"
        assert cell.protection.locked is False


def test_freeze_panes_split_table_from_chart(wb):
    assert wb[C.SH_PLAN].freeze_panes == \
        f"{C.L(C.COL_GANTT_FIRST)}{C.ROW_FIRST}"


def test_bucket_date_rows_are_hidden(wb):
    plan = wb[C.SH_PLAN]
    assert plan.row_dimensions[C.ROW_BUCKET_START].hidden
    assert plan.row_dimensions[C.ROW_BUCKET_END].hidden


# ---------------------------------------------------------------------------
# Entering dates
# ---------------------------------------------------------------------------

def test_duration_resolves_from_either_end_date_or_duration(wb):
    """The End column wins when both are filled, so filling it in later just
    moves the finish."""
    from msproject_excel.formulas import CC

    formula = wb[C.SH_CALC].cell(row=C.ROW_FIRST + 3, column=CC.leaf_dur).value
    for col in (C.COL_START_IN, C.COL_END_IN, C.COL_DURATION):
        assert f"${C.L(col)}" in formula, \
            f"leaf duration ignores column {C.L(col)}"
    assert "NETWORKDAYS.INTL" in formula
    assert formula.index(f"${C.L(C.COL_END_IN)}") < \
        formula.index(f"${C.L(C.COL_DURATION)}"), "End must be tested first"


def test_dates_do_not_depend_on_other_tasks(wb):
    """With predecessors gone, a task's dates come from its own row and the
    calendar -- nothing else. This is what makes the scheduler unbreakable."""
    from msproject_excel.formulas import CC

    calc = wb[C.SH_CALC]
    row = C.ROW_FIRST + 3
    own_row = re.compile(rf"\$[A-Z]{{1,3}}\$?{row}(?!\d)")
    for col in (CC.leaf_dur, CC.leaf_start, CC.leaf_finish):
        formula = calc.cell(row=row, column=col).value
        for ref in re.findall(r"\$[A-Z]{1,3}\$?\d+", formula):
            assert own_row.match(ref), \
                f"_Calc {C.L(col)}{row} reads {ref}, outside its own row"


def test_the_last_task_in_the_sheet_is_not_a_summary(wb):
    """`is_summary` asks whether the subtree runs past this row, so the subtree
    of the final task must end at the last *named* row, not at the last row the
    sheet has. Falling back to ROW_LAST made the bottom task of the plan roll up
    200 empty descendants: no dates of its own, and missing from the task count.
    """
    from msproject_excel.formulas import CC

    formula = wb[C.SH_CALC].cell(row=C.ROW_FIRST, column=CC.last_desc).value
    assert not formula.rstrip(")").endswith(str(C.ROW_LAST)), \
        "last descendant still falls back to the last row of the sheet"
    assert formula.count("LOOKUP") == 1, "no fallback to the last named row"


def test_a_row_without_a_start_date_is_unscheduled(wb):
    status = wb[C.SH_PLAN].cell(row=C.ROW_FIRST, column=C.COL_STATUS).value
    assert '"Unscheduled"' in status


def test_a_bad_date_range_is_flagged(wb):
    end = C.L(C.COL_END_IN)
    rules = _rules_for(wb[C.SH_PLAN], f"{end}{C.ROW_FIRST}:{end}{C.ROW_LAST}")
    formulas = [r.formula[0] for r in rules if r.formula]
    assert any(f"{C.L(C.COL_END_IN)}" in f and "<" in f for f in formulas), \
        "nothing flags an End date before the Start date"


# ---------------------------------------------------------------------------
# The sample projects
# ---------------------------------------------------------------------------

def test_sample_projects_are_populated(wb):
    plan = wb[C.SH_PLAN]
    assert plan.cell(row=C.ROW_FIRST, column=C.COL_NAME).value == \
        "Kitchen Renovation"
    assert plan.cell(row=C.ROW_FIRST, column=C.COL_LEVEL).value == 1

    projects = [r for r in range(C.ROW_FIRST, C.ROW_LAST + 1)
                if plan.cell(row=r, column=C.COL_LEVEL).value == 1
                and plan.cell(row=r, column=C.COL_NAME).value]
    assert len(projects) >= 2, "the sample should show more than one project"


def test_sample_exercises_both_ways_of_entering_dates(wb):
    """Start + Dur, Start + End, a milestone, and an unscheduled row -- the four
    cases the date resolution has to get right."""
    plan = wb[C.SH_PLAN]
    rows = range(C.ROW_FIRST, C.ROW_FIRST + len(sample_data.TASKS))

    def col(c):
        return [plan.cell(row=r, column=c).value for r in rows]

    names, starts, ends, durs = (col(C.COL_NAME), col(C.COL_START_IN),
                                 col(C.COL_END_IN), col(C.COL_DURATION))
    assert any(s and e for s, e in zip(starts, ends)), "no end-date task"
    assert any(s and d for s, d in zip(starts, durs)), "no duration task"
    assert 0 in durs, "no milestone"
    assert any(n and not s and not e and not d
               for n, s, e, d in zip(names, starts, ends, durs)), \
        "no unscheduled task"


# ---------------------------------------------------------------------------
# Validation and conditional formatting
# ---------------------------------------------------------------------------

def test_input_columns_are_validated(wb):
    plan = wb[C.SH_PLAN]
    ranges = " ".join(str(dv.sqref) for dv in plan.data_validations.dataValidation)
    for col in (C.COL_LEVEL, C.COL_START_IN, C.COL_END_IN, C.COL_DURATION,
                C.COL_PCT_IN):
        assert C.L(col) in ranges, f"column {C.L(col)} has no data validation"
    assert C.L(C.COL_OWNER) not in ranges, "Owner is free text"


def _rules_for(ws, area):
    for cf in ws.conditional_formatting:
        if str(cf.sqref) == area:
            return list(cf.rules)
    return []


def _gantt_area():
    return (f"{C.L(C.COL_GANTT_FIRST)}{C.ROW_FIRST}:"
            f"{C.L(C.COL_GANTT_LAST)}{C.ROW_LAST}")


def test_gantt_has_all_chart_rules(wb):
    rules = _rules_for(wb[C.SH_PLAN], _gantt_area())
    assert len(rules) == 6, f"expected 6 chart rules, found {len(rules)}"


def test_bar_rules_stop_so_the_first_match_wins(wb):
    """The today marker must not stop -- a bar has to paint under it -- and
    every bar rule must stop, or fills would layer unpredictably."""
    rules = _rules_for(wb[C.SH_PLAN], _gantt_area())
    assert rules[0].stopIfTrue in (False, None)
    assert all(r.stopIfTrue for r in rules[1:])


def test_chart_rules_are_ordered_most_specific_first(wb):
    """Progress has to outrank the plain bar, or the completed portion of every
    bar would be painted over by the bar itself."""
    from msproject_excel.formulas import CC

    rules = _rules_for(wb[C.SH_PLAN], _gantt_area())
    formulas = [r.formula[0] for r in rules]
    progress_ref = f"${C.L(CC.progress_end)}"      # the _Calc progress column
    progress = next(i for i, f in enumerate(formulas) if progress_ref in f)
    plain_bar = len(formulas) - 2                  # bar sits above non-working
    assert progress < plain_bar


# ---------------------------------------------------------------------------
# Circular reference guard
# ---------------------------------------------------------------------------

RANGE_RE = re.compile(
    r"(?:'([^']+)'!)?\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)")

# OFFSET/INDIRECT resolve to a cell at calculation time, so Excel does not
# build a static dependency on the enclosing range -- that is exactly why they
# are used in formulas.offset_by_id. Their arguments are exempt.
DYNAMIC_RE = re.compile(r"(?:OFFSET|INDIRECT)\s*\([^()]*(?:\([^()]*\)[^()]*)*\)")


def _self_referencing_ranges(sheet_name, cell_ref, formula):
    """Ranges in `formula` that contain the cell the formula lives in."""
    col_letters = re.match(r"([A-Z]+)(\d+)", cell_ref)
    my_col, my_row = col_index(col_letters.group(1)), int(col_letters.group(2))
    body = DYNAMIC_RE.sub("", formula)

    hits = []
    for sheet, c1, r1, c2, r2 in RANGE_RE.findall(body):
        if sheet and sheet != sheet_name:
            continue
        if not sheet and sheet_name not in (C.SH_PLAN, C.SH_CALC):
            continue
        lo_c, hi_c = sorted((col_index(c1), col_index(c2)))
        lo_r, hi_r = sorted((int(r1), int(r2)))
        if lo_c <= my_col <= hi_c and lo_r <= my_row <= hi_r:
            hits.append(f"{c1}{r1}:{c2}{r2}")
    return hits


@pytest.mark.parametrize("sheet_name", [C.SH_PLAN, C.SH_CALC])
def test_no_formula_references_a_range_containing_itself(wb, sheet_name):
    """Excel resolves dependencies at range level, so a formula in column K
    that reads K6:K205 is a circular reference even when the row it wants is a
    different one. This caught two real bugs during development."""
    ws = wb[sheet_name]
    offenders = []
    for row in ws.iter_rows():
        for cell in row:
            if not isinstance(cell.value, str) or not cell.value.startswith("="):
                continue
            hits = _self_referencing_ranges(sheet_name, cell.coordinate,
                                            cell.value)
            if hits:
                offenders.append(f"{sheet_name}!{cell.coordinate} -> {hits}")
    assert not offenders, "circular references:\n  " + "\n  ".join(offenders[:10])


ROLLUP_COLS = (C.COL_START, C.COL_FINISH, C.COL_DONE)


def test_rollups_are_bounded_to_their_own_subtree(wb):
    """Rollups must not reference a whole task-length column.

    Excel builds dependencies from every branch of an IF, at range level. A
    summary reading all 200 leaf starts would depend on every task's start,
    while every linked task depends on that summary through its predecessor --
    a cycle Excel reports even though no value is truly self-referential. Each
    rollup therefore uses an OFFSET window over its descendants only.
    """
    plan = wb[C.SH_PLAN]
    full_range = re.compile(rf"\$[A-Z]{{1,3}}\${C.ROW_FIRST}:"
                            rf"\$[A-Z]{{1,3}}\${C.ROW_LAST}")
    for row in (C.ROW_FIRST, C.ROW_FIRST + 7, C.ROW_LAST - 1):
        for col in ROLLUP_COLS:
            formula = plan.cell(row=row, column=col).value
            assert not full_range.search(formula), (
                f"Plan {C.L(col)}{row} spans the full task range; "
                f"it must window to its own subtree")


def test_offset_anchors_sit_outside_the_task_rows(wb):
    """An OFFSET anchor is a static reference. Anchoring inside the task rows
    would make a task depend on its neighbour, and "follows the row above" is
    the most common link in any plan."""
    anchor_re = re.compile(r"OFFSET\((?:'[^']+'!)?\$[A-Z]{1,3}\$(\d+)")
    for sheet_name in (C.SH_PLAN, C.SH_CALC):
        ws = wb[sheet_name]
        for row in ws.iter_rows():
            for cell in row:
                if not isinstance(cell.value, str):
                    continue
                for anchor_row in anchor_re.findall(cell.value):
                    assert int(anchor_row) < C.ROW_FIRST, (
                        f"{sheet_name}!{cell.coordinate} anchors OFFSET at row "
                        f"{anchor_row}, inside the task range")


def test_every_function_in_the_workbook_is_encoded_correctly(wb):
    """Excel repairs a workbook whose formulas use a post-2007 function without
    the `_xlfn.` prefix -- it strips them and names only the sheet part, so the
    cause is invisible. Check every emitted function against the file format.
    """
    from openpyxl.utils import FORMULAE

    from msproject_excel import lint as L

    call = re.compile(r"(?<![A-Za-z0-9.])(_?[A-Za-z][A-Za-z0-9_.]*)\s*\(")
    problems = set()
    for sheet_name in wb.sheetnames:
        for row in wb[sheet_name].iter_rows():
            for cell in row:
                if not isinstance(cell.value, str) or not cell.value.startswith("="):
                    continue
                body = re.sub(r'"[^"]*"', '""', cell.value)
                for name in call.findall(body):
                    prefixed = name.startswith(L.XLFN)
                    bare = name[len(L.XLFN):] if prefixed else name
                    if bare in FORMULAE and prefixed:
                        problems.add(f"{bare} wrongly prefixed")
                    elif bare not in FORMULAE and not prefixed:
                        problems.add(f"{bare} needs the {L.XLFN} prefix")
    assert not problems, sorted(problems)


def test_guard_detects_a_planted_circular_reference():
    """The guard above is only meaningful if it actually fires."""
    assert _self_referencing_ranges(C.SH_PLAN, "K8", "=SUM($K$6:$K$205)")
    assert not _self_referencing_ranges(C.SH_PLAN, "K8", "=SUM($D$6:$D$205)")
    assert not _self_referencing_ranges(
        C.SH_PLAN, "K8", "=OFFSET($K$5,3,0)+SUM($D$6:$D$205)")


# ---------------------------------------------------------------------------
# Round trip
# ---------------------------------------------------------------------------

def test_saves_and_reloads(tmp_path):
    import openpyxl

    lint.reset()
    book = build.build_workbook()
    path = tmp_path / "plan.xlsx"
    book.save(path)

    reloaded = openpyxl.load_workbook(path)
    assert C.SH_PLAN in reloaded.sheetnames
    formula = reloaded[C.SH_PLAN].cell(row=C.ROW_FIRST, column=C.COL_START).value
    assert formula.startswith("=")


def test_empty_build_has_no_sample_data():
    lint.reset()
    book = build.build_workbook(with_sample=False)
    plan = book[C.SH_PLAN]
    assert plan.cell(row=C.ROW_FIRST, column=C.COL_NAME).value is None
