"""Structural checks on the generated workbook.

These cannot prove the arithmetic is right -- only Excel can do that -- but they
do catch the failure modes that are invisible until someone opens the file:
formulas that reference their own column (a circular reference), broken named
ranges, missing validation, and chart rules applied to the wrong area.

The largest group here proves *row-position independence*: that a formula is
correct wherever it ends up, so a user can insert a row and copy a blank one
into it. Nothing evaluates a formula, so this is done by transforming the
formula text the way Excel would and comparing against what the generator
produces for that position -- see `_fill_down` and `_insert_row`.
"""

import pathlib
import re

import pytest
from openpyxl.utils import column_index_from_string as col_index

from msproject_excel import build, config as C, lint, sample_data

GENERATED_COLS = C.CALC_COLS + C.HELP_COLS


@pytest.fixture(scope="module")
def wb():
    lint.reset()
    book = build.build_workbook()
    lint.check_recorded()
    return book


@pytest.fixture(scope="module")
def plan(wb):
    return wb[C.SH_PLAN]


# ---------------------------------------------------------------------------
# Structure
# ---------------------------------------------------------------------------

def test_expected_sheets_exist(wb):
    assert set(wb.sheetnames) == {C.SH_LISTS, C.SH_SETUP, C.SH_PLAN}


def test_helper_sheets_are_hidden(wb):
    assert wb[C.SH_LISTS].sheet_state == "hidden"


def test_helper_columns_and_sentinel_rows_are_hidden(plan):
    """The helper columns and the two sentinel rows are scaffolding: visible,
    they would read as corrupt data sitting next to the plan."""
    for col in C.HELP_COLS:
        assert plan.column_dimensions[C.L(col)].hidden, \
            f"helper column {C.L(col)} is visible"
    for row in (C.ROW_SPAN_FIRST, C.ROW_SPAN_LAST):
        assert plan.row_dimensions[row].hidden, f"sentinel row {row} is visible"


def test_plan_opens_first(wb):
    assert wb.active.title == C.SH_PLAN


def test_named_ranges_defined(wb):
    for name in ("WeekendCode", "TimelineStart", "ScaleMode", "ProjectTitle",
                 "Holidays"):
        assert name in wb.defined_names, f"missing named range {name}"


def test_every_task_row_has_its_formulas(plan):
    for row in (C.ROW_FIRST, C.ROW_FIRST + 50, C.ROW_LAST):
        for col in GENERATED_COLS:
            value = plan.cell(row=row, column=col).value
            assert isinstance(value, str) and value.startswith("="), \
                f"Plan {C.L(col)}{row} is not a formula"


def test_sentinel_rows_hold_no_formulas(plan):
    """They exist to be blank. A formula in one would make it a real task row
    and defeat the outline scans that terminate on it."""
    for row in (C.ROW_SPAN_FIRST, C.ROW_SPAN_LAST):
        for col in GENERATED_COLS:
            assert plan.cell(row=row, column=col).value is None, \
                f"sentinel row {row} has content in {C.L(col)}"


def test_input_cells_are_left_empty_and_unlocked(plan):
    row = C.ROW_LAST                       # past the sample data
    for col in C.INPUT_COLS:
        cell = plan.cell(row=row, column=col)
        assert cell.value is None, f"input cell {col}{row} should start empty"
        assert cell.protection.locked is False


def test_freeze_panes_split_table_from_chart(plan):
    assert plan.freeze_panes == \
        f"{C.L(C.COL_GANTT_FIRST)}{C.ROW_SPAN_FIRST}"


def test_bucket_date_rows_are_hidden(plan):
    assert plan.row_dimensions[C.ROW_BUCKET_START].hidden
    assert plan.row_dimensions[C.ROW_BUCKET_END].hidden


# ---------------------------------------------------------------------------
# Entering dates
# ---------------------------------------------------------------------------

def test_duration_resolves_from_either_end_date_or_duration(plan):
    """The End column wins when both are filled, so filling it in later just
    moves the finish."""
    formula = plan.cell(row=C.ROW_FIRST + 3, column=C.COL_LEAF_DUR).value
    for col in (C.COL_START_IN, C.COL_END_IN, C.COL_DURATION):
        assert f"${C.L(col)}" in formula, \
            f"leaf duration ignores column {C.L(col)}"
    assert "NETWORKDAYS.INTL" in formula
    assert formula.index(f"${C.L(C.COL_END_IN)}") < \
        formula.index(f"${C.L(C.COL_DURATION)}"), "End must be tested first"


def test_dates_do_not_depend_on_other_tasks(plan):
    """With predecessors gone, a task's dates come from its own row and the
    calendar -- nothing else. This is what makes the scheduler unbreakable."""
    row = C.ROW_FIRST + 3
    own_row = re.compile(rf"\$[A-Z]{{1,3}}\$?{row}(?!\d)")
    for col in (C.COL_LEAF_DUR, C.COL_LEAF_START, C.COL_LEAF_FINISH):
        formula = plan.cell(row=row, column=col).value
        for ref in re.findall(r"\$[A-Z]{1,3}\$?\d+", formula):
            assert own_row.match(ref), \
                f"Plan {C.L(col)}{row} reads {ref}, outside its own row"


def test_the_last_task_in_the_sheet_is_not_a_summary(plan):
    """`is_summary` asks whether anything below this row is a descendant, so the
    subtree of the final task must end at the last *named* row, not at the last
    row the sheet has. Falling back to ROW_LAST made the bottom task of the plan
    roll up 200 empty descendants: no dates of its own, and missing from the
    task count.
    """
    formula = plan.cell(row=C.ROW_FIRST, column=C.COL_DESC_COUNT).value
    assert formula.count("LOOKUP") == 1, "no fallback to the last named row"
    assert f"${C.ROW_SPAN_LAST}" in formula, \
        "the scan should run to the bottom sentinel"


def test_a_row_without_a_start_date_is_unscheduled(plan):
    status = plan.cell(row=C.ROW_FIRST, column=C.COL_STATUS).value
    assert '"Unscheduled"' in status


def test_a_half_copied_row_is_flagged(plan):
    """The helper columns are hidden, so a selection dragged across the visible
    table cannot include them. Filling only A:N into an inserted row leaves a
    named task with no formulas behind it, which would otherwise read as an
    ordinary unscheduled task."""
    status = plan.cell(row=C.ROW_FIRST, column=C.COL_STATUS).value
    assert "ISBLANK" in status and '"Copy formulas"' in status

    rules = _rules_for(plan, _table_area())
    assert any("ISBLANK" in r.formula[0] for r in rules if r.formula), \
        "nothing paints a half-copied row"


def test_a_bad_date_range_is_flagged(plan):
    end = C.L(C.COL_END_IN)
    rules = _rules_for(plan, f"{end}{C.ROW_SPAN_FIRST}:{end}{C.ROW_SPAN_LAST}")
    formulas = [r.formula[0] for r in rules if r.formula]
    assert any(f"{C.L(C.COL_END_IN)}" in f and "<" in f for f in formulas), \
        "nothing flags an End date before the Start date"


# ---------------------------------------------------------------------------
# The sample projects
# ---------------------------------------------------------------------------

def test_sample_projects_are_populated(plan):
    assert plan.cell(row=C.ROW_FIRST, column=C.COL_NAME).value == \
        "Kitchen Renovation"
    assert plan.cell(row=C.ROW_FIRST, column=C.COL_LEVEL).value == 1

    projects = [r for r in range(C.ROW_FIRST, C.ROW_LAST + 1)
                if plan.cell(row=r, column=C.COL_LEVEL).value == 1
                and plan.cell(row=r, column=C.COL_NAME).value]
    assert len(projects) >= 2, "the sample should show more than one project"


def test_sample_exercises_both_ways_of_entering_dates(plan):
    """Start + Dur, Start + End, a milestone, and an unscheduled row -- the four
    cases the date resolution has to get right."""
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

def test_input_columns_are_validated(plan):
    ranges = " ".join(str(dv.sqref) for dv in plan.data_validations.dataValidation)
    for col in (C.COL_LEVEL, C.COL_START_IN, C.COL_END_IN, C.COL_DURATION,
                C.COL_PCT_IN):
        assert C.L(col) in ranges, f"column {C.L(col)} has no data validation"
    assert C.L(C.COL_OWNER) not in ranges, "Owner is free text"


def test_validation_and_formatting_span_the_sentinel_rows(plan):
    """Excel widens an area only when the inserted row falls strictly inside it.
    An area stopping at the first or last *task* row would silently fail to
    cover a row inserted there, so every one of them spans the sentinels."""
    areas = [str(dv.sqref) for dv in plan.data_validations.dataValidation]
    areas += [str(cf.sqref) for cf in plan.conditional_formatting]
    bounds = re.compile(r"[A-Z]{1,3}(\d+):[A-Z]{1,3}(\d+)$")
    for area in areas:
        for part in area.split():
            m = bounds.match(part)
            assert m, f"unexpected area {part}"
            assert (int(m.group(1)), int(m.group(2))) == \
                (C.ROW_SPAN_FIRST, C.ROW_SPAN_LAST), \
                f"area {part} does not span the sentinel rows"


def _rules_for(ws, area):
    for cf in ws.conditional_formatting:
        if str(cf.sqref) == area:
            return list(cf.rules)
    return []


def _table_area():
    return f"A{C.ROW_SPAN_FIRST}:{C.L(C.COL_STATUS)}{C.ROW_SPAN_LAST}"


def _gantt_area():
    return (f"{C.L(C.COL_GANTT_FIRST)}{C.ROW_SPAN_FIRST}:"
            f"{C.L(C.COL_GANTT_LAST)}{C.ROW_SPAN_LAST}")


def test_gantt_has_all_chart_rules(plan):
    rules = _rules_for(plan, _gantt_area())
    assert len(rules) == 6, f"expected 6 chart rules, found {len(rules)}"


def test_bar_rules_stop_so_the_first_match_wins(plan):
    """The today marker must not stop -- a bar has to paint under it -- and
    every bar rule must stop, or fills would layer unpredictably."""
    rules = _rules_for(plan, _gantt_area())
    assert rules[0].stopIfTrue in (False, None)
    assert all(r.stopIfTrue for r in rules[1:])


def test_chart_rules_are_ordered_most_specific_first(plan):
    """Progress has to outrank the plain bar, or the completed portion of every
    bar would be painted over by the bar itself."""
    rules = _rules_for(plan, _gantt_area())
    formulas = [r.formula[0] for r in rules]
    progress_ref = f"${C.L(C.COL_PROGRESS_END)}"
    progress = next(i for i, f in enumerate(formulas) if progress_ref in f)
    plain_bar = len(formulas) - 2                  # bar sits above non-working
    assert progress < plain_bar


# ---------------------------------------------------------------------------
# Row-position independence
# ---------------------------------------------------------------------------
#
# Excel rewrites a formula's references when it is filled down or displaced by
# an insert. Both rules are simple enough to reproduce exactly, which is what
# lets these tests prove the property without evaluating anything.
#
# No formula in this workbook contains a string literal with a letter directly
# followed by a digit, so REF_RE cannot match inside one.

REF_RE = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)")


def _fill_down(formula, by=1):
    """Excel's fill: bump every relative row, leave $-pinned rows alone."""
    def repl(m):
        col_abs, col, row_abs, row = m.groups()
        if row_abs:
            return m.group(0)
        return f"{col_abs}{col}{row_abs}{int(row) + by}"
    return REF_RE.sub(repl, formula)


def _insert_row(formula, at):
    """Excel's insert: every reference to a row at or below `at` moves down one.

    Endpoints move independently, which is what makes a range *expand* when the
    new row lands strictly inside it -- and, importantly, not expand when it
    lands on the edge.
    """
    def repl(m):
        col_abs, col, row_abs, row = m.groups()
        row = int(row)
        return f"{col_abs}{col}{row_abs}{row + 1 if row >= at else row}"
    return REF_RE.sub(repl, formula)


FILL_ROWS = (C.ROW_FIRST, C.ROW_FIRST + 1, C.ROW_FIRST + 43, C.ROW_LAST - 1)


@pytest.mark.parametrize("row", FILL_ROWS)
def test_filling_a_row_down_reproduces_the_generated_formula(plan, row, wb):
    """The core property. If filling row N down gives exactly the formula the
    generator writes at row N+1, then a copied row is correct wherever it lands
    -- which is what makes "insert a row and copy a blank one in" work."""
    for col in GENERATED_COLS:
        filled = _fill_down(plan.cell(row=row, column=col).value)
        expected = plan.cell(row=row + 1, column=col).value
        assert filled == expected, (
            f"Plan {C.L(col)}: filling row {row} down does not match row "
            f"{row + 1}\n  got      {filled}\n  expected {expected}")


def test_no_task_formula_contains_its_own_row_number(plan):
    """The regression guard for the seven formulas that used to bake their own
    row number in. Row 113 is used because it collides with no layout constant,
    so any bare 113 left after stripping references is a real row literal."""
    row = 113
    for col in GENERATED_COLS:
        body = REF_RE.sub("", plan.cell(row=row, column=col).value)
        assert not re.search(rf"(?<!\d){row}(?!\d)", body), (
            f"Plan {C.L(col)}{row} hard-codes its own row number: {body}")


def test_inserting_a_row_keeps_every_range_aligned(plan):
    """End-to-end: simulate Excel inserting a row mid-table, then check the
    sheet is still internally uniform -- every row's formula is still exactly
    its neighbour's, filled down.

    This is what catches an endpoint that moves out of step. A range written to
    stop at the row above, say `$B$6:$B49`, is fill-safe but not insert-safe:
    Excel leaves it alone when the insert lands on its edge, so the row just
    below the new one would never see the row that was inserted -- exactly the
    row the user was adding.
    """
    at = C.ROW_FIRST + 43
    moved = {}
    for row in range(C.ROW_FIRST, C.ROW_LAST + 1):
        landing = row + 1 if row >= at else row
        for col in GENERATED_COLS:
            moved[(landing, col)] = _insert_row(
                plan.cell(row=row, column=col).value, at)

    # The inserted row is a blank row copied from the bottom of the sheet, so it
    # arrives already displaced by the insert and then shifted into position.
    for col in GENERATED_COLS:
        blank = _insert_row(plan.cell(row=C.ROW_LAST, column=col).value, at)
        moved[(at, col)] = _fill_down(blank, at - (C.ROW_LAST + 1))

    for row in range(C.ROW_FIRST, C.ROW_LAST + 1):
        for col in GENERATED_COLS:
            assert _fill_down(moved[(row, col)]) == moved[(row + 1, col)], (
                f"after inserting at row {at}, Plan {C.L(col)}{row} and "
                f"{C.L(col)}{row + 1} disagree\n"
                f"  {moved[(row, col)]}\n  {moved[(row + 1, col)]}")


def test_setup_summary_arrays_are_the_same_height(wb):
    """Every array in a Setup headline figure must be a Plan range spanning the
    same rows. When the helper columns lived on their own sheet these formulas
    mixed two sheets, and a row insert grew the Plan ranges but not the others
    -- every one of them then returned #VALUE!."""
    setup = wb[C.SH_SETUP]
    rng = re.compile(r"(?:'([^']+)'!)?\$([A-Z]{1,3})\$(\d+):\$([A-Z]{1,3})\$(\d+)")
    seen = 0
    for row in range(4, 9):
        formula = setup.cell(row=row, column=7).value
        for sheet, c1, r1, c2, r2 in rng.findall(formula):
            seen += 1
            assert (sheet, int(r1), int(r2)) == \
                (C.SH_PLAN, C.ROW_SPAN_FIRST, C.ROW_SPAN_LAST), \
                f"Setup G{row} reads {sheet}!{c1}{r1}:{c2}{r2}"
            assert c1 == c2, f"Setup G{row} reads a multi-column range"
    assert seen >= 10, f"only found {seen} ranges; the check is not exercising"


# ---------------------------------------------------------------------------
# Golden snapshot
# ---------------------------------------------------------------------------

GOLDEN = pathlib.Path(__file__).parent / "golden_first_row.txt"


def test_first_row_formulas_match_the_golden_snapshot(plan):
    """Pins the exact text of all 15 generated formulas.

    Everything else here checks a property; this checks the actual strings. It
    exists because a single wrong column letter produces a workbook that is
    structurally perfect and numerically wrong, and there is no evaluator to
    catch that -- so the review has to happen as a diff on this file.
    """
    expected = {}
    for line in GOLDEN.read_text().splitlines():
        if line and not line.startswith("#"):
            col, formula = line.split("\t", 1)
            expected[col] = formula

    actual = {C.L(col): plan.cell(row=C.ROW_FIRST, column=col).value
              for col in GENERATED_COLS}
    assert actual == expected, (
        "generated formulas differ from tests/golden_first_row.txt -- review "
        "the change, then regenerate with `make golden`")


# ---------------------------------------------------------------------------
# Circular reference guard
# ---------------------------------------------------------------------------

RANGE_RE = re.compile(
    r"(?:'([^']+)'!)?\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)")

_DYNAMIC_CALL = re.compile(r"(?:OFFSET|INDIRECT)\s*\(")


def _strip_dynamic(formula):
    """Remove OFFSET(...)/INDIRECT(...) calls, arguments and all.

    OFFSET and INDIRECT resolve to a cell at calculation time, so Excel does not
    build a static dependency on the enclosing range -- that is exactly why they
    are used in formulas.offset_by_row. Their arguments are therefore exempt.

    This counts parentheses rather than pattern-matching them: the arguments
    here nest several calls deep, and a regex that silently fails to match would
    leave the guard below switched off without failing anything.
    """
    out, i = [], 0
    while i < len(formula):
        m = _DYNAMIC_CALL.match(formula, i)
        if not m:
            out.append(formula[i])
            i += 1
            continue
        depth, j = 1, m.end()
        while j < len(formula) and depth:
            depth += {"(": 1, ")": -1}.get(formula[j], 0)
            j += 1
        i = j
    return "".join(out)


def _self_referencing_ranges(sheet_name, cell_ref, formula):
    """Ranges in `formula` that contain the cell the formula lives in."""
    col_letters = re.match(r"([A-Z]+)(\d+)", cell_ref)
    my_col, my_row = col_index(col_letters.group(1)), int(col_letters.group(2))
    body = _strip_dynamic(formula)

    hits = []
    for sheet, c1, r1, c2, r2 in RANGE_RE.findall(body):
        if sheet and sheet != sheet_name:
            continue
        if not sheet and sheet_name != C.SH_PLAN:
            continue
        lo_c, hi_c = sorted((col_index(c1), col_index(c2)))
        lo_r, hi_r = sorted((int(r1), int(r2)))
        if lo_c <= my_col <= hi_c and lo_r <= my_row <= hi_r:
            hits.append(f"{c1}{r1}:{c2}{r2}")
    return hits


def test_no_formula_references_a_range_containing_itself(wb):
    """Excel resolves dependencies at range level, so a formula in column K
    that reads the whole of column K is a circular reference even when the row
    it wants is a different one. This caught two real bugs during development."""
    ws = wb[C.SH_PLAN]
    offenders = []
    for row in ws.iter_rows():
        for cell in row:
            if not isinstance(cell.value, str) or not cell.value.startswith("="):
                continue
            hits = _self_referencing_ranges(C.SH_PLAN, cell.coordinate,
                                            cell.value)
            if hits:
                offenders.append(f"{C.SH_PLAN}!{cell.coordinate} -> {hits}")
    assert not offenders, "circular references:\n  " + "\n  ".join(offenders[:10])


ROLLUP_COLS = (C.COL_START, C.COL_FINISH, C.COL_DONE)


def test_rollups_are_bounded_to_their_own_subtree(plan):
    """Rollups must not reference a whole task-length column.

    Excel builds dependencies from every branch of an IF, at range level. A
    summary reading all 200 leaf starts would depend on every task's start,
    including tasks under other projects. Each rollup therefore uses an OFFSET
    window over its descendants only.
    """
    full_range = re.compile(rf"\$[A-Z]{{1,3}}\${C.ROW_SPAN_FIRST}:"
                            rf"\$[A-Z]{{1,3}}\${C.ROW_SPAN_LAST}")
    for row in (C.ROW_FIRST, C.ROW_FIRST + 7, C.ROW_LAST - 1):
        for col in ROLLUP_COLS:
            formula = plan.cell(row=row, column=col).value
            assert not full_range.search(formula), (
                f"Plan {C.L(col)}{row} spans the full task range; "
                f"it must window to its own subtree")


def test_offset_anchors_sit_outside_the_task_rows(plan):
    """An OFFSET anchor is a static reference. Anchoring inside the task rows
    would make a task depend on its neighbour, and "follows the row above" is
    the most common link in any plan."""
    anchor_re = re.compile(r"OFFSET\((?:'[^']+'!)?\$[A-Z]{1,3}\$(\d+)")
    for row in plan.iter_rows():
        for cell in row:
            if not isinstance(cell.value, str):
                continue
            for anchor_row in anchor_re.findall(cell.value):
                assert int(anchor_row) <= C.ROW_HEADER, (
                    f"{C.SH_PLAN}!{cell.coordinate} anchors OFFSET at row "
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
    span = f"${C.ROW_SPAN_FIRST}:$K${C.ROW_SPAN_LAST}"
    assert _self_referencing_ranges(C.SH_PLAN, "K8", f"=SUM($K{span})")
    assert not _self_referencing_ranges(
        C.SH_PLAN, "K8",
        f"=SUM($D${C.ROW_SPAN_FIRST}:$D${C.ROW_SPAN_LAST})")
    assert not _self_referencing_ranges(
        C.SH_PLAN, "K8",
        f"=OFFSET($K$5,3,0)+SUM($D${C.ROW_SPAN_FIRST}:$D${C.ROW_SPAN_LAST})")


def test_dynamic_stripper_handles_nested_calls():
    """The old regex version only tolerated one level of nesting inside an
    OFFSET, and the rollup windows are two deep. It did not fail -- it just
    stopped stripping, quietly disabling the guard above."""
    assert _strip_dynamic("OFFSET($A$5,ROW()-4,0,MAX(1,$B7),1)") == ""
    assert _strip_dynamic("1+OFFSET($A$5,MAX(1,MIN(2,ROW())),0)+2") == "1++2"
    assert _strip_dynamic("SUM($A$6:$A$9)") == "SUM($A$6:$A$9)"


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
    plan_ws = book[C.SH_PLAN]
    assert plan_ws.cell(row=C.ROW_FIRST, column=C.COL_NAME).value is None
