"""The compatibility linter is the thing standing between us and a workbook
that opens full of #NAME? on Excel 2016, so it gets tested directly."""

import pytest

from msproject_excel import lint


@pytest.mark.parametrize("formula", [
    'IF(A1="","",WORKDAY.INTL(B1,2,"0000011",Holidays))',
    "_xlfn.AGGREGATE(15,6,A1:A9/(B1:B9=1),1)",
    'LOOKUP(2,1/(A1:A9="x"),ROW(A1:A9))',
    "NETWORKDAYS.INTL(A1,B1,C1,D1)",
    'SUMPRODUCT((A1:A9="x")*B1:B9)',
    'TEXT(A1,"mmm yyyy")',
])
def test_accepts_excel_2016_functions(formula):
    assert lint.check(formula) == []


@pytest.mark.parametrize("formula,banned", [
    ("XLOOKUP(A1,B:B,C:C)", "XLOOKUP"),
    ("LET(x,1,x+1)", "LET"),
    ('TEXTJOIN(",",TRUE,A1:A9)', "TEXTJOIN"),
    ("MAXIFS(A1:A9,B1:B9,1)", "MAXIFS"),
    ("MINIFS(A1:A9,B1:B9,1)", "MINIFS"),
    ('IFS(A1=1,"a",A1=2,"b")', "IFS"),
    ("FILTER(A1:A9,B1:B9=1)", "FILTER"),
    ("SEQUENCE(10)", "SEQUENCE"),
    ('FILTERXML(A1,"//x")', "FILTERXML"),
])
def test_rejects_modern_functions(formula, banned):
    problems = lint.check(formula)
    assert problems, f"{banned} should have been rejected"
    assert banned in problems[0]


def test_rejects_unknown_function_even_when_prefixed():
    assert lint.check("_xlfn.SINGLE(A1)")


def test_requires_prefix_on_future_functions():
    """Writing AGGREGATE bare makes Excel report the workbook as corrupt and
    silently drop the formula -- the exact bug this check exists to prevent."""
    problems = lint.check("AGGREGATE(15,6,A1:A9,1)")
    assert problems and "_xlfn.AGGREGATE" in problems[0]
    assert lint.check("_xlfn.AGGREGATE(15,6,A1:A9,1)") == []


def test_rejects_prefix_on_base_spec_functions():
    """WORKDAY.INTL is as new as AGGREGATE but lives in the base file format;
    prefixing it would break just as badly in the other direction."""
    problems = lint.check("_xlfn.WORKDAY.INTL(A1,2)")
    assert problems and "must NOT carry" in problems[0]
    assert lint.check("WORKDAY.INTL(A1,2)") == []


def test_future_set_matches_the_file_format(capsys):
    """Cross-check lint.FUTURE against openpyxl's list of base-spec names.

    If a function is added to ALLOWED that the format considers "future", this
    fails rather than shipping a workbook Excel refuses to open.
    """
    from openpyxl.utils import FORMULAE

    for name in lint.ALLOWED:
        needs_prefix = name not in FORMULAE
        assert needs_prefix == (name in lint.FUTURE), (
            f"{name}: base-spec={not needs_prefix} but "
            f"listed in FUTURE={name in lint.FUTURE}")


def test_apply_future_prefixes_is_idempotent():
    once = lint.apply_future_prefixes("AGGREGATE(15,6,A1:A9,1)")
    assert once == "_xlfn.AGGREGATE(15,6,A1:A9,1)"
    assert lint.apply_future_prefixes(once) == once


def test_apply_future_prefixes_leaves_base_functions_alone():
    formula = "SUMPRODUCT(WORKDAY.INTL(A1,2)*B1:B9)"
    assert lint.apply_future_prefixes(formula) == formula


def test_rejects_unknown_function():
    problems = lint.check("TOTALLYMADEUP(A1)")
    assert any("allowlist" in p for p in problems)


def test_ignores_function_names_inside_string_literals():
    # "SORT" here is a task name, not a call -- the linter must not flag it.
    assert lint.check('IF(A1="SORT(x)","yes","no")') == []


def test_reports_location():
    problems = lint.check("XLOOKUP(A1,B:B,C:C)", where="Plan start r7")
    assert "Plan start r7" in problems[0]


def test_cli_audits_a_real_workbook(capsys):
    """`make lint` must audit the formulas the build actually produced.

    Running the module with -m loads it a second time as __main__, whose
    recorded list is separate from the one formulas.py writes into. That made
    the linter report success over zero formulas -- silent, and it would have
    passed forever.
    """
    assert lint.main() == 0
    out = capsys.readouterr().out
    count = int(out.split()[1])
    assert count > 1000, f"linter only saw {count} formulas"


def test_check_recorded_raises_on_bad_formula():
    lint.reset()
    lint.record("XLOOKUP(A1,B:B,C:C)", "somewhere")
    with pytest.raises(lint.CompatError):
        lint.check_recorded()
    lint.reset()
