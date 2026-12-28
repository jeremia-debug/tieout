"""Variance rules: signs, materiality, margins, Lock 4, months and the profit bridge."""

import io
from collections import Counter
from datetime import datetime
from decimal import Decimal as D

import openpyxl
import pytest

import generate_demo_data as demo
from engine import mapping, pipeline
from engine import variance as v
from engine.parser import load_all

CATEGORIES = {"1. Sales": v.REVENUE, "2. Direct": v.DIRECT, "3. Admin": v.OPEX, "4. Interest": v.FINANCE,
              "5. Other": v.OTHER_INCOME}


def base(facts, partial=None, blocked=()):
    """facts: {(head, unit, month): net profit effect}; each head has one ledger."""
    return v.Base({(h, u, f"L{h[0]}", m): D(str(n)) for (h, u, m), n in facts.items()}, CATEGORIES,
                  {f"L{h[0]}": f"Ledger {h[0]}" for h in CATEGORIES}, ["North", "South", "Unallocated"],
                  sorted({m for _, _, m in facts}), partial or {}, list(blocked))


def budget(*rows, header=v.BUDGET_COLUMNS):
    book = openpyxl.Workbook()
    for row in [header, *rows]:
        book.active.append(row)
    file = io.BytesIO()
    book.save(file)
    file.seek(0)
    return file


def lock4(b, *rows):
    return v.check_budget(v.load_budget(budget(*rows)), b)


@pytest.fixture
def year():
    return base({("1. Sales", "North", "2026-04"): 1000, ("1. Sales", "South", "2026-05"): 500,
                 ("2. Direct", "North", "2026-04"): -400, ("3. Admin", "North", "2026-05"): -200,
                 ("4. Interest", "South", "2026-05"): -50, ("5. Other", "South", "2026-05"): 20})


@pytest.fixture(scope="module")
def veltora(tmp_path_factory):
    root = tmp_path_factory.mktemp("demo")
    demo.generate(root / "exports", root / "mapping.xlsx", root / "budget.xlsx")
    run = pipeline.compute(load_all(root / "exports"), mapping.load(root / "mapping.xlsx"))
    b = v.summarise(run.pnl, run.date_range)
    return run, b, v.compare_budget(b, v.check_budget(v.load_budget(root / "budget.xlsx"), b))


@pytest.mark.parametrize("category, benchmark, actual, expected", [
    (v.REVENUE, 100, 120, v.FAVORABLE), (v.REVENUE, 100, 80, v.UNFAVORABLE),
    (v.OTHER_INCOME, 100, 120, v.FAVORABLE), (v.PROFIT, 100, 80, v.UNFAVORABLE), (v.PROFIT, -100, -80, v.FAVORABLE),
    (v.DIRECT, -100, -120, v.UNFAVORABLE), (v.OPEX, -100, -80, v.FAVORABLE), (v.FINANCE, -100, -120, v.UNFAVORABLE),
    (v.OPEX, -100, -100, v.ON_TARGET)])
def test_direction_depends_on_whether_the_line_is_income_or_cost(category, benchmark, actual, expected):
    assert v.variance("x", category, D(benchmark), D(actual)).direction == expected


def test_costs_read_as_positive_amounts():
    cost = v.variance("x", v.OPEX, D(-100), D(-120))
    assert (cost.benchmark, cost.actual, cost.change, cost.effect, cost.percent) == (100, 120, 20, -20, 20)


@pytest.mark.parametrize("benchmark, actual, material", [
    (1_000_000, 1_200_000, True),    # over both
    (10_000_000, 10_200_000, False),  # large amount, small percentage
    (1_000, 2_000, False),            # large percentage, small amount
    (2_000_000, 2_100_000, False),    # exactly on both thresholds is not a breach
    (0, 150_000, True), (0, 50_000, False)])
def test_material_needs_both_thresholds(benchmark, actual, material):
    assert v.variance("x", v.REVENUE, D(benchmark), D(actual)).material() is material


def test_materiality_thresholds_can_be_changed():
    line = v.variance("x", v.REVENUE, D(1000), D(1100))
    assert line.material(D(50), D(9)) and not line.material(D(50), D(11))


def test_no_benchmark_never_divides_by_zero():
    line = v.variance("x", v.OPEX, D(0), D(-500))
    assert line.percent is None and line.direction == v.UNFAVORABLE
    assert v.percent_text(line, v.BUDGET) == "Unbudgeted"
    assert v.percent_text(line, v.MONTHLY) == "N/M"
    assert v.percent_text(v.variance("x", v.OPEX, D(0), D(0)), v.BUDGET) == "0.0%"


def test_margin_shift_in_basis_points():
    assert v.bps(D("0.6200"), D("0.6118")) == -82
    assert v.bps(D("0.10"), D("0.10005")) == 1  # half a point rounds up
    assert v.bps(None, D("0.1")) is None
    assert v.margin(D(5), D(0)) is None


def test_gross_and_net_margin(year):
    lines = lock4(year, ["1. Sales", "North", 1000], ["2. Direct", "North", 300], ["3. Admin", "North", 100])
    k = v.kpis(v.compare_budget(year, lines))
    assert (k.gross_margin.benchmark, k.net_margin.benchmark) == (D("0.7"), D("0.6"))
    assert (k.gross_profit.actual, k.net_profit.actual, k.opex.actual) == (1100, 870, 200)
    assert (k.gross_margin.shift, k.net_margin.shift) == (333, -200)


def test_lock4_passes_when_every_line_maps(year):
    check = lock4(year, ["1. SALES ", "north", "1,000"], ["3. Admin", "South", 50])
    assert check.passed and check.mapped == 2
    assert v.compare_budget(year, check).benchmark == {("1. Sales", "North"): 1000, ("3. Admin", "South"): -50}


def test_lock4_surfaces_every_line_it_cannot_use(year):
    check = lock4(year, ["1. Sales", "North", 10], ["Marketing", "North", 20], ["1. Sales", "West", 30],
                  ["1. Sales", "North", 40], ["3. Admin", "South", "tbc"], [None, "South", 5])
    assert not check.passed and (check.mapped, len(check.lines)) == (1, 6)
    assert [(line.row, line.problem) for line in check.orphans] == [
        (3, "'Marketing' is not a P&L head"), (4, "'West' is not a business unit"), (5, "Repeats row 2"),
        (6, "'tbc' is not an amount"), (7, "No P&L head")]
    assert v.compare_budget(year, check).benchmark == {("1. Sales", "North"): 10}


def test_unreadable_budget_is_refused():
    with pytest.raises(v.BudgetError, match="Business Unit"):
        v.load_budget(budget(["1. Sales", 5], header=["P&L Head", "Budget"]))
    with pytest.raises(v.BudgetError, match="no lines"):
        v.load_budget(budget())
    with pytest.raises(v.BudgetError, match="opened"):
        v.load_budget(io.BytesIO(b"not a workbook"))


def test_months_are_compared_with_the_calendar_month_before():
    b = base({("1. Sales", "North", "2025-12"): 100, ("1. Sales", "North", "2026-01"): 130,
              ("3. Admin", "South", "2026-01"): -30})
    c = v.compare_months(b, "2026-01")
    assert (c.benchmark_name, c.actual_name) == ("Dec 2025", "Jan 2026")
    assert v.kpis(c).net_profit.change == 0
    assert v.kpis(c, ("North",)).net_profit.change == 30
    assert [p.revenue for p in v.trend(b)] == [100, 130]


def test_a_missing_prior_month_is_noted_not_hidden():
    c = v.compare_months(base({("1. Sales", "North", "2026-04"): 5, ("1. Sales", "North", "2026-06"): 9}), "2026-06")
    assert c.notes == ["There are no entries for May 2026"]
    assert v.kpis(c).revenue.percent is None


def test_partial_months_are_flagged():
    months = ["2026-04", "2026-07", "2026-08"]
    assert v.partial_months(months, "Date range 01/04/2026 to 17/08/2026") == {"2026-08": "days 1 to 17 only"}
    assert v.partial_months(months, "Date range 10/04/2026 to 31/08/2026") == {"2026-04": "days 10 to 30 only"}
    c = v.compare_months(base({("1. Sales", "North", "2026-08"): 1, ("1. Sales", "North", "2026-07"): 1},
                              {"2026-08": "days 1 to 17 only"}), "2026-08")
    assert c.notes == ["Aug 2026 is a partial month: days 1 to 17 only"]


def test_bridge_ties_out_for_every_unit(year):
    c = v.compare_budget(year, lock4(year, ["1. Sales", "North", 900], ["4. Interest", "South", 70]))
    steps = v.waterfall(c)
    assert [s.measure for s in steps] == ["absolute"] + ["relative"] * 4 + ["total"]
    assert [s.amount for s in steps] == [830, 600, -400, -200, 40, 870]
    for units in ((), ("North",), ("South",), ("North", "South")):
        steps = v.waterfall(c, units)
        assert sum(s.amount for s in steps[:-1]) == steps[-1].amount


def test_bridge_ties_out_with_fractions_of_a_paisa():
    b = base({("1. Sales", "North", "2026-04"): "10.0049", ("2. Direct", "North", "2026-04"): "-3.3349",
              ("3. Admin", "North", "2026-04"): "-1.1149", ("5. Other", "North", "2026-04"): "0.0049"})
    steps = v.waterfall(v.compare_budget(b, lock4(b, ["1. Sales", "North", "0.005"])))
    assert sum(s.amount for s in steps[:-1]) == steps[-1].amount == D("5.56")


def test_a_bridge_that_does_not_tie_out_is_refused():
    steps = [v.Step("Budget", D("100.00"), "absolute"), v.Step("Revenue", D("5.00"), "relative")]
    with pytest.raises(v.TieOutError):
        v.check_bridge(steps + [v.Step("Actual", D("105.01"), "total")])


def test_heads_are_classified_from_the_mapping():
    assert [v.category_of(*pair) for pair in [
        ("01. Revenue", "x"), ("02. Direct Expense", "07. Finance"), ("04. Indirect Expense", "13. Finance Cost"),
        ("04. Indirect Expense", "Travel"), ("05. Indirect Income", "x"), ("", "UNMAPPED")]] == [
        v.REVENUE, v.DIRECT, v.FINANCE, v.OPEX, v.OTHER_INCOME, v.UNCLASSIFIED]


def test_demo_actuals_are_the_verified_pnl(veltora):
    run, b, c = veltora
    assert v.kpis(c).net_profit.actual == run.profit == sum(m.net_profit for m in v.trend(b))
    assert {u.label: u.actual for u in v.by_unit(c)} == {u: n for u, n in pipeline.unit_totals(run.pnl) if n}
    assert v.blocked_note(b) and not b.partial and len(b.months) == 5
    dates = [p.entry.date for p in run.pnl.placed]
    assert all(isinstance(d, datetime) for d in dates) and set(Counter(d.month for d in dates)) == {4, 5, 6, 7, 8}


def test_demo_budget_tells_its_three_stories(veltora):
    _, _, c = veltora
    assert c.lock4.passed
    good, bad = v.drivers(c)
    assert good[0].label == "01. Rental and Service Income · Access Rental" and good[0].material()
    maintenance = next(d for d in bad if d.label == "05. Equipment Maintenance · Material Handling")
    assert maintenance.material() and maintenance.percent > 30
    k = v.kpis(c)
    assert -200 < k.gross_margin.shift < 0 and -200 < k.net_margin.shift < 0


def test_demo_months_tie_out_for_every_month_and_unit(veltora):
    _, b, _ = veltora
    for month in b.months[1:]:
        c = v.compare_months(b, month)
        for units in [(), *[(u,) for u in b.units]]:
            v.waterfall(c, units)  # raises TieOutError if it does not tie
        good, bad = v.drivers(c, count=1000)
        assert sum(d.effect for d in good + bad) == v.kpis(c).net_profit.change
