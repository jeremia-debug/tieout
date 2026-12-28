"""Variance analysis: budget vs actual, and month over month.

Works on the entries v1 has already placed, so Actual is always the verified P&L.
Inside this module every amount is a profit effect (income positive, cost negative), as in
the rest of the engine. Variance objects show costs as positive numbers, the way people read
them, and carry the profit effect separately: that alone decides favourable or unfavourable.
"""

import calendar
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation

import openpyxl

from .mapping import clean, code_key, text_key
from .parser import ZERO
from .report import rupees

REVENUE, DIRECT, OPEX = "Revenue", "Direct Costs", "OpEx"
OTHER_INCOME, FINANCE, UNCLASSIFIED = "Other Income", "Finance Costs", "Unclassified"
PROFIT = "Profit"
COSTS = {DIRECT, OPEX, FINANCE}

BUDGET, MONTHLY = "Budget vs. Actual", "Month-over-Month"
BUDGET_COLUMNS = ["P&L Head", "Business Unit", "Budget"]
FAVORABLE, UNFAVORABLE, ON_TARGET = "Favorable", "Unfavorable", "On target"
DEFAULT_RUPEES, DEFAULT_PERCENT = Decimal(100_000), Decimal(5)
PAISA = Decimal("0.01")


class BudgetError(Exception):
    """The budget file cannot be read at all."""


class TieOutError(Exception):
    """The profit bridge does not reach the actual profit."""


# ---- What the comparisons are built from

@dataclass
class Base:
    """The P&L cut by head, business unit, ledger and month."""

    facts: dict        # (head, unit, code, "YYYY-MM") -> net
    categories: dict   # head -> category, in P&L order
    names: dict        # code -> ledger name
    units: list
    months: list
    partial: dict      # "YYYY-MM" -> the days covered, for months not covered in full
    blocked: list      # (ledger name, head, net per the ERP) left out of Actual


def category_of(main_head, head):
    """Classify a P&L head from its main head. Finance cost is split out of indirect expense."""
    text = main_head.lower()
    if "revenue" in text:
        return REVENUE
    if "direct" in text and "indirect" not in text:
        return DIRECT
    if "income" in text:
        return OTHER_INCOME
    if "expense" in text:
        return FINANCE if "finance" in head.lower() else OPEX
    return UNCLASSIFIED


def head_order(head):
    digits = head.split(".")[0].strip()
    return (int(digits) if digits.isdigit() else 999, head)


def partial_months(months, date_range):
    """{month: 'days 1 to 17 only'} for months the export does not cover from first day to last."""
    found = re.findall(r"(\d{2})/(\d{2})/(\d{4})", date_range)
    if len(found) != 2:
        return {}
    start, end = (date(int(y), int(m), int(d)) for d, m, y in found)
    partial = {}
    for month in months:
        year, number = map(int, month.split("-"))
        last = calendar.monthrange(year, number)[1]
        first_day = max(start, date(year, number, 1))
        last_day = min(end, date(year, number, last))
        if (first_day.day, last_day.day) != (1, last) or first_day > last_day:
            partial[month] = f"days {first_day.day} to {last_day.day} only"
    return partial


def summarise(pnl, date_range=""):
    """Cut a built P&L into facts. pnl is the v1 ProfitAndLoss."""
    ledgers = {code_key(r.ledger.code): r.ledger for r in pnl.rows}
    votes = defaultdict(Counter)
    for ledger in ledgers.values():
        votes[ledger.head][category_of(ledger.main_head, ledger.head)] += 1
    categories = {h: votes[h].most_common(1)[0][0] for h in sorted(votes, key=head_order)}

    facts = defaultdict(Decimal)
    for p in pnl.placed:
        facts[ledgers[p.code].head, p.unit, p.code, p.entry.date.strftime("%Y-%m")] += p.net
    months = sorted({key[3] for key in facts})
    return Base(dict(facts), categories, {code: ledger.name for code, ledger in ledgers.items()},
                list(pnl.unit_columns), months, partial_months(months, date_range),
                [(r.ledger.name, r.ledger.head, r.erp_net) for r in pnl.rows if r.status == "BLOCKED"])


def previous_month(month):
    year, number = map(int, month.split("-"))
    return f"{year - 1}-12" if number == 1 else f"{year}-{number - 1:02d}"


def month_name(month):
    year, number = month.split("-")
    return f"{calendar.month_abbr[int(number)]} {year}"


# ---- Budget file and Lock 4

@dataclass
class BudgetLine:
    row: int
    head: str
    unit: str
    raw: object
    problem: str = ""
    net: Decimal = ZERO


@dataclass
class Lock4:
    """Every budget line must land on a real P&L head and business unit."""

    lines: list

    @property
    def orphans(self):
        return [line for line in self.lines if line.problem]

    @property
    def mapped(self):
        return len(self.lines) - len(self.orphans)

    @property
    def passed(self):
        return bool(self.lines) and not self.orphans


def load_budget(source):
    """Read a budget workbook from a path or an open file. Returns unchecked BudgetLines."""
    try:
        book = openpyxl.load_workbook(source, read_only=True, data_only=True)
        rows = [list(r) for r in book.worksheets[0].iter_rows(values_only=True)]
        book.close()
    except PermissionError:
        raise
    except Exception as error:  # openpyxl raises many types for a file that is not a workbook
        raise BudgetError(f"The budget file could not be opened as an Excel workbook ({error})") from None
    header = [text_key(c) for c in rows[0]] if rows else []
    missing = [c for c in BUDGET_COLUMNS if text_key(c) not in header]
    if missing:
        raise BudgetError(f"The budget's first row must have these columns: {', '.join(BUDGET_COLUMNS)}. "
                          f"Missing: {', '.join(missing)}")
    places = [header.index(text_key(c)) for c in BUDGET_COLUMNS]
    lines = []
    for number, row in enumerate(rows[1:], 2):
        head, unit, raw = (row[p] if p < len(row) else None for p in places)
        if any(clean(v) for v in (head, unit, raw)):
            lines.append(BudgetLine(number, clean(head), clean(unit), raw))
    if not lines:
        raise BudgetError("The budget has no lines")
    return lines


def check_budget(lines, base):
    """Lock 4. Marks each line that cannot be used and says why; nothing is dropped quietly.
    Budgets are entered as positive numbers; a cost is turned into a profit effect here."""
    heads = {text_key(h): h for h in base.categories}
    units = {text_key(u): u for u in base.units}
    checked, seen = [], {}
    for line in lines:
        head, unit = heads.get(text_key(line.head)), units.get(text_key(line.unit))
        problem, value = "", ZERO
        try:
            value = Decimal(clean(line.raw).replace(",", "").replace("₹", "") or "0")
            if not value.is_finite():
                raise InvalidOperation
        except InvalidOperation:
            problem, value = f"'{clean(line.raw)}' is not an amount", ZERO
        if not head:
            problem = f"'{line.head}' is not a P&L head" if line.head else "No P&L head"
        elif not unit:
            problem = f"'{line.unit}' is not a business unit" if line.unit else "No business unit"
        elif not problem and (head, unit) in seen:
            problem = f"Repeats row {seen[head, unit]}"
        if not problem:
            seen[head, unit] = line.row
            if base.categories[head] in COSTS:
                value = -value
        checked.append(BudgetLine(line.row, head or line.head, unit or line.unit, line.raw, problem, value))
    return Lock4(checked)


def budget_template(base):
    """Rows for a blank budget: every head and unit that has actuals."""
    pairs = {(head, unit) for head, unit, _, _ in base.facts}
    return [[head, unit, None] for head in base.categories for unit in base.units if (head, unit) in pairs]


# ---- Comparisons

@dataclass
class Comparison:
    mode: str
    benchmark_name: str
    actual_name: str
    base: Base
    benchmark: dict          # (head, unit) -> net
    actual: dict
    month: str = ""          # the actual month, in month-over-month mode
    notes: list = field(default_factory=list)
    lock4: Lock4 | None = None


def cells(base, month=None):
    totals = defaultdict(Decimal)
    for (head, unit, _, when), net in base.facts.items():
        if month is None or when == month:
            totals[head, unit] += net
    return dict(totals)


def blocked_note(base):
    return [f"{name} is blocked as a duplicate, so its ₹{rupees(abs(net))} for the whole period is left out ({head})"
            for name, head, net in base.blocked]


def compare_budget(base, lock4):
    benchmark = {(line.head, line.unit): line.net for line in lock4.lines if not line.problem}
    return Comparison(BUDGET, "Budget", "Actual", base, benchmark, cells(base), lock4=lock4)


def compare_months(base, month):
    prior = previous_month(month)
    notes = [f"{month_name(m)} is a partial month: {base.partial[m]}" for m in (prior, month) if m in base.partial]
    if prior not in base.months:
        notes.append(f"There are no entries for {month_name(prior)}")
    return Comparison(MONTHLY, month_name(prior), month_name(month), base, cells(base, prior), cells(base, month),
                      month, notes)


# ---- Variances and the rules applied to them

@dataclass(frozen=True)
class Variance:
    label: str
    category: str
    benchmark: Decimal
    actual: Decimal

    @property
    def change(self):
        return self.actual - self.benchmark

    @property
    def effect(self):
        """The change in profit: spending more than the benchmark reduces it."""
        return -self.change if self.category in COSTS else self.change

    @property
    def percent(self):
        """None when there is no benchmark to divide by."""
        return self.change / abs(self.benchmark) * 100 if self.benchmark else None

    @property
    def direction(self):
        return FAVORABLE if self.effect > 0 else UNFAVORABLE if self.effect < 0 else ON_TARGET

    def material(self, amount=DEFAULT_RUPEES, percent=DEFAULT_PERCENT):
        """Both thresholds must be exceeded. With no benchmark the percentage is unlimited."""
        return abs(self.change) > amount and (self.percent is None or abs(self.percent) > percent)


def variance(label, category, benchmark, actual):
    """Build from profit effects, turning costs into positive amounts."""
    sign = -1 if category in COSTS else 1
    return Variance(label, category, benchmark * sign + ZERO, actual * sign + ZERO)


def percent_text(v, mode):
    if v.percent is not None:
        return f"{v.percent.quantize(Decimal('0.1'), ROUND_HALF_UP):+}%"
    if not v.actual:
        return "0.0%"
    return "Unbudgeted" if mode == BUDGET else "N/M"


def total(amounts, keep):
    return sum((net for key, net in amounts.items() if keep(*key)), ZERO)


def by_head(c, units=()):
    rows = []
    for head, category in c.base.categories.items():
        benchmark, actual = (total(side, lambda h, u: h == head and (not units or u in units))
                             for side in (c.benchmark, c.actual))
        if benchmark or actual:
            rows.append(variance(head, category, benchmark, actual))
    return rows


def by_unit(c, units=()):
    """Net profit by business unit."""
    rows = []
    for unit in c.base.units:
        if units and unit not in units:
            continue
        benchmark, actual = (total(side, lambda h, u: u == unit) for side in (c.benchmark, c.actual))
        if benchmark or actual:
            rows.append(variance(unit, PROFIT, benchmark, actual))
    return rows


def by_category(c, label, categories, units=(), kind=PROFIT):
    benchmark, actual = (total(side, lambda h, u: c.base.categories[h] in categories and (not units or u in units))
                         for side in (c.benchmark, c.actual))
    return variance(label, kind, benchmark, actual)


ALL = {REVENUE, DIRECT, OPEX, OTHER_INCOME, FINANCE, UNCLASSIFIED}


def margin(profit, revenue):
    """A fraction, or None when there is no revenue to divide by."""
    return profit / revenue if revenue > 0 else None


def bps(benchmark, actual):
    """Margin shift in basis points: 0.62 to 0.61 is -100."""
    if benchmark is None or actual is None:
        return None
    return ((actual - benchmark) * 10_000).quantize(Decimal(1), ROUND_HALF_UP)


@dataclass(frozen=True)
class Margin:
    benchmark: object
    actual: object

    @property
    def shift(self):
        return bps(self.benchmark, self.actual)


@dataclass(frozen=True)
class Kpis:
    revenue: Variance
    gross_profit: Variance
    gross_margin: Margin
    opex: Variance
    net_profit: Variance
    net_margin: Margin


def kpis(c, units=()):
    revenue = by_category(c, "Revenue", {REVENUE}, units, REVENUE)
    gross = by_category(c, "Gross Profit", {REVENUE, DIRECT}, units)
    net = by_category(c, "Net Profit", ALL, units)

    def of(profit):
        return Margin(margin(profit.benchmark, revenue.benchmark), margin(profit.actual, revenue.actual))

    return Kpis(revenue, gross, of(gross), by_category(c, "Total OpEx", {OPEX}, units, OPEX), net, of(net))


@dataclass(frozen=True)
class Step:
    label: str
    amount: Decimal
    measure: str  # "absolute", "relative" or "total"


BRIDGE = [("Revenue", {REVENUE}), ("Direct Costs", {DIRECT}), ("OpEx", {OPEX}),
          ("Other / Finance", {OTHER_INCOME, FINANCE, UNCLASSIFIED})]


def waterfall(c, units=()):
    """Benchmark profit to actual profit. Raises TieOutError unless it adds up to the paisa.

    Steps are the differences between running totals rounded to the paisa, so what is shown
    adds up exactly even when the ERP carries fractions of a paisa.
    """
    net = by_category(c, "Net Profit", ALL, units)
    running, shown = net.benchmark, net.benchmark.quantize(PAISA, ROUND_HALF_UP)
    steps = [Step(f"{c.benchmark_name} Profit", shown, "absolute")]
    for label, categories in BRIDGE:
        running += by_category(c, label, categories, units).effect
        level = running.quantize(PAISA, ROUND_HALF_UP)
        steps.append(Step(label, level - shown, "relative"))
        shown = level
    actual = net.actual.quantize(PAISA, ROUND_HALF_UP)
    steps.append(Step(f"{c.actual_name} Profit", actual, "total"))
    check_bridge(steps)
    return steps


def check_bridge(steps):
    reached = sum((s.amount for s in steps[:-1]), ZERO)
    if reached != steps[-1].amount:
        raise TieOutError(f"The profit bridge reaches {reached}, but actual profit is {steps[-1].amount}")


def drivers(c, units=(), count=5):
    """(favourable, unfavourable), largest profit effect first.

    Months are compared ledger by ledger. A budget has no ledgers, so it is compared by head
    and business unit.
    """
    if c.mode == MONTHLY:
        sides = [defaultdict(Decimal), defaultdict(Decimal)]
        for (head, unit, code, when), net in c.base.facts.items():
            if (not units or unit in units) and when in (previous_month(c.month), c.month):
                sides[when == c.month][head, code] += net
        rows = [variance(c.base.names[code], c.base.categories[head], sides[0][head, code], sides[1][head, code])
                for head, code in sorted(set(sides[0]) | set(sides[1]))]
    else:
        rows = [variance(f"{head} · {unit}", c.base.categories[head],
                         c.benchmark.get((head, unit), ZERO), c.actual.get((head, unit), ZERO))
                for head, unit in sorted(set(c.benchmark) | set(c.actual)) if not units or unit in units]
    good = sorted((r for r in rows if r.effect > 0), key=lambda r: -r.effect)[:count]
    bad = sorted((r for r in rows if r.effect < 0), key=lambda r: r.effect)[:count]
    return good, bad


@dataclass(frozen=True)
class MonthPoint:
    month: str
    revenue: Decimal
    net_profit: Decimal
    net_margin: object
    partial: str


def trend(base, units=()):
    points = []
    for month in base.months:
        revenue = profit = ZERO
        for (head, unit), net in cells(base, month).items():
            if not units or unit in units:
                profit += net
                revenue += net if base.categories[head] == REVENUE else ZERO
        points.append(MonthPoint(month, revenue, profit, margin(profit, revenue), base.partial.get(month, "")))
    return points
