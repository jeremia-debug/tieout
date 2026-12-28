"""TieOut: Deterministic ERP-to-P&L Reconciliation. Local web app over engine/.

Run: py -m streamlit run app.py
All figures come from engine/. This file only loads, shows, filters and saves.
"""

import io
from decimal import Decimal
from pathlib import Path

import openpyxl
import pandas as pd
import streamlit as st

import charts
import ui
from engine import mapping, pipeline, variance
from engine.mapping import UNALLOCATED, clean
from engine.parser import ZERO, ParseError, load_all
from engine.pnl import NO_DIVISION, AllocationError
from engine.reconcile import THRESHOLD
from engine.report import EXCEPTION_COLUMNS, RECONCILIATION_COLUMNS, reconciliation_rows, rupees
from engine.variance import BUDGET, MONTHLY

ROOT = Path(__file__).parent
TITLE, SUBTITLE = "TieOut", "Deterministic ERP-to-P&L Reconciliation"
MY_DATA = (str(ROOT / "ledger export folder"), str(ROOT / "config" / "mapping.xlsx"))
DEMO_DATA = (str(ROOT / "demo_exports"), str(ROOT / "demo_mapping.xlsx"))  # made by generate_demo_data.py
MY_BUDGET, DEMO_BUDGET = ROOT / "config" / "budget.xlsx", ROOT / "demo_budget.xlsx"

STATUS_LABELS = {
    "MATCHED": "Matched", "ROUNDING": "Rounding", "MATERIAL": "Material gap", "BLOCKED": "Blocked",
    "NOT IN ERP": "Not in ERP P&L", "NO LEDGER FILE": "No ledger file",
}
STATUS_COLOURS = {
    "Matched": "#34D399", "Rounding": "#FBBF24", "Material gap": "#F87171", "Blocked": "#FBBF24",
    "Not in ERP P&L": "#F87171", "No ledger file": "#F87171",
}
# Engine status -> (step on the bridge, colour), in the order shown
BRIDGE_STEPS = {
    "MATERIAL": ("Material gaps", ui.CRIMSON), "BLOCKED": ("Blocked duplicates", ui.AMBER),
    "NOT IN ERP": ("Not in ERP P&L", ui.CRIMSON), "NO LEDGER FILE": ("No ledger file", ui.CRIMSON),
    "ROUNDING": ("Rounding", ui.AMBER),
}


def cached(**options):
    """st.cache_data in the app; nothing in load_all()'s worker processes, which also import this file."""
    return st.cache_data(**options) if __name__ == "__main__" else lambda function: function


# ---- Cached engine calls. The stamps change when a file changes, so stale results are never shown.

def stamp(path):
    info = path.stat()
    return path.name, info.st_size, info.st_mtime_ns


def folder_stamp(folder):
    return tuple(stamp(p) for p in sorted(Path(folder).glob("*.xlsx")) if not p.name.startswith("~$"))


@cached(show_spinner="Reading the export folder...", max_entries=2)
def load_exports(folder, files):
    return load_all(folder)


@cached(show_spinner="Reconciling and building the P&L...", max_entries=2)
def full_run(folder, files, map_path, map_stamp):
    return pipeline.compute(load_exports(folder, files), mapping.load(map_path))


def bridge_steps(run):
    """How each kind of gap moves profit from the ERP's figure to TieOut's."""
    paisa = Decimal("0.01")
    effects = {status: sum((r.credit_gap - r.debit_gap for r in run.results if r.status == status), ZERO).quantize(paisa)
               for status in BRIDGE_STEPS if status != "ROUNDING"}
    # ERP files can carry fractions of a paisa. Rounding takes what is left, so the steps shown always add up.
    effects["ROUNDING"] = run.profit.quantize(paisa) - run.erp_profit.quantize(paisa) - sum(effects.values())
    return [(*reversed(BRIDGE_STEPS[status]), effect) for status, effect in effects.items() if effect]


@cached(show_spinner=False, max_entries=2)
def overview(folder, files, map_path, map_stamp):
    """Everything the screens need except the vouchers, so that clicks stay fast."""
    run = full_run(folder, files, map_path, map_stamp)
    known = {label for label, _ in mapping.load(map_path).divisions.values()} | {NO_DIVISION}
    return {
        "summary": pipeline.summary(run),
        "bridge": bridge_steps(run),
        "period": run.date_range,
        "files": run.file_count,
        "entries": run.entry_count,
        "reconciliation": reconciliation_rows(run.results),
        "exceptions": pipeline.exception_rows(run),
        "pnl": pipeline.without_entries(run.pnl),
        "variance": variance.summarise(run.pnl, run.date_range),
        "new_divisions": [label for label, _ in run.pnl.division_columns if label not in known],
    }


@cached(show_spinner=False, max_entries=2)
def vouchers(*key):
    return pd.DataFrame(pipeline.trace_rows(full_run(*key)), columns=pipeline.TRACE_COLUMNS)


@cached(show_spinner=False, max_entries=2)
def workbook_bytes(*key):
    buffer = io.BytesIO()
    pipeline.workbook(full_run(*key)).save(buffer)
    return buffer.getvalue()


# ---- Display helpers

def money(value):
    return "" if pd.isna(value) or abs(value) < 0.005 else rupees(value)


def rs(value):
    return f"{'-' if value < 0 else ''}₹{rupees(abs(value))}"


def counted(number, noun):
    return f"{number:,} {noun if number == 1 else noun + 's'}"


def styled(frame, columns, total_row=False):
    """Indian digit grouping and red negatives; the cells stay numeric, so sorting still works."""
    columns = [c for c in columns if c in frame.columns]
    style = (frame.style.format(money, subset=columns)
             .map(lambda v: ui.NEGATIVE if pd.notna(v) and v <= -0.005 else "", subset=columns))
    if "Status" in frame.columns:
        style = style.map(lambda v: f"color: {STATUS_COLOURS.get(v, '')}", subset=["Status"])
    return style.map(lambda v: ui.TOTAL_ROW, subset=pd.IndexSlice[[frame.index[-1]], :]) if total_row else style


def with_total(frame, label_column, label, amounts):
    """Add a bold closing row that sums the rows shown."""
    total = {c: "" for c in frame.columns} | {c: frame[c].sum() for c in amounts} | {label_column: label}
    return pd.concat([frame, pd.DataFrame([total])], ignore_index=True)


def issues(data):
    """Short phrases for the status pill. A repeated ledger with no entries needs no action."""
    kinds = pd.Series([row[0] for row in data["exceptions"]], dtype=str).value_counts()
    names = {"Material gap": "material gap", "Blocked": "blocked duplicate", "Not in erp": "ledger not in ERP",
             "No ledger file": "missing ledger", "Ledger not mapped": "unmapped ledger",
             "Untagged entry": "untagged voucher", "Unassigned division": "unassigned voucher",
             "Confirm mapping": "mapping to confirm", "File control": "file check", "Ledger control": "ledger check"}
    return [counted(kinds[kind], name) for kind, name in names.items() if kind in kinds]


def control_room(data):
    s = data["summary"]
    material = [row[1] for row in data["reconciliation"] if row[2] == "MATERIAL"]
    entries = f"{s['unallocated'][0]} {'entry' if s['unallocated'][0] == 1 else 'entries'}"
    st.html(ui.cards([
        (ui.EMERALD, "Ledgers matched", f"{s['matched']} / {s['ledgers']}", f"{s['matched'] / s['ledgers']:.1%}",
         "Exact to the paisa"),
        (ui.CRIMSON, "Material gaps", rs(s["material"][1]), counted(s["material"][0], "ledger"),
         ", ".join(material[:2]) + (" and more" if len(material) > 2 else "") or f"None over ₹{THRESHOLD}"),
        (ui.AMBER, "Rounding diffs", rs(s["rounding"][1]), counted(s["rounding"][0], "ledger"),
         f"Differences of ₹{THRESHOLD} or less"),
        (ui.VIOLET, "Unallocated amount", rs(s["unallocated"][1]), entries, "Net of vouchers with no business unit"),
    ]))
    if s["stopped"]:
        st.error(f"{counted(s['stopped'], 'ledger')} blocked, missing a file or missing from the ERP P&L, so the "
                 "profit is incomplete. See the exceptions.")

    exceptions = pd.DataFrame(data["exceptions"], columns=EXCEPTION_COLUMNS)
    checks = exceptions["Type"].isin(["File control", "Ledger control"]).sum()
    gaps = s["material"][0] + s["stopped"]
    st.html(ui.bridge(
        ("ERP net profit", rs(s["erp_profit"])),
        [(colour, label, ("+" if amount > 0 else "") + rs(amount)) for colour, label, amount in data["bridge"]],
        ("Adjusted TieOut net profit", rs(s["profit"])),
        [(ui.AMBER if checks else ui.EMERALD, "Lock 1, parser totals", f"{checks} to check" if checks else "verified"),
         (ui.EMERALD, "Lock 2, allocation", "verified"),
         (ui.CRIMSON if gaps else ui.EMERALD, "Lock 3, ERP bridge", counted(gaps, "open gap") if gaps else "verified")]))

    st.subheader("Exceptions to act on", anchor=False)
    kinds = list(dict.fromkeys(exceptions["Type"]))
    chosen = st.pills("Type", kinds, selection_mode="multi", key="exception_types",
                      format_func=lambda k: f"{ui.PILLS[k][0]} ({(exceptions['Type'] == k).sum()})")
    if chosen:
        exceptions = exceptions[exceptions["Type"].isin(chosen)]
    if exceptions.empty:
        st.success("Nothing to act on.")
    else:
        st.html(ui.exceptions([{
            "kind": r["Type"], "ledger": r["Ledger"], "code": r["Code"], "debit": money(r["Debit"]),
            "credit": money(r["Credit"]), "voucher": r["Voucher"], "note": r["Note"][:1].upper() + r["Note"][1:], "action": r["Action"],
            "file": f"{r['File']}, row {r['Row']}" if r["File"] and r["Row"] != "" else r["File"],
        } for r in exceptions.to_dict("records")]))

    st.subheader("Reconciliation: ledger files against the ERP P&L", anchor=False)
    frame = pd.DataFrame(data["reconciliation"], columns=RECONCILIATION_COLUMNS)
    frame["Status"] = frame["Status"].map(STATUS_LABELS)
    statuses = list(dict.fromkeys(frame["Status"]))
    chosen = st.pills("Status", statuses, selection_mode="multi", key="statuses",
                      format_func=lambda k: f"{k} ({(frame['Status'] == k).sum()})")
    if chosen:
        frame = frame[frame["Status"].isin(chosen)]
    amounts = [c for c in RECONCILIATION_COLUMNS if "debit" in c.lower() or "credit" in c.lower()]
    frame = with_total(frame, "Ledger", "Total", amounts)
    st.dataframe(styled(frame, amounts, total_row=True), hide_index=True, width="stretch", height=460,
                 column_config={"Ledger": st.column_config.Column(width=240)}
                 | {c: st.column_config.NumberColumn(width=130) for c in amounts})


def latest_pick(table, view, selection):
    """The row clicked last. A ticked row and a clicked cell can both be selected at once."""
    row = selection.rows[0] if selection.rows else None
    cell = tuple(selection.cells[0]) if selection.cells else None
    old_view, old_row, old_cell, pick = st.session_state.get(f"pick-{table}", (None, None, None, None))
    if view != old_view:
        old_row = old_cell = pick = None
    if cell is not None and cell != old_cell:
        pick = cell[0]
    elif row is not None and row != old_row:
        pick = row
    elif pick is None or (row, cell) != (old_row, old_cell):
        pick = cell[0] if cell is not None else row
    st.session_state[f"pick-{table}"] = (view, row, cell, pick)
    return pick


def explorer(data, key):
    pnl = data["pnl"]
    left, middle, right = st.columns([1.2, 3, 1.6], vertical_alignment="bottom")
    by_head = left.segmented_control("Rows", ["Ledgers", "Heads"], default="Ledgers", key="rows") == "Heads"
    units = middle.multiselect("Business Unit", pnl.unit_columns, placeholder="All business units", key="units")
    with right:
        divisions = st.toggle("Show divisions", key="divisions")
        active = st.toggle("Hide rows with no amounts", value=True, key="active")

    columns, rows = pipeline.pnl_view(pnl, by_head, tuple(units), divisions)
    frame = pd.DataFrame(rows, columns=columns)
    names = [c for c in ("Management Head", "Ledger", "Code") if c in columns]
    amounts = [c for c in columns if c not in names]
    if active:
        frame = frame[(frame[amounts].abs() >= 0.005).any(axis=1)].reset_index(drop=True)

    totals = dict(pipeline.unit_totals(pnl))
    s = data["summary"]
    if units:
        st.html(ui.net_line([(f"Net for {', '.join(units)}", rs(sum(totals[u] for u in units)))]))
    else:
        st.html(ui.net_line([("TieOut net profit, from the ledger files", rs(s["profit"])),
                             ("ERP net profit, from the P&L lines", rs(s["erp_profit"]))]))
    st.caption("Net is credits less debits. Validation is the ledger files less the ERP P&L. "
               "Click any row to see its vouchers.")
    frame = with_total(frame, "Management Head" if by_head else "Ledger",
                       "Net for selection" if units else "Net Profit", amounts)

    total_column = "Selected total" if units else "Ledger Total"
    # The key changes with the view, so an old selection can never point at a different row.
    view = f"pnl-{by_head}-{'|'.join(units)}-{divisions}-{active}-{hash(key)}"
    event = st.dataframe(styled(frame, amounts, total_row=True), hide_index=True, width="stretch", height=min(480, 38 + 35 * len(frame)), key=view,
                         on_select="rerun", selection_mode=["single-row", "single-cell"],
                         column_config={names[-1] if by_head else "Ledger": st.column_config.Column(pinned=True, width=240),
                                        "Validation": st.column_config.NumberColumn(width=125)})
    chosen = latest_pick("pnl", view, event.selection)
    if chosen is None:
        return

    if chosen == len(frame) - 1:
        st.info("Click a ledger or head above the total to see its vouchers.")
        return
    picked = frame.iloc[chosen]
    entries = vouchers(*key)
    found = entries[entries["Management Head"] == picked["Management Head"]] if by_head \
        else entries[entries["Code"] == picked["Code"]]
    if units:
        found = found[found["Business Unit"].isin(units)]
    title = picked["Management Head"] if by_head else f"{picked['Ledger']} ({picked['Code']})"
    if found.empty:
        blocked = {row[0] for row in data["reconciliation"] if row[2] == "BLOCKED"}
        if not by_head and picked["Code"] in blocked:
            st.error(f"{title} is blocked: it has entries in more than one file, so none are counted. "
                     "Remove one of the files, then refresh.")
        else:
            st.info(f"{title} has no entries in this period.")
        return

    voucher_panel(title, found, picked[total_column], show_ledger=by_head)


def voucher_panel(title, found, expected, show_ledger):
    """The entries behind a figure, with a check that they add up to it."""
    ties = abs(found["Net"].sum() - expected) < 0.05
    order = ["Date", "Voucher", "Account", "Debit", "Credit", "Net", "Business Unit", "Division - Sub-Division",
             "Voucher type", "Document no.", "File", "Row"]
    with st.container(key="drill"):
        st.html(ui.drill_header(title, f"{len(found):,} voucher {'entry' if len(found) == 1 else 'entries'}, "
                                f"net {rs(expected)}", ties))
        st.dataframe(styled(found[["Ledger"] + order if show_ledger else order], ["Debit", "Credit", "Net"]),
                     hide_index=True, width="stretch", height=min(420, 38 + 35 * len(found)),
                     column_config={"Date": st.column_config.DateColumn(format="DD/MM/YYYY")}
                     | {c: st.column_config.NumberColumn(width=125) for c in ("Debit", "Credit", "Net")})


PILL_COLOURS = {"Material · Favorable": "#065F46", "Material · Unfavorable": "#7F1D1D", "Not material": "#27344D"}
BADGES = {variance.FAVORABLE: "Fav", variance.UNFAVORABLE: "Unfav", variance.ON_TARGET: variance.ON_TARGET}


def tone(direction):
    return {variance.FAVORABLE: ui.EMERALD, variance.UNFAVORABLE: ui.CRIMSON}.get(direction, ui.SLATE)


def signed(value):
    return ("+" if value > 0 else "") + rs(value)


def budget_source(demo, base):
    """The budget file to use, or None after explaining how to add one."""
    if demo:
        return DEMO_BUDGET if DEMO_BUDGET.is_file() else None
    with st.expander("Budget file", expanded=not MY_BUDGET.is_file()):
        st.caption("One row per P&L head and business unit, for the same dates as the exports. Enter costs as positive "
                   "numbers. An uploaded file is used for this session only; to keep one, save it as config/budget.xlsx.")
        left, right = st.columns([3, 1], vertical_alignment="bottom")
        uploaded = left.file_uploader("Upload budget.xlsx", type="xlsx", key="budget_file")
        right.download_button("Blank template", data=lambda: template_bytes(base), file_name="budget.xlsx",
                              icon=":material/download:", on_click="ignore", width="stretch")
    return uploaded or (MY_BUDGET if MY_BUDGET.is_file() else None)


def template_bytes(base):
    book = openpyxl.Workbook()
    for row in [variance.BUDGET_COLUMNS, *variance.budget_template(base)]:
        book.active.append(row)
    for letter, width in (("A", 44), ("B", 22), ("C", 16)):
        book.active.column_dimensions[letter].width = width
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def kpi_cards(c, units):
    k = variance.kpis(c, units)

    def amount(v, label):
        return (tone(v.direction), label, BADGES[v.direction], rs(v.actual), f"{c.benchmark_name} {rs(v.benchmark)}",
                [signed(v.change), variance.percent_text(v, c.mode)], [])

    def share(value):
        return "N/M" if value is None else f"{value:.1%}"

    shift = k.gross_margin.shift
    direction = "N/M" if shift is None else (variance.FAVORABLE if shift > 0 else variance.UNFAVORABLE if shift < 0
                                             else variance.ON_TARGET)
    gross = (tone(direction), "Gross margin", BADGES.get(direction, direction), share(k.gross_margin.actual),
             f"{c.benchmark_name} {share(k.gross_margin.benchmark)}", ["N/M" if shift is None else f"{shift:+} bps"],
             ["Gross profit", signed(k.gross_profit.change), variance.percent_text(k.gross_profit, c.mode)])
    return ui.kpis([amount(k.revenue, "Revenue"), gross, amount(k.opex, "Total OpEx"), amount(k.net_profit, "Net profit")])


@st.fragment  # its controls redraw this tab only
def variance_tab(data, key, demo):
    base = data["variance"]
    mode_col, detail_col, unit_col, rupee_col, percent_col = st.columns([2.7, 1.3, 1.25, 1.2, 1.05],
                                                                        vertical_alignment="bottom")
    mode = mode_col.segmented_control("Compare", [BUDGET, MONTHLY], default=BUDGET, required=True, key="variance_mode")
    unit = unit_col.selectbox("Business Unit", ["All BUs", *base.units], key="variance_unit")
    steps = [0, 25_000, 50_000, 100_000, 200_000, 500_000, 1_000_000, 2_500_000]
    floor = rupee_col.select_slider("Material above (₹)", steps, value=int(variance.DEFAULT_RUPEES),
                                    format_func=lambda v: charts.compact(v).replace(".00", ""), key="variance_rupees")
    percent = percent_col.slider("and above (%)", 0, 25, int(variance.DEFAULT_PERCENT), key="variance_percent")
    units = () if unit == "All BUs" else (unit,)

    if mode == MONTHLY:
        choices = base.months[1:]
        if not choices:
            st.info("The exports cover a single month, so there is nothing to compare it with.")
            return
        whole = [m for m in choices if m not in base.partial]
        month = detail_col.selectbox("Month", choices, index=choices.index((whole or choices)[-1]),
                                     format_func=variance.month_name, key=f"variance_month-{demo}")
        c = variance.compare_months(base, month)
    else:
        source = budget_source(demo, base)
        if source is None:
            st.info("Add a budget to compare with, or switch to Month-over-Month.")
            return
        try:
            c = variance.compare_budget(base, variance.check_budget(variance.load_budget(source), base))
        except variance.BudgetError as error:
            st.error(str(error))
            return
        except PermissionError:
            st.error("Close the budget file in Excel, then refresh.")
            return
        lock = c.lock4
        detail_col.html('<div class="label" style="margin-bottom:.5rem">Budget check</div>' + ui.tag(
            f"Lock 4 · {lock.mapped}/{len(lock.lines)} lines" + ("" if lock.passed else " mapped"),
            ui.EMERALD if lock.passed else ui.CRIMSON))
        if not lock.passed:
            st.error(f"{counted(len(lock.orphans), 'budget line')} could not be placed, so the budget below is incomplete. "
                     "Fix them in the budget file.")
            st.html(ui.orphans([(o.row, o.head, o.unit, clean(o.raw), o.problem) for o in lock.orphans]))
    for note in c.notes + variance.blocked_note(base):
        st.warning(note, icon=":material/info:")

    st.html(kpi_cards(c, units))
    left, right = st.columns(2)
    quiet = {"displayModeBar": False}
    with left, st.container(key="chart-bridge", height="stretch"):
        st.html(ui.chart_title(f"Profit bridge: {c.benchmark_name} to {c.actual_name}",
                               "Green steps add to profit, red steps reduce it"))
        st.plotly_chart(charts.waterfall(variance.waterfall(c, units), rs), theme=None, config=quiet, key="fig-bridge")
    with right, st.container(key="chart-trend", height="stretch"):
        starred = ". * marks a partial month" if base.partial else ""
        st.html(ui.chart_title("Monthly revenue and net margin", f"Bars: revenue. Line: net margin %{starred}"))
        st.plotly_chart(charts.trend(variance.trend(base, units), rs), theme=None, config=quiet, key="fig-trend")
    left, right = st.columns(2)
    with left, st.container(key="chart-units", height="stretch"):
        st.html(ui.chart_title("Net profit variance by business unit", f"{c.actual_name} against {c.benchmark_name}"))
        rows = variance.by_unit(c, units)
        if rows:
            st.plotly_chart(charts.units(rows, rs), theme=None, config=quiet, key="fig-units")
    with right, st.container(key="chart-drivers", height="stretch"):
        good, bad = variance.drivers(c, units)
        largest = max([abs(d.effect) for d in good + bad], default=1)
        st.html(ui.chart_title("Top drivers", "By ledger, effect on profit" if mode == MONTHLY
                               else "By head and business unit, effect on profit"))
        st.html(ui.drivers([(colour, f"Top {name}", [(d.label, charts.compact(d.effect, sign=True),
                                                     float(abs(d.effect) / largest * 100)) for d in found])
                            for colour, name, found in ((ui.EMERALD, "favorable", good), (ui.CRIMSON, "unfavorable", bad))]))

    variance_table(c, units, unit, Decimal(floor), Decimal(percent), key)


def variance_table(c, units, unit, floor, percent, key):
    st.subheader("Variance by P&L head", anchor=False)
    st.caption(f"Costs are shown as positive amounts. Material means a change of more than {rs(floor)} and more than "
               f"{percent}%. Click a row to see its vouchers.")
    lines = variance.by_head(c, units)
    shown = [*lines, variance.kpis(c, units).net_profit]
    frame = pd.DataFrame({
        "P&L Head": [v.label for v in shown],
        c.benchmark_name: [float(v.benchmark) for v in shown],
        c.actual_name: [float(v.actual) for v in shown],
        "Var ₹": [float(v.change) for v in shown],
        "Var %": [variance.percent_text(v, c.mode) for v in shown],
        "Status": [[f"Material · {v.direction}" if v.material(floor, percent) else "Not material"] for v in shown]})
    amounts = [c.benchmark_name, c.actual_name]
    colours = {variance.FAVORABLE: "color: #34D399", variance.UNFAVORABLE: "color: #F87171"}
    style = (frame.style.format(money, subset=amounts)
             .format(lambda x: ("+" if x > 0 else "") + money(x), subset=["Var ₹"])
             .map(lambda x: ui.TOTAL_ROW, subset=pd.IndexSlice[[len(lines)], :])
             .apply(lambda column: [colours.get(v.direction, "") for v in shown], subset=["Var ₹"])
             .apply(lambda column: [colours.get(v.direction, "") for v in shown], subset=["Var %"]))
    view = f"variance-{c.mode}-{c.month}-{unit}-{hash(key)}"
    right = {"width": 128}
    event = st.dataframe(
        style, hide_index=True, width="stretch", height=38 + 35 * len(frame), key=view, on_select="rerun",
        selection_mode=["single-row", "single-cell"],
        column_config={"P&L Head": st.column_config.Column(width=230),
                       **{name: st.column_config.NumberColumn(**right) for name in [*amounts, "Var ₹"]},
                       "Var %": st.column_config.TextColumn(width=85, alignment="right"),
                       "Status": st.column_config.MultiselectColumn(
                           width=170, options=list(PILL_COLOURS), color=list(PILL_COLOURS.values()))})
    chosen = latest_pick("variance", view, event.selection)
    if chosen is None:
        return
    if chosen >= len(lines):
        st.info("Click a head above the total to see its vouchers.")
        return
    head = lines[chosen].label
    entries = vouchers(*key)
    found = entries[entries["Management Head"] == head]
    if units:
        found = found[found["Business Unit"].isin(units)]
    if c.month:
        found = found[found["Date"].dt.strftime("%Y-%m") == c.month]
    title = " · ".join([head, unit, c.actual_name if c.month else "whole period"])
    if found.empty:
        st.info(f"{title}: no entries.")
        return
    expected = variance.total(c.actual, lambda h, u: h == head and (not units or u in units))
    voucher_panel(title, found, float(expected), show_ledger=True)


def mapping_editor(data, path):
    st.caption(f"Changes are saved to {path.name}, and the last version is kept as {path.stem}_previous.xlsx. "
               "Set a suggested row's status to Confirmed once you have checked it.")
    maps = mapping.load(path)
    ledgers, divisions = mapping.editable(maps, data["pnl"].new_ledgers, data["new_divisions"])
    version = str(stamp(path))  # a saved file starts the tables afresh

    ledger_frame = pd.DataFrame(ledgers, columns=mapping.LEDGER_COLUMNS)
    division_frame = pd.DataFrame(divisions, columns=mapping.DIVISION_COLUMNS)

    def options(frame, column, *extra):
        return sorted({v for v in [*frame[column], *extra] if v})

    st.subheader("Ledgers to heads", anchor=False)
    new_head = st.text_input("Add a new head to the list (optional)", key="new_head").strip()
    attention = ledger_frame["Status"].isin([mapping.NEW, mapping.SUGGESTED])
    if attention.any():
        st.warning(f"{attention.sum()} ledgers need a head or a confirmation. They are listed first.")
    ledger_frame = pd.concat([ledger_frame[attention], ledger_frame[~attention]], ignore_index=True)
    select = st.column_config.SelectboxColumn
    ledger_edit = st.data_editor(
        ledger_frame, hide_index=True, width="stretch", height=380, disabled=["Code", "Ledger"],
        column_order=["Code", "Ledger", "Management Head", "Status", "Main Head", "Parent Account"],
        key=f"ledgers-{version}-{len(ledger_frame)}",
        column_config={
            "Main Head": select(options=options(ledger_frame, "Main Head")),
            "Parent Account": select(options=options(ledger_frame, "Parent Account")),
            "Management Head": select(options=options(ledger_frame, "Management Head", new_head)),
            "Status": select(options=options(ledger_frame, "Status", mapping.CONFIRMED), required=True),
        })

    left, right = st.columns([2.4, 1])
    with left:
        st.subheader("Divisions to business units", anchor=False)
        waiting = division_frame["Business Unit"] == UNALLOCATED
        if waiting.any():
            st.warning(f"{waiting.sum()} divisions have no business unit. They are listed first.")
        division_frame = pd.concat([division_frame[waiting], division_frame[~waiting]], ignore_index=True)
        division_edit = st.data_editor(
            division_frame, hide_index=True, width="stretch", height=380, disabled=["Division - Sub-Division"],
            key=f"divisions-{version}-{len(division_frame)}",
            column_config={
                "Business Unit": select(options=[*maps.units, UNALLOCATED], required=True),
                "Status": select(options=options(division_frame, "Status", mapping.CONFIRMED), required=True),
            })
    with right:
        st.subheader("Business units", anchor=False)
        st.caption("Save a new unit here first; it can then be assigned.")
        unit_edit = st.data_editor(pd.DataFrame({"Business Unit": maps.units}), hide_index=True, width="stretch",
                                   num_rows="dynamic", key=f"units-{version}")

    if st.button("Save and re-run", type="primary", icon=":material/save:"):
        try:
            mapping.save(path, ledger_edit.fillna("").values.tolist(), division_edit.fillna("").values.tolist(),
                         unit_edit["Business Unit"].fillna("").tolist())
        except mapping.MappingError as error:
            st.error(f"Not saved. {error}")
        except PermissionError:
            st.error(f"Not saved. Close {path.name} in Excel, then try again.")
        else:
            st.session_state["notice"] = "Mapping saved and the P&L re-run."
            st.rerun()  # the mapping's new stamp makes every figure recalculate


def export(key):
    st.markdown("The full workbook: **Main P&L**, **Reconciliation**, **Exceptions**, **Trace Detail** and, "
                "when your GSheet is in the folder, **GSheet Diff**.")
    st.download_button("Download TieOut_PnL.xlsx", data=lambda: workbook_bytes(*key),
                       file_name="TieOut_PnL.xlsx", type="primary", icon=":material/download:",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", on_click="ignore")
    st.caption("The first download after a refresh takes about 20 seconds to prepare. It holds company figures, "
               "so share it with care.")


def short(path):
    """Paths inside the project are shown without the folders above it."""
    path = Path(path)
    return str(path.relative_to(ROOT)) if path.is_relative_to(ROOT) else str(path)


def full(typed):
    return str(ROOT / typed.strip().strip('"'))  # an absolute path stays as it is


def use(source):
    st.session_state["source"] = source


def main():
    st.set_page_config(page_title=f"{TITLE} | {SUBTITLE}", page_icon=":material/balance:", layout="wide")
    st.html(ui.STYLE)
    top = st.container()  # filled once the figures are known, for the status

    # Without real exports (a fresh copy of the project), start on the demo.
    folder, map_path = st.session_state.get("source", MY_DATA if Path(MY_DATA[0]).is_dir() else DEMO_DATA)
    with st.sidebar:
        with st.form("source_form", border=False):
            typed_folder = st.text_input("Export folder", short(folder))
            typed_mapping = st.text_input("Mapping file", short(map_path))
            if st.form_submit_button("Run / Refresh", type="primary", width="stretch"):
                folder, map_path = full(typed_folder), full(typed_mapping)
                use((folder, map_path))
                st.cache_data.clear()
        other, label = (MY_DATA, "Switch to my data") if folder == DEMO_DATA[0] else (DEMO_DATA, "Switch to demo data")
        if Path(other[0]).is_dir():
            st.button(label, on_click=use, args=(other,), width="stretch")

    if not Path(folder).is_dir():
        st.error(f"Folder not found: {short(folder)}")
        st.stop()
    if not Path(map_path).is_file():
        st.error(f"Mapping file not found: {short(map_path)}")
        st.stop()
    try:
        key = (folder, folder_stamp(folder), map_path, stamp(Path(map_path)))
        data = overview(*key)
    except (ParseError, mapping.MappingError, AllocationError) as error:
        st.error(f"Stopped: {error}")
        st.stop()
    except PermissionError as error:
        st.error(f"Close this file in Excel, then refresh: {error.filename}")
        st.stop()

    demo = folder == DEMO_DATA[0]
    top.html(ui.header(TITLE, SUBTITLE, "Demo: Veltora" if demo else "Live Data", demo, issues(data)))
    with st.sidebar:
        st.html(ui.sidebar_facts([("Period", data["period"].removeprefix("Date range ")),
                                  ("Read", f"{data['files']} ledger files, {data['entries']:,} entries")],
                                 "Lock 2 verified: every ledger equals its business units plus Unallocated"))

    if "notice" in st.session_state:
        st.toast(st.session_state.pop("notice"), icon="✅")
    control, explore, edit, download, vary = st.tabs(
        ["Control Room", "P&L Explorer", "Mapping Editor", "Export", "Variance & FP&A"])
    with control:
        control_room(data)
    with explore:
        explorer(data, key)
    with edit:
        mapping_editor(data, Path(map_path))
    with download:
        export(key)
    with vary:
        variance_tab(data, key, demo)


# The guard matters: load_all() starts worker processes, which import this file on Windows.
if __name__ == "__main__":
    main()
