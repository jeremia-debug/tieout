"""TieOut: Deterministic ERP-to-P&L Reconciliation. Local web app over engine/.

Run: py -m streamlit run app.py
All figures come from engine/. This file only loads, shows, filters and saves.
"""

import io
from decimal import Decimal
from pathlib import Path

import pandas as pd
import streamlit as st

import ui
from engine import mapping, pipeline
from engine.mapping import UNALLOCATED
from engine.parser import ZERO, ParseError, load_all
from engine.pnl import NO_DIVISION, AllocationError
from engine.reconcile import THRESHOLD
from engine.report import EXCEPTION_COLUMNS, RECONCILIATION_COLUMNS, reconciliation_rows, rupees

ROOT = Path(__file__).parent
TITLE, SUBTITLE = "TieOut", "Deterministic ERP-to-P&L Reconciliation"
MY_DATA = (str(ROOT / "ledger export folder"), str(ROOT / "config" / "mapping.xlsx"))
DEMO_DATA = (str(ROOT / "demo_exports"), str(ROOT / "demo_mapping.xlsx"))  # made by generate_demo_data.py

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


def latest_pick(view, selection):
    """The row clicked last. A ticked row and a clicked cell can both be selected at once."""
    row = selection.rows[0] if selection.rows else None
    cell = tuple(selection.cells[0]) if selection.cells else None
    old_view, old_row, old_cell, pick = st.session_state.get("pick", (None, None, None, None))
    if view != old_view:
        old_row = old_cell = pick = None
    if cell is not None and cell != old_cell:
        pick = cell[0]
    elif row is not None and row != old_row:
        pick = row
    elif pick is None or (row, cell) != (old_row, old_cell):
        pick = cell[0] if cell is not None else row
    st.session_state["pick"] = (view, row, cell, pick)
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
    chosen = latest_pick(view, event.selection)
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

    ties = abs(found["Net"].sum() - picked[total_column]) < 0.05
    order = ["Date", "Voucher", "Account", "Debit", "Credit", "Net", "Business Unit", "Division - Sub-Division",
             "Voucher type", "Document no.", "File", "Row"]
    with st.container(key="drill"):
        st.html(ui.drill_header(title, f"{len(found):,} voucher {'entry' if len(found) == 1 else 'entries'}, "
                                f"net {rs(picked[total_column])}", ties))
        st.dataframe(styled(found[["Ledger"] + order if by_head else order], ["Debit", "Credit", "Net"]),
                     hide_index=True, width="stretch", height=min(420, 38 + 35 * len(found)),
                     column_config={"Date": st.column_config.DateColumn(format="DD/MM/YYYY")}
                     | {c: st.column_config.NumberColumn(width=125) for c in ("Debit", "Credit", "Net")})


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
    control, explore, edit, download = st.tabs(["Control Room", "P&L Explorer", "Mapping Editor", "Export"])
    with control:
        control_room(data)
    with explore:
        explorer(data, key)
    with edit:
        mapping_editor(data, Path(map_path))
    with download:
        export(key)


# The guard matters: load_all() starts worker processes, which import this file on Windows.
if __name__ == "__main__":
    main()
