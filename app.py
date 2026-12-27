"""TieOut: Deterministic ERP-to-P&L Reconciliation. Local web app over engine/.

Run: py -m streamlit run app.py
All figures come from engine/. This file only loads, shows, filters and saves.
"""

import io
from pathlib import Path

import pandas as pd
import streamlit as st

from engine import mapping, pipeline
from engine.mapping import UNALLOCATED
from engine.parser import ParseError, load_all
from engine.pnl import NO_DIVISION, AllocationError
from engine.reconcile import THRESHOLD
from engine.report import EXCEPTION_COLUMNS, RECONCILIATION_COLUMNS, reconciliation_rows, rupees

ROOT = Path(__file__).parent
TITLE, SUBTITLE = "TieOut", "Deterministic ERP-to-P&L Reconciliation"
MY_DATA = (str(ROOT / "ledger export folder"), str(ROOT / "config" / "mapping.xlsx"))
DEMO_DATA = (str(ROOT / "demo_exports"), str(ROOT / "demo_mapping.xlsx"))  # made by generate_demo_data.py

STATUS_LABELS = {
    "MATCHED": "✅ Matched", "ROUNDING": "🔹 Rounding", "MATERIAL": "🔴 Material gap", "BLOCKED": "⛔ Blocked",
    "NOT IN ERP": "🟠 Not in ERP P&L", "NO LEDGER FILE": "🟠 No ledger file",
}


STYLE = """<style>
.block-container {padding: 4rem 2.5rem 3rem; max-width: 100%;}
[data-testid="stMetricValue"] {font-size: 1.75rem; font-weight: 600;}
</style>"""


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


@cached(show_spinner=False, max_entries=2)
def overview(folder, files, map_path, map_stamp):
    """Everything the screens need except the vouchers, so that clicks stay fast."""
    run = full_run(folder, files, map_path, map_stamp)
    known = {label for label, _ in mapping.load(map_path).divisions.values()} | {NO_DIVISION}
    return {
        "summary": pipeline.summary(run),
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


def styled(frame, columns):
    """Indian digit grouping and red negatives; the cells stay numeric, so sorting still works."""
    columns = [c for c in columns if c in frame.columns]
    return (frame.style.format(money, subset=columns)
            .map(lambda v: "color: #B42318" if pd.notna(v) and v <= -0.005 else "", subset=columns))


def control_room(data):
    s = data["summary"]
    cards = st.columns(4)
    cards[0].metric("✅ Ledgers Matched", f"{s['matched']} / {s['ledgers']}", "exact to the paisa",
                    delta_color="off", delta_arrow="off", border=True)
    cards[1].metric("🔴 Material Gaps" if s["material"][0] else "✅ Material Gaps", s["material"][0],
                    rs(s["material"][1]), delta_color="off", delta_arrow="off", border=True,
                    help=f"Ledgers where the files and the ERP P&L differ by more than ₹{THRESHOLD}")
    cards[2].metric("🔹 Rounding Diffs", s["rounding"][0], f"{rs(s['rounding'][1])} in total",
                    delta_color="off", delta_arrow="off", border=True, help=f"Differences of ₹{THRESHOLD} or less")
    cards[3].metric("🟠 Unallocated Amount" if s["unallocated"][0] else "✅ Unallocated Amount",
                    rs(s["unallocated"][1]), f"{s['unallocated'][0]} {'entry' if s['unallocated'][0] == 1 else 'entries'}, net",
                    delta_color="off", delta_arrow="off", border=True,
                    help="Entries with no division, or whose division has no business unit")
    if s["stopped"]:
        st.error(f"{counted(s['stopped'], 'ledger')} blocked, missing a file or missing from the ERP P&L, so the "
                 "profit is incomplete. See the exceptions.")

    st.subheader("Exceptions to act on")
    exceptions = pd.DataFrame(data["exceptions"], columns=EXCEPTION_COLUMNS)
    kinds = list(dict.fromkeys(exceptions["Type"]))
    chosen = st.pills("Type", kinds, selection_mode="multi", key="exception_types",
                      format_func=lambda k: f"{k} ({(exceptions['Type'] == k).sum()})")
    if chosen:
        exceptions = exceptions[exceptions["Type"].isin(chosen)]
    exceptions["Row"] = exceptions["Row"].astype(str)
    exceptions[["Debit", "Credit"]] = exceptions[["Debit", "Credit"]].astype(float).fillna(0)  # shown blank
    st.dataframe(styled(exceptions, ["Debit", "Credit"]), hide_index=True, width="stretch",
                 column_order=["Type", "Ledger", "Debit", "Credit", "Action", "Voucher", "Note", "Code", "File", "Row"],
                 column_config={c: st.column_config.NumberColumn(width=125) for c in ("Debit", "Credit")})

    st.subheader("Reconciliation: ledger files against the ERP P&L")
    frame = pd.DataFrame(data["reconciliation"], columns=RECONCILIATION_COLUMNS)
    frame["Status"] = frame["Status"].map(STATUS_LABELS)
    statuses = list(dict.fromkeys(frame["Status"]))
    chosen = st.pills("Status", statuses, selection_mode="multi", key="statuses",
                      format_func=lambda k: f"{k} ({(frame['Status'] == k).sum()})")
    if chosen:
        frame = frame[frame["Status"].isin(chosen)]
    st.dataframe(styled(frame, [c for c in RECONCILIATION_COLUMNS if "debit" in c.lower() or "credit" in c.lower()]),
                 hide_index=True, width="stretch", height=460)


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
        st.markdown(f"**Net for {', '.join(units)}: {rs(sum(totals[u] for u in units))}**")
    else:
        st.markdown(f"**Profit for the period: {rs(s['profit'])}** from the ledger files; "
                    f"{rs(s['erp_profit'])} from the ERP P&L lines")
    st.caption("Net is credits less debits. Validation is the ledger files less the ERP P&L. "
               "Click any row to see its vouchers.")

    total_column = "Selected total" if units else "Ledger Total"
    # The key changes with the view, so an old selection can never point at a different row.
    view = f"pnl-{by_head}-{'|'.join(units)}-{divisions}-{active}-{hash(key)}"
    event = st.dataframe(styled(frame, amounts), hide_index=True, width="stretch", height=min(480, 38 + 35 * len(frame)), key=view,
                         on_select="rerun", selection_mode=["single-row", "single-cell"],
                         column_config={names[-1] if by_head else "Ledger": st.column_config.Column(pinned=True),
                                        "Validation": st.column_config.NumberColumn(width=125)})
    chosen = latest_pick(view, event.selection)
    if chosen is None:
        return

    picked = frame.iloc[chosen]
    entries = vouchers(*key)
    found = entries[entries["Management Head"] == picked["Management Head"]] if by_head \
        else entries[entries["Code"] == picked["Code"]]
    if units:
        found = found[found["Business Unit"].isin(units)]
    st.subheader(picked["Management Head"] if by_head else f"{picked['Ledger']} ({picked['Code']})")
    if found.empty:
        blocked = {row[0] for row in data["reconciliation"] if row[2] == "BLOCKED"}
        if not by_head and picked["Code"] in blocked:
            st.error("Blocked: this ledger has entries in more than one file, so none are counted. "
                     "Remove one of the files, then refresh.")
        else:
            st.info("No entries in this period.")
        return
    agrees = abs(found["Net"].sum() - picked[total_column]) < 0.05
    st.markdown(f"{len(found):,} voucher {'entry' if len(found) == 1 else 'entries'}, net **{rs(picked[total_column])}**. "
                + ("✅ They add up to the P&L figure." if agrees else "🔴 They do not add up to the P&L figure."))
    order = ["Date", "Voucher", "Voucher type", "Account", "Division - Sub-Division", "Business Unit",
             "Debit", "Credit", "Net", "Document no.", "File", "Row"]
    st.dataframe(styled(found[["Ledger"] + order if by_head else order], ["Debit", "Credit", "Net"]),
                 hide_index=True, width="stretch", height=420,
                 column_config={"Date": st.column_config.DateColumn(format="DD/MM/YYYY")})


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

    st.subheader("Ledgers to heads")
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
        st.subheader("Divisions to business units")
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
        st.subheader("Business units")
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
    st.set_page_config(page_title=f"{TITLE} | {SUBTITLE}", page_icon="⚖️", layout="wide")
    st.html(STYLE)
    st.title(TITLE, anchor=False)
    st.caption(SUBTITLE)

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
        if folder == DEMO_DATA[0]:
            st.info("Demo data: a fictional company")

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

    with st.sidebar:
        st.markdown(f"**Period**  \n{data['period'].removeprefix('Date range ')}")
        st.markdown(f"**Read**  \n{data['files']} ledger files, {data['entries']:,} entries")
        st.success("Lock 2 passed: every ledger total equals its business units plus Unallocated")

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
