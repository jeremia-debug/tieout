# TieOut

**Deterministic ERP-to-P&L Reconciliation**

TieOut turns raw ERP ledger exports into a profit and loss statement by business unit, and proves
that it ties back to the ERP. Every figure can be traced to its vouchers.

## The problem and the impact

ERPs hold all the data, but not always the report you need. A FocusX "Ledger detail" export is one long
sheet with many ledgers stacked in it, each with its own heading, opening balance, entries and subtotal.
Building a business-unit P&L from about 180 of these ledgers meant copying them by hand.

| | Time |
|---|---|
| Manual consolidation | about 2 days |
| TieOut: read, reconcile and build the P&L | about 11 seconds |

The TieOut time was measured on a set of about 23,000 entries. It excludes downloading the exports from
the ERP.

Speed is the smaller benefit. A quick P&L is only useful if you know nothing was dropped, added twice or
put under the wrong ledger. TieOut checks for all three.

## Why it's different: deterministic controls

There is no AI in the calculations. The same files always give the same figures, using plain rules and
exact decimal arithmetic.

**Three reconciliation locks**

| Lock | What it checks | If it fails |
|---|---|---|
| 1. Parser | Each ledger's opening balance and entries add up to the ERP's own Sub Total, and each file to its Grand Total | Listed as an exception |
| 2. Allocation | Every ledger total equals its business units plus `Unallocated`, exactly, and every entry is placed | The run stops |
| 3. ERP bridge | Every ledger is compared with the ERP's own P&L. Up to ₹2 is rounding; anything more is a material gap | Listed as an exception |

**Rules that prevent silent errors**

- **Duplicate ledgers are blocked.** A ledger with entries in two files is never added twice. It is left
  out and flagged until one copy is removed.
- **Untagged entries are kept.** Vouchers with no division go to `Unallocated`, with their voucher numbers.
- **Unknown rows stop the run.** The parser never skips a row it does not recognise.
- **Missing and new ledgers are reported**, by comparing the files with the ERP P&L.

## Built-in demo

The repository includes a made-up data set for **Veltora Equipment Rentals**, a fictional company, in the
FocusX export layout: six ledger files, one ERP P&L, 22 ledgers and a mapping file.

Three problems are planted in it. The Control Room shows them as soon as the app opens:

| Planted problem | What TieOut reports |
|---|---|
| The ERP P&L was printed before July's loan interest was posted | Material gap of ₹7,64,348.92 on Interest on Term Loan: "gap equals all Jul 2026 debits" |
| Equipment Transport was exported in two files | Blocked, and left out of the P&L |
| Two travel vouchers have no division | ₹43,811.23 in `Unallocated`, with both voucher numbers |

The other 20 ledgers match to the paisa, and the difference in profit is fully explained:

| Profit bridge | Amount |
|---|---|
| ERP P&L | ₹5,33,52,121.59 |
| Loan interest missing from the ERP P&L | −₹7,64,348.92 |
| Equipment Transport, blocked | +₹19,95,184.82 |
| **TieOut** | **₹5,45,82,957.49** |

## Quickstart

You need Python 3.11 or later. The commands are for Windows; on macOS or Linux, use `python3` instead
of `py`.

Install the requirements:

```powershell
py -m pip install -r requirements.txt
```

Start the app, which opens on the demo data at http://127.0.0.1:8501:

```powershell
py -m streamlit run app.py
```

Run the 30 automated tests:

```powershell
py -m unittest discover -s tests -t .
```

Recreate the demo files if you have changed them:

```powershell
py generate_demo_data.py
```

### Using your own exports

1. Put the "Ledger detail" exports and one "Trading and profit and loss" export, all for the same dates,
   in one folder as `.xlsx` files.
2. Make a mapping file with the same three tabs as `demo_mapping.xlsx`.
3. Enter both paths in the sidebar and click **Run / Refresh**.

The app runs only on your own computer and has no login. `.gitignore` blocks every spreadsheet except the
demo files, so real exports are not committed by accident.

**Limits:** TieOut reads the FocusX export layout only, in a single currency.

## Screenshots

**Control Room:** headline checks, the bridge from the ERP's profit to TieOut's, the exceptions with what to do
about each one, and the full reconciliation.

![Control Room on the demo data](docs/control_room.png)

**P&L Explorer:** the P&L by ledger or head, filtered by business unit. Click a row to see its vouchers and
confirm that they tie to the P&L.

![P&L Explorer on the demo data](docs/pnl_explorer.png)

The app also has a **Mapping Editor**, for assigning ledgers to heads and divisions to business units, and an
**Export** tab that downloads the P&L, reconciliation, exceptions and entry-level trace as one Excel workbook.

---

Built with Python, Streamlit, pandas and openpyxl. All the calculations are in `engine/`; `app.py` only displays them.

Licensed under the [MIT License](LICENSE). The bundled Inter font has its own
[SIL Open Font License](static/Inter-OFL.txt).
