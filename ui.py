"""How TieOut looks: colours, CSS and small HTML pieces. No figures are worked out here."""

from html import escape

EMERALD, CRIMSON, AMBER, VIOLET, COBALT, SLATE = "emerald", "crimson", "amber", "violet", "cobalt", "slate"

# Exception types from the engine -> (label, colour)
PILLS = {
    "Material gap": ("Critical gap", CRIMSON),
    "Blocked": ("Blocked duplicate", AMBER),
    "Not in erp": ("Not in ERP P&L", CRIMSON),
    "No ledger file": ("No ledger file", CRIMSON),
    "Ledger not mapped": ("Not mapped", AMBER),
    "Untagged entry": ("Unallocated", VIOLET),
    "Unassigned division": ("Unassigned division", VIOLET),
    "Confirm mapping": ("Confirm mapping", COBALT),
    "File control": ("File check", SLATE),
    "Ledger control": ("Ledger check", SLATE),
    "Duplicate ledger": ("Duplicate file", SLATE),
}

NEGATIVE = "color: #F87171"
TOTAL_ROW = "font-weight: 700; background-color: #1B2B50"

STYLE = """<style>
:root {
  --card: #131C31; --raised: #17223B; --line: rgba(148, 163, 184, 0.15); --text: #F8FAFC; --muted: #94A3B8;
}
.emerald {--c: #10B981; --t: #34D399;} .crimson {--c: #EF4444; --t: #F87171;} .amber {--c: #F59E0B; --t: #FBBF24;}
.violet {--c: #8B5CF6; --t: #A78BFA;} .cobalt {--c: #3B82F6; --t: #60A5FA;} .slate {--c: #64748B; --t: #CBD5E1;}

html, body, .stApp, .stApp * {font-variant-numeric: tabular-nums;}
[data-testid="stDecoration"], footer {display: none !important;}
[data-testid="stHeader"] {background: transparent;}
[data-testid="stSidebar"] {border-right: 1px solid var(--line);}
.block-container {padding: 2.6rem 2.5rem 3rem; max-width: 100%;}

/* Header */
.head {display: flex; justify-content: space-between; align-items: center; gap: 1rem; flex-wrap: wrap;
  padding-bottom: 1rem; border-bottom: 1px solid var(--line);}
.head .name {display: flex; align-items: center; gap: .75rem; font-size: 1.65rem; font-weight: 700;
  letter-spacing: -.02em; color: var(--text); line-height: 1.2;}
.head .sub {color: var(--muted); font-size: .88rem; margin-top: .2rem;}
.badge, .status, .pill {display: inline-block; white-space: nowrap; border-radius: 999px; color: var(--t);
  background: color-mix(in srgb, var(--c) 14%, transparent);
  border: 1px solid color-mix(in srgb, var(--c) 40%, transparent);}
.badge {font-size: .74rem; font-weight: 600; letter-spacing: 0; padding: .2rem .65rem;}
.status {font-size: .82rem; font-weight: 500; padding: .4rem .95rem;
  box-shadow: 0 0 18px color-mix(in srgb, var(--c) 28%, transparent);}
.status b {font-weight: 700;}
.dot {display: inline-block; width: .5rem; height: .5rem; border-radius: 50%; background: var(--c);
  margin-right: .5rem; box-shadow: 0 0 8px var(--c);}
.pill {font-size: .68rem; font-weight: 700; letter-spacing: .05em; text-transform: uppercase;
  border-radius: 6px; padding: .18rem .55rem;}

/* Cards */
.cards {display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap: 1rem;}
.card {background: var(--card); border: 1px solid var(--line); border-left: 3px solid var(--c); border-radius: 10px;
  padding: 1rem 1.15rem; container-type: inline-size;}
.label {color: var(--muted); font-size: .72rem; font-weight: 600; letter-spacing: .07em; text-transform: uppercase;}
.value {color: var(--text); font-size: min(1.6rem, 12cqi); font-weight: 700; letter-spacing: -.02em; margin: .35rem 0 .25rem;
  display: flex; flex-wrap: wrap; align-items: baseline; column-gap: .45rem; white-space: nowrap;}
.value small {color: var(--t); font-size: .88rem; font-weight: 600; letter-spacing: 0;}
.note {color: var(--muted); font-size: .8rem; line-height: 1.4;}

/* Panels: bridge and exceptions table */
.panel {background: var(--card); border: 1px solid var(--line); border-radius: 12px; padding: 1.1rem 1.2rem;}
.panel h3 {font-size: 1.02rem; font-weight: 600; color: var(--text); margin: 0 0 .9rem; padding: 0;}
.steps {display: flex; align-items: stretch; gap: .6rem; flex-wrap: wrap;}
.step {flex: 1 1 180px; background: var(--raised); border: 1px solid var(--line); border-radius: 10px;
  padding: .85rem 1rem;}
.step .amount {font-size: 1.15rem; font-weight: 700; margin-top: .35rem; color: var(--t, var(--text));}
.step.plain .amount {color: var(--text);}
.step.final {background: rgba(59, 130, 246, .16); border-color: #3B82F6; box-shadow: 0 0 22px rgba(59, 130, 246, .22);}
.step.final .amount {color: #FFFFFF; font-size: 1.3rem;}
.step.final .label {color: #BFDBFE;}
.arrow {align-self: center; color: var(--muted);}
.locks {display: flex; flex-wrap: wrap; gap: .4rem 1.5rem; border-top: 1px solid var(--line); margin-top: 1rem;
  padding-top: .8rem; color: var(--muted); font-size: .8rem;}
.locks b {color: var(--t); font-weight: 600;}
.scroll {overflow: auto; max-height: 600px; border: 1px solid var(--line); border-radius: 10px; background: var(--card);}
.scroll table {width: 100%; border-collapse: collapse; font-size: .84rem; margin: 0;}
.scroll th {position: sticky; top: 0; background: #1A2540; color: var(--muted); font-size: .7rem; font-weight: 600;
  letter-spacing: .06em; text-transform: uppercase; text-align: left; padding: .65rem .9rem; border: 0;}
.scroll td {padding: .7rem .9rem; border: 0; border-top: 1px solid var(--line); color: var(--text);
  vertical-align: top; line-height: 1.4;}
.scroll tbody tr:hover {background: rgba(148, 163, 184, .05);}
.scroll .num {text-align: right; white-space: nowrap;}
.scroll .minus {color: #F87171;}
.scroll td:nth-child(2) {min-width: 190px;} .scroll td:nth-child(5) {white-space: nowrap;}
.scroll td small {display: block; color: var(--muted); font-size: .76rem;}

/* Variance tab */
.kpi .top {display: flex; justify-content: space-between; align-items: center; gap: .5rem;}
.kpi .pill, .pill.keep {white-space: nowrap; flex: none;}
.kpi .value {margin-bottom: .1rem; font-size: min(1.6rem, 10.8cqi);}
.kpi .against {color: var(--muted); font-size: .8rem; white-space: nowrap;}
.kpi .delta {display: flex; flex-wrap: wrap; column-gap: .6rem; border-top: 1px solid var(--line); margin-top: .65rem;
  padding-top: .55rem; font-size: .82rem; font-weight: 600; color: var(--t);}
.kpi .delta span {white-space: nowrap;}
.kpi .delta .note {font-weight: 400; font-size: .76rem;}
.chart-title {font-size: 1rem; font-weight: 600; color: var(--text);}
.chart-title + .note {margin-top: .15rem;}
[class*="st-key-chart"] {background: var(--card); border: 1px solid var(--line); border-radius: 12px;
  padding: 1rem 1.1rem .6rem;}
.drivers {display: grid; grid-template-columns: repeat(auto-fit, minmax(230px, 1fr)); gap: .3rem 1.4rem;}
.drivers .label {color: var(--t); margin-bottom: .5rem;}
.driver {margin-bottom: .6rem;}
.driver .line {display: flex; justify-content: space-between; gap: .8rem; font-size: .8rem; color: var(--text);}
.driver .line b {white-space: nowrap; color: var(--t); font-weight: 600;}
.driver .track {height: 5px; border-radius: 3px; background: rgba(148, 163, 184, .1); margin-top: .25rem;}
.driver .track div {height: 100%; border-radius: 3px; background: var(--c);}

/* Tabs, buttons and the voucher panel */
[role="tab"] p {font-size: .92rem; font-weight: 500;}
[role="tab"][aria-selected="true"] p {color: #60A5FA; font-weight: 600;}
.stButton button[kind="primary"], .stFormSubmitButton button, .stDownloadButton button {
  background: linear-gradient(180deg, #3B82F6, #2563EB); border: 1px solid #3B82F6; color: #FFFFFF; font-weight: 600;}
.st-key-drill {background: var(--raised); border: 1px solid rgba(148, 163, 184, .28); border-radius: 12px;
  padding: 1.1rem 1.2rem; box-shadow: 0 10px 30px rgba(0, 0, 0, .35);}
.drill {display: flex; justify-content: space-between; align-items: center; gap: 1rem; flex-wrap: wrap;}
.drill .title {font-size: 1.1rem; font-weight: 600; color: var(--text);}
.net {display: flex; gap: 2.2rem; flex-wrap: wrap; align-items: baseline;}
.net .amount {font-size: 1.35rem; font-weight: 700; color: var(--text); letter-spacing: -.01em;}
.net .main .amount {color: #60A5FA;}
.side {font-size: .84rem; color: var(--text); line-height: 1.5;}
.side .label {margin-top: .7rem;}
.side .ok {color: #34D399; border-top: 1px solid var(--line); margin-top: .9rem; padding-top: .8rem;}
</style>"""


def pill(kind):
    label, colour = PILLS[kind]
    return f'<span class="pill {colour}">{escape(label)}</span>'


def header(title, subtitle, dataset, demo, issues):
    """issues is a list of short phrases; none means everything ties out."""
    colour, word = (CRIMSON, "Action Required") if issues else (EMERALD, "Tied Out")
    detail = "".join(f" · {escape(i)}" for i in issues)
    return (f'<div class="head"><div><div class="name">{escape(title)}'
            f'<span class="badge {VIOLET if demo else COBALT}">{escape(dataset)}</span></div>'
            f'<div class="sub">{escape(subtitle)}</div></div>'
            f'<div class="status {colour}"><span class="dot"></span><b>{word}</b>{detail}</div></div>')


def cards(items):
    """items: (colour, label, value, small text beside it, note)"""
    return '<div class="cards">' + "".join(
        f'<div class="card {colour}"><div class="label">{escape(label)}</div>'
        f'<div class="value">{escape(value)}<small>{escape(beside)}</small></div>'
        f'<div class="note">{escape(note)}</div></div>' for colour, label, value, beside, note in items) + "</div>"


def bridge(start, steps, end, locks):
    """start and end: (label, amount). steps: (colour, label, amount). locks: (colour, name, result)."""
    parts = [f'<div class="step plain"><div class="label">{escape(start[0])}</div>'
             f'<div class="amount">{escape(start[1])}</div></div>']
    parts += [f'<div class="step {colour}"><div class="label">{escape(label)}</div>'
              f'<div class="amount">{escape(amount)}</div></div>' for colour, label, amount in steps]
    parts.append(f'<div class="step final"><div class="label">{escape(end[0])}</div>'
                 f'<div class="amount">{escape(end[1])}</div></div>')
    checks = "".join(f'<span class="{colour}">{escape(name)}: <b>{escape(result)}</b></span>'
                     for colour, name, result in locks)
    return ('<div class="panel"><h3>ERP-to-P&amp;L Reconciliation Bridge</h3><div class="steps">'
            + '<span class="arrow">→</span>'.join(parts) + f'</div><div class="locks">{checks}</div></div>')


def exceptions(rows):
    """rows: dicts with kind, ledger, code, debit, credit, voucher, note, file, action (text, already formatted)."""
    def number(value):
        return f'<td class="num{" minus" if value.startswith("-") else ""}">{escape(value)}</td>'

    def with_small(main, small):
        return f"<td>{escape(main)}" + (f"<small>{escape(small)}</small>" if small else "") + "</td>"

    body = "".join(
        f"<tr><td>{pill(r['kind'])}</td>{with_small(r['ledger'], r['code'])}{number(r['debit'])}{number(r['credit'])}"
        f"{with_small(r['voucher'], '')}{with_small(r['note'], r['file'])}{with_small(r['action'], '')}</tr>" for r in rows)
    return ('<div class="scroll"><table><thead><tr><th>Type</th><th>Ledger</th><th class="num">Debit</th>'
            '<th class="num">Credit</th><th>Voucher</th><th>What was found</th><th>Recommended action</th></tr></thead>'
            f"<tbody>{body}</tbody></table></div>")


def tag(text, colour):
    return f'<span class="pill keep {colour}">{escape(text)}</span>'


def kpis(items):
    """items: (colour, label, badge, actual, benchmark line, [variance parts], [note parts])"""
    return '<div class="cards">' + "".join(
        f'<div class="card kpi {colour}"><div class="top"><div class="label">{escape(label)}</div>{tag(badge, colour)}</div>'
        f'<div class="value">{escape(actual)}</div><div class="against">{escape(against)}</div>'
        f'<div class="delta">{"".join(f"<span>{escape(p)}</span>" for p in parts)}'
        + "".join(f'<span class="note">{escape(n)}</span>' for n in notes) + "</div></div>"
        for colour, label, badge, actual, against, parts, notes in items) + "</div>"


def chart_title(title, note):
    return f'<div class="chart-title">{escape(title)}</div><div class="note">{escape(note)}</div>'


def drivers(groups):
    """groups: (colour, title, [(label, amount text, bar width 0-100)])"""
    return '<div class="drivers">' + "".join(
        f'<div class="{colour}"><div class="label">{escape(title)}</div>' + ("".join(
            f'<div class="driver"><div class="line"><span>{escape(label)}</span><b>{escape(amount)}</b></div>'
            f'<div class="track"><div style="width:{width:.1f}%"></div></div></div>' for label, amount, width in rows)
            or '<div class="note">None</div>') + "</div>" for colour, title, rows in groups) + "</div>"


def orphans(rows):
    """Budget lines Lock 4 could not place: (row, head, unit, amount, problem)."""
    body = "".join(f"<tr><td>{row}</td><td>{escape(head)}</td><td>{escape(unit)}</td>"
                   f'<td class="num">{escape(amount)}</td><td>{escape(problem)}</td></tr>'
                   for row, head, unit, amount, problem in rows)
    return ('<div class="scroll"><table><thead><tr><th>Row</th><th>P&amp;L head</th><th>Business unit</th>'
            f'<th class="num">Budget</th><th>Problem</th></tr></thead><tbody>{body}</tbody></table></div>')


def net_line(items):
    """items: (label, amount); the first is highlighted."""
    return '<div class="net">' + "".join(
        f'<div class="{"main" if i == 0 else ""}"><div class="label">{escape(label)}</div>'
        f'<div class="amount">{escape(amount)}</div></div>' for i, (label, amount) in enumerate(items)) + "</div>"


def drill_header(title, detail, ties):
    colour, text = (EMERALD, "Vouchers tie to P&L") if ties else (CRIMSON, "Vouchers do not tie to P&L")
    return (f'<div class="drill"><div><div class="title">{escape(title)}</div><div class="note">{escape(detail)}</div></div>'
            f'<div class="status {colour}"><span class="dot"></span><b>{escape(text)}</b></div></div>')


def sidebar_facts(facts, passed):
    return ('<div class="side">' + "".join(f'<div class="label">{escape(k)}</div>{escape(v)}' for k, v in facts)
            + f'<div class="ok">✓ {escape(passed)}</div></div>')
