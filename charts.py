"""Plotly charts in the TieOut theme. They draw figures from engine/variance.py; none are worked out here."""

import plotly.graph_objects as go

from engine import variance

EMERALD, CRIMSON, COBALT = "#10B981", "#EF4444", "#3B82F6"
TEXT, MUTED, LINE = "#F8FAFC", "#94A3B8", "rgba(148, 163, 184, 0.15)"
CLEAR = "rgba(0, 0, 0, 0)"


def compact(value, sign=False):
    """₹5.46 Cr, ₹7.64 L: short enough for a chart label."""
    size = abs(float(value))
    for limit, unit in ((1e7, " Cr"), (1e5, " L"), (1e3, " K")):
        if size >= limit:
            text = f"{size / limit:.2f}{unit}"
            break
    else:
        text = f"{size:.0f}"
    return ("-" if value < 0 else "+" if sign and value > 0 else "") + "₹" + text


def figure(height, **layout):
    fig = go.Figure()
    fig.update_layout(height=height, paper_bgcolor=CLEAR, plot_bgcolor=CLEAR, showlegend=False,
                      font={"family": "Inter, sans-serif", "size": 12, "color": MUTED},
                      margin={"l": 8, "r": 8, "t": 12, "b": 8}, bargap=0.35,
                      hoverlabel={"bgcolor": "#17223B", "bordercolor": "#334155",
                                  "font": {"family": "Inter, sans-serif", "color": TEXT}}, **layout)
    fig.update_xaxes(showgrid=False, zeroline=False, automargin=True, fixedrange=True)
    fig.update_yaxes(showgrid=False, zeroline=False, automargin=True, fixedrange=True)
    return fig


def spread(values, room):
    """An axis range from zero that leaves room for labels outside the bars."""
    low, high = min(0, *values), max(0, *values)
    pad = ((high - low) or 1) * room
    return [low - pad if low < 0 else 0, high + pad if high > 0 else 0]


def waterfall(steps, full):
    """full formats an amount in full, for the hover text."""
    levels, level = [], 0.0
    for step in steps:
        level = float(step.amount) if step.measure != "relative" else level + float(step.amount)
        levels.append(level)
    fig = figure(330)
    fig.add_trace(go.Waterfall(
        x=["<br>".join(s.label.rsplit(" ", 1)) for s in steps],
        y=[float(s.amount) for s in steps], measure=[s.measure for s in steps],
        text=[compact(s.amount, sign=s.measure == "relative") for s in steps], textposition="outside",
        textfont={"color": TEXT, "size": 12}, cliponaxis=False,
        hovertext=[f"{s.label}: {full(s.amount)}" for s in steps], hoverinfo="text",
        increasing={"marker": {"color": EMERALD}}, decreasing={"marker": {"color": CRIMSON}},
        totals={"marker": {"color": COBALT}}, connector={"line": {"color": "rgba(148, 163, 184, 0.45)", "width": 1}}))
    fig.update_xaxes(tickangle=0)
    fig.update_yaxes(visible=False, range=spread(levels, 0.14))
    return fig


def trend(points, full):
    names = [variance.month_name(p.month) + ("*" if p.partial else "") for p in points]
    revenue = [float(p.revenue) for p in points]
    margins = [None if p.net_margin is None else float(p.net_margin) * 100 for p in points]
    known = [m for m in margins if m is not None]
    fig = figure(330, yaxis2={"overlaying": "y", "visible": False, "fixedrange": True})
    fig.add_trace(go.Bar(
        x=names, y=revenue, marker={"color": "rgba(59, 130, 246, 0.42)", "cornerradius": 4},
        text=[compact(r) if r else "" for r in revenue], textposition="inside", insidetextanchor="start",
        textfont={"color": "#DBEAFE"}, textangle=0, constraintext="none", hoverinfo="text",
        hovertext=[f"{n}: revenue {full(p.revenue)}" + (f"<br>Partial month, {p.partial}" if p.partial else "")
                   for n, p in zip(names, points)]))
    fig.add_trace(go.Scatter(
        x=names, y=margins, yaxis="y2", mode="lines+markers+text", line={"color": EMERALD, "width": 2},
        marker={"size": 8, "color": EMERALD, "line": {"color": "#131C31", "width": 2}},
        text=["" if m is None else f"{m:.1f}%" for m in margins], textposition="top center",
        textfont={"color": "#34D399", "size": 12}, cliponaxis=False, hoverinfo="text",
        hovertext=["" if m is None else f"{n}: net margin {m:.1f}%<br>Net profit {full(p.net_profit)}"
                   for n, m, p in zip(names, margins, points)]))
    # The line sits in the space above the bars. Its own scale is hidden, so every point is labelled.
    top = max([0, *revenue]) or 1
    fig.update_yaxes(range=[min(0, *revenue), top * 1.65], visible=False, selector={"overlaying": None})
    if known:
        span = max(max(known) - min(known), 4)
        fig.update_layout(yaxis2_range=[min(known) - span * 3.2, max(known) + span * 0.7])
    return fig


def units(rows, full):
    """Diverging bars: how much each business unit adds to or takes from profit against the benchmark."""
    rows = rows[::-1]  # Plotly draws the first bar at the bottom
    effects = [float(r.effect) for r in rows]
    fig = figure(50 + 44 * len(rows))
    fig.add_trace(go.Bar(
        y=[r.label for r in rows], x=effects, orientation="h",
        marker={"color": [EMERALD if e >= 0 else CRIMSON for e in effects], "cornerradius": 4},
        text=[compact(r.effect, sign=True) for r in rows], textposition="outside", cliponaxis=False,
        textfont={"color": TEXT, "size": 12}, hoverinfo="text",
        hovertext=[f"{r.label}<br>Benchmark {full(r.benchmark)}<br>Actual {full(r.actual)}" for r in rows]))
    low, high = min([0, *effects]), max([0, *effects])
    pad = ((high - low) or 1) * 0.45
    fig.update_xaxes(visible=False, range=[low - (pad if low < 0 else pad * 0.1), high + (pad if high > 0 else pad * 0.1)])
    fig.update_yaxes(tickfont={"color": TEXT}, ticklabelstandoff=8)
    fig.add_vline(x=0, line={"color": "rgba(148, 163, 184, 0.5)", "width": 1})
    return fig
