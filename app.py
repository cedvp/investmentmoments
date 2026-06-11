from flask import Flask, render_template, jsonify, request as flask_request
import yfinance as yf
import plotly.graph_objects as go
import json
import math
from datetime import datetime, timedelta, date
from collections import defaultdict
import openpyxl
import os

app = Flask(__name__)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
XLSX_PATH = os.path.expanduser(
    "~/Dropbox/01-Docs/01-QuickBackup/2_Perso/1.Money/3.Retirement-Investments/across/2026/ETF_2026.xlsx"
)

INDEX_TICKERS = {
    "NASDAQ100": "^NDX",
    "SP500":     "^GSPC",
    "EUROSTOXX600": "^STOXX",
    "EURO50":    "^STOXX50E",
}

PERIOD_CONFIG = {
    "1d":  {"delta": timedelta(days=1),    "interval": "5m"},
    "1m":  {"delta": timedelta(days=30),   "interval": "1d"},
    "1y":  {"delta": timedelta(days=365),  "interval": "1d"},
    "2y":  {"delta": timedelta(days=730),  "interval": "1wk"},
    "5y":  {"delta": timedelta(days=1825), "interval": "1wk"},
    "10y": {"delta": timedelta(days=3650), "interval": "1mo"},
}

EVENT_COLORS = {
    "war":      "#F38BA8",   # red
    "peace":    "#A6E3A1",   # green
    "fed":      "#F9E2AF",   # yellow
    "pres":     "#CBA6F7",   # purple
    "mid":      "#89B4FA",   # blue
    "economic": "#FAB387",   # orange
}

def _d(s):
    return datetime.strptime(s, "%Y-%m-%d").date()

EVENTS = [
    # ── Wars / conflicts ────────────────────────────────────────────────────
    {"cat": "war", "date": _d("2001-09-11"), "label": "9/11",
     "detail": "9/11 terrorist attacks on the US"},
    {"cat": "war", "date": _d("2001-10-07"), "label": "Afghanistan",
     "detail": "US invades Afghanistan"},
    {"cat": "war", "date": _d("2003-03-20"), "label": "Iraq War",
     "detail": "US-led invasion of Iraq"},
    {"cat": "war", "date": _d("2008-08-08"), "label": "Russia-Georgia",
     "detail": "Russia invades Georgia"},
    {"cat": "war", "date": _d("2014-02-27"), "label": "Crimea",
     "detail": "Russia annexes Crimea"},
    {"cat": "war", "date": _d("2022-02-24"), "label": "Ukraine",
     "detail": "Russia full-scale invasion of Ukraine"},
    {"cat": "war", "date": _d("2023-10-07"), "label": "Gaza",
     "detail": "Hamas attacks Israel — start of Gaza war"},

    # ── Peace / truces ───────────────────────────────────────────────────────
    {"cat": "peace", "date": _d("2003-05-01"), "label": "Iraq ceasefire",
     "detail": "Bush declares 'Mission Accomplished' in Iraq"},
    {"cat": "peace", "date": _d("2020-02-29"), "label": "US-Taliban deal",
     "detail": "Doha Agreement — US-Taliban peace deal"},
    {"cat": "peace", "date": _d("2021-08-30"), "label": "US exits Afghanistan",
     "detail": "US completes withdrawal from Afghanistan"},
    {"cat": "peace", "date": _d("2022-03-29"), "label": "Ukraine talks",
     "detail": "Russia-Ukraine peace talks in Istanbul"},
    {"cat": "peace", "date": _d("2023-11-24"), "label": "Gaza truce",
     "detail": "Israel-Hamas temporary humanitarian truce"},
    {"cat": "peace", "date": _d("2025-01-19"), "label": "Gaza ceasefire",
     "detail": "Israel-Hamas ceasefire & hostage deal"},

    # ── US Presidential Elections ────────────────────────────────────────────
    {"cat": "pres", "date": _d("2000-11-07"), "label": "2000 Pres.",
     "detail": "US Presidential Election — Bush vs. Gore (contested result)"},
    {"cat": "pres", "date": _d("2004-11-02"), "label": "2004 Pres.",
     "detail": "US Presidential Election — Bush re-elected"},
    {"cat": "pres", "date": _d("2008-11-04"), "label": "2008 Pres.",
     "detail": "US Presidential Election — Obama wins"},
    {"cat": "pres", "date": _d("2012-11-06"), "label": "2012 Pres.",
     "detail": "US Presidential Election — Obama re-elected"},
    {"cat": "pres", "date": _d("2016-11-08"), "label": "2016 Pres.",
     "detail": "US Presidential Election — Trump wins"},
    {"cat": "pres", "date": _d("2020-11-03"), "label": "2020 Pres.",
     "detail": "US Presidential Election — Biden wins"},
    {"cat": "pres", "date": _d("2024-11-05"), "label": "2024 Pres.",
     "detail": "US Presidential Election — Trump wins"},

    # ── US Midterm Elections ─────────────────────────────────────────────────
    {"cat": "mid", "date": _d("2002-11-05"), "label": "2002 Midterms",
     "detail": "US Midterm Elections — Republicans gain seats (post-9/11 wave)"},
    {"cat": "mid", "date": _d("2006-11-07"), "label": "2006 Midterms",
     "detail": "US Midterm Elections — Democrats take House & Senate"},
    {"cat": "mid", "date": _d("2010-11-02"), "label": "2010 Midterms",
     "detail": "US Midterm Elections — Tea Party wave, Republicans take House"},
    {"cat": "mid", "date": _d("2014-11-04"), "label": "2014 Midterms",
     "detail": "US Midterm Elections — Republicans take Senate"},
    {"cat": "mid", "date": _d("2018-11-06"), "label": "2018 Midterms",
     "detail": "US Midterm Elections — Democrats take House"},
    {"cat": "mid", "date": _d("2022-11-08"), "label": "2022 Midterms",
     "detail": "US Midterm Elections — Republicans take House (narrow majority)"},

    # ── Major Economic Events ────────────────────────────────────────────────
    {"cat": "economic", "date": _d("2000-03-10"), "label": "Dot-com Peak",
     "detail": "NASDAQ peaks at 5,048 — dot-com bubble top"},
    {"cat": "economic", "date": _d("2008-09-15"), "label": "Lehman",
     "detail": "Lehman Brothers files for bankruptcy — financial crisis peaks"},
    {"cat": "economic", "date": _d("2009-03-09"), "label": "GFC Bottom",
     "detail": "S&P 500 bottoms at 666 — end of financial crisis bear market"},
    {"cat": "economic", "date": _d("2010-05-06"), "label": "Flash Crash",
     "detail": "Dow Jones drops ~1,000 pts in minutes — algorithmic flash crash"},
    {"cat": "economic", "date": _d("2011-08-05"), "label": "US Downgrade",
     "detail": "S&P downgrades US credit rating from AAA to AA+"},
    {"cat": "economic", "date": _d("2013-05-22"), "label": "Taper Tantrum",
     "detail": "Bernanke hints at tapering QE — bond yields surge, markets drop"},
    {"cat": "economic", "date": _d("2015-08-24"), "label": "China Rout",
     "detail": "China devalues yuan — global equity selloff, Dow drops 1,000 pts at open"},
    {"cat": "economic", "date": _d("2020-02-19"), "label": "COVID Peak",
     "detail": "S&P 500 all-time high before COVID-19 crash (-34% in 33 days)"},
    {"cat": "economic", "date": _d("2020-03-23"), "label": "COVID Bottom",
     "detail": "S&P 500 bottoms — Fed announces unlimited QE"},
    {"cat": "economic", "date": _d("2020-03-27"), "label": "CARES Act",
     "detail": "$2.2 trillion CARES Act signed — largest US stimulus in history"},
    {"cat": "economic", "date": _d("2022-01-04"), "label": "2022 ATH",
     "detail": "S&P 500 all-time high before rate-hike bear market (-27%)"},
    {"cat": "economic", "date": _d("2023-03-10"), "label": "SVB Collapse",
     "detail": "Silicon Valley Bank fails — worst US bank failure since 2008"},
    {"cat": "economic", "date": _d("2025-04-02"), "label": "Liberation Day",
     "detail": "Trump announces sweeping reciprocal tariffs — major global market selloff"},

    # ── FED rate changes (rate changes only, not holds) ──────────────────────
    {"cat": "fed", "date": _d("2015-12-16"), "label": "+25bps",
     "detail": "Fed hike: 0% → 0.25-0.50% (first hike since 2006)"},
    {"cat": "fed", "date": _d("2016-12-14"), "label": "+25bps",
     "detail": "Fed hike: 0.25-0.50% → 0.50-0.75%"},
    {"cat": "fed", "date": _d("2017-03-15"), "label": "+25bps",
     "detail": "Fed hike: 0.50-0.75% → 0.75-1.00%"},
    {"cat": "fed", "date": _d("2017-06-14"), "label": "+25bps",
     "detail": "Fed hike: 0.75-1.00% → 1.00-1.25%"},
    {"cat": "fed", "date": _d("2017-12-13"), "label": "+25bps",
     "detail": "Fed hike: 1.00-1.25% → 1.25-1.50%"},
    {"cat": "fed", "date": _d("2018-03-21"), "label": "+25bps",
     "detail": "Fed hike: 1.25-1.50% → 1.50-1.75%"},
    {"cat": "fed", "date": _d("2018-06-13"), "label": "+25bps",
     "detail": "Fed hike: 1.50-1.75% → 1.75-2.00%"},
    {"cat": "fed", "date": _d("2018-09-26"), "label": "+25bps",
     "detail": "Fed hike: 1.75-2.00% → 2.00-2.25%"},
    {"cat": "fed", "date": _d("2018-12-19"), "label": "+25bps",
     "detail": "Fed hike: 2.00-2.25% → 2.25-2.50% (cycle peak)"},
    {"cat": "fed", "date": _d("2019-07-31"), "label": "-25bps",
     "detail": "Fed cut: 2.25-2.50% → 2.00-2.25% (first cut in 11 years)"},
    {"cat": "fed", "date": _d("2019-09-18"), "label": "-25bps",
     "detail": "Fed cut: 2.00-2.25% → 1.75-2.00%"},
    {"cat": "fed", "date": _d("2019-10-30"), "label": "-25bps",
     "detail": "Fed cut: 1.75-2.00% → 1.50-1.75%"},
    {"cat": "fed", "date": _d("2020-03-03"), "label": "-50bps",
     "detail": "Emergency cut (COVID): 1.50-1.75% → 1.00-1.25%"},
    {"cat": "fed", "date": _d("2020-03-15"), "label": "-100bps",
     "detail": "Emergency cut (COVID): 1.00-1.25% → 0.00-0.25%"},
    {"cat": "fed", "date": _d("2022-03-16"), "label": "+25bps",
     "detail": "Fed hike: 0% → 0.25-0.50% (inflation fight begins)"},
    {"cat": "fed", "date": _d("2022-05-04"), "label": "+50bps",
     "detail": "Fed hike: 0.25-0.50% → 0.75-1.00%"},
    {"cat": "fed", "date": _d("2022-06-15"), "label": "+75bps",
     "detail": "Fed hike: 0.75-1.00% → 1.50-1.75%"},
    {"cat": "fed", "date": _d("2022-07-27"), "label": "+75bps",
     "detail": "Fed hike: 1.50-1.75% → 2.25-2.50%"},
    {"cat": "fed", "date": _d("2022-09-21"), "label": "+75bps",
     "detail": "Fed hike: 2.25-2.50% → 3.00-3.25%"},
    {"cat": "fed", "date": _d("2022-11-02"), "label": "+75bps",
     "detail": "Fed hike: 3.00-3.25% → 3.75-4.00%"},
    {"cat": "fed", "date": _d("2022-12-14"), "label": "+50bps",
     "detail": "Fed hike: 3.75-4.00% → 4.25-4.50%"},
    {"cat": "fed", "date": _d("2023-02-01"), "label": "+25bps",
     "detail": "Fed hike: 4.25-4.50% → 4.50-4.75%"},
    {"cat": "fed", "date": _d("2023-03-22"), "label": "+25bps",
     "detail": "Fed hike: 4.50-4.75% → 4.75-5.00%"},
    {"cat": "fed", "date": _d("2023-05-03"), "label": "+25bps",
     "detail": "Fed hike: 4.75-5.00% → 5.00-5.25%"},
    {"cat": "fed", "date": _d("2023-07-26"), "label": "+25bps",
     "detail": "Fed hike: 5.00-5.25% → 5.25-5.50% (cycle peak)"},
    {"cat": "fed", "date": _d("2024-09-18"), "label": "-50bps",
     "detail": "Fed cut: 5.25-5.50% → 4.75-5.00% (first cut since 2020)"},
    {"cat": "fed", "date": _d("2024-11-07"), "label": "-25bps",
     "detail": "Fed cut: 4.75-5.00% → 4.50-4.75%"},
    {"cat": "fed", "date": _d("2024-12-18"), "label": "-25bps",
     "detail": "Fed cut: 4.50-4.75% → 4.25-4.50%"},
]


def load_trades():
    wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
    ws = wb["trading"]
    trades = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        # ref=A(0), type=B(1), ticker=C(2), qty=D(3), fill=G(6), date=P(15)
        ref, trade_type, ticker, qty, fill, date = row[0], row[1], row[2], row[3], row[6], row[15]
        if trade_type and date:
            trades.append({
                "ref":    ref,
                "type":   trade_type,
                "ticker": ticker,
                "qty":    qty or 0,
                "fill":   fill or 0,
                "date":   date.date() if hasattr(date, "date") else date,
            })
    return trades


def index_types_from_trades(trades):
    seen = []
    for t in trades:
        if t["type"] not in seen:
            seen.append(t["type"])
    return seen


@app.route("/")
def index():
    trades = load_trades()
    types = index_types_from_trades(trades)
    default_type = types[0] if types else "SP500"
    return render_template("index.html", types=types, default_type=default_type)


@app.route("/chart/<index_type>/<period>")
def chart(index_type, period):
    if period not in PERIOD_CONFIG:
        return jsonify({"error": "Invalid period"}), 400

    cfg = PERIOD_CONFIG[period]
    end = datetime.now()
    start = end - cfg["delta"]
    sym = INDEX_TICKERS.get(index_type, "^GSPC")

    ticker = yf.Ticker(sym)
    hist = ticker.history(start=start, end=end, interval=cfg["interval"])

    if hist.empty:
        return jsonify({"error": f"No data for {sym}"}), 404

    if hist.index.tz is not None:
        hist.index = hist.index.tz_localize(None)

    trades = load_trades()
    type_trades = [t for t in trades if t["type"] == index_type and t["date"] >= start.date()]

    # Aggregate buys by date
    buys: dict = defaultdict(lambda: {"qty": 0, "value": 0, "fills": [], "tickers": [], "refs": []})
    for t in type_trades:
        d = datetime(t["date"].year, t["date"].month, t["date"].day)
        buys[d]["qty"]     += t["qty"]
        buys[d]["value"]   += t["qty"] * t["fill"]
        buys[d]["fills"].append(t["fill"])
        buys[d]["tickers"].append(t["ticker"])
        buys[d]["refs"].append(t["ref"])

    fig = go.Figure()

    # ── Price line ───────────────────────────────────────────────────────────
    fig.add_trace(go.Scatter(
        x=hist.index.tolist(),
        y=hist["Close"].tolist(),
        mode="lines",
        name=index_type,
        line=dict(color="#4FC3F7", width=1.5),
        hovertemplate="%{y:,.2f}<extra></extra>",
    ))

    # ── Buy markers ──────────────────────────────────────────────────────────
    if buys:
        buy_x, buy_y, hover, values = [], [], [], []
        for d in sorted(buys):
            candidates = hist.index[hist.index >= d]
            if candidates.empty:
                candidates = hist.index[hist.index <= d]
            if candidates.empty:
                continue
            ts = candidates[0] if not hist.index[hist.index >= d].empty else candidates[-1]
            price = float(hist.loc[ts, "Close"])
            info = buys[d]
            tickers_str = ", ".join(dict.fromkeys(info["tickers"]))
            refs_str = ", ".join(r for r in info["refs"] if r)
            avg_fill = sum(info["fills"]) / len(info["fills"])
            total_value = info["value"]
            buy_x.append(d)
            buy_y.append(price)
            hover.append(
                f"<b>Buy</b><br>"
                f"Ref: {refs_str}<br>"
                f"Date: {d.strftime('%Y-%m-%d')}<br>"
                f"Qty: {info['qty']:,}<br>"
                f"Avg fill: {avg_fill:.4f}<br>"
                f"Total value: {total_value:,.0f}<br>"
                f"ETF(s): {tickers_str}"
            )
            values.append(total_value)

        max_value = max(values) if values else 1
        sizes = [max(12, min(60, 12 + (v / max_value) * 48)) for v in values]

        fig.add_trace(go.Scatter(
            x=buy_x,
            y=buy_y,
            mode="markers",
            name="Buy",
            marker=dict(
                symbol="circle",
                size=sizes,
                color=values,
                colorscale=[[0, "#2E7D32"], [0.5, "#66BB6A"], [1, "#CCFF90"]],
                cmin=0,
                cmax=max_value,
                showscale=True,
                colorbar=dict(
                    title=dict(text="Value", font=dict(color="#CDD6F4")),
                    thickness=12,
                    len=0.45,
                    yanchor="middle",
                    y=0.5,
                    tickfont=dict(color="#CDD6F4"),
                    bgcolor="#1E1E2E",
                    borderwidth=0,
                ),
                line=dict(width=1, color="#CDD6F4"),
                opacity=0.9,
            ),
            hovertemplate="%{customdata}<extra></extra>",
            customdata=hover,
        ))

    # ── Political / macro events ──────────────────────────────────────────────
    active_cats = set(flask_request.args.get("events", "war,peace,fed").split(","))
    active_cats.discard("")

    for cat in ("war", "peace", "fed", "pres", "mid", "economic"):
        if cat not in active_cats:
            continue
        color = EVENT_COLORS[cat]
        cat_events = [
            e for e in EVENTS
            if e["cat"] == cat and start.date() <= e["date"] <= end.date()
        ]
        if not cat_events:
            continue

        # Scatter trace for hover tooltips (markers at top of chart via y=max)
        y_max = float(hist["Close"].max()) if not hist.empty else 1
        labels = {
            "war":      "War / Conflict",
            "peace":    "Peace / Truce",
            "fed":      "FED Rate Change",
            "pres":     "US Presidential Election",
            "mid":      "US Midterm Election",
            "economic": "Economic Event",
        }
        fig.add_trace(go.Scatter(
            x=[datetime(e["date"].year, e["date"].month, e["date"].day) for e in cat_events],
            y=[y_max] * len(cat_events),
            mode="markers",
            name=labels[cat],
            marker=dict(symbol="line-ns", size=14, color=color, line=dict(width=2, color=color)),
            hovertemplate="<b>%{customdata[0]}</b><br>%{customdata[1]}<extra></extra>",
            customdata=[[e["label"], e["detail"]] for e in cat_events],
            showlegend=True,
        ))

        # Vertical line shapes
        for e in cat_events:
            d_str = e["date"].strftime("%Y-%m-%d")
            fig.add_vline(
                x=d_str,
                line_dash="dot",
                line_color=color,
                line_width=1,
                opacity=0.6,
            )

    fig.update_layout(
        paper_bgcolor="#1E1E2E",
        plot_bgcolor="#1E1E2E",
        font=dict(color="#CDD6F4"),
        title=dict(
            text=f"{index_type} — {period}",
            font=dict(size=18, color="#CDD6F4"),
        ),
        xaxis=dict(showgrid=True, gridcolor="#313244", zeroline=False, color="#CDD6F4"),
        yaxis=dict(showgrid=True, gridcolor="#313244", zeroline=False, color="#CDD6F4",
                   tickformat=",.0f"),
        hovermode="x unified",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        margin=dict(l=60, r=20, t=60, b=40),
        height=580,
    )

    return jsonify(json.loads(fig.to_json()))


if __name__ == "__main__":
    app.run(debug=True, port=5050)
