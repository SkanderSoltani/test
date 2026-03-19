"""
US Market Quadrant Dashboard
============================
Reads from: market_quadrant_data.xlsx (same folder as this script)

Excel sheet layout (sheets: sentiment, economy, fundamental, valuation):
  Row 1  : headers — col A="date", col B="<Ind> Score", col C+= factor names
  Row 2+ : data, MOST RECENT FIRST (Mar-26 in row 2)
  Values : integers 0-100

Monthly Scores sheet:
  Row 1  : date, Sentiment Score, Economy Score, Fundamental Score, Valuation Score
  Row 2+ : data, most recent first

Run: python dashboard.py
"""

import os, sys
import pandas as pd
import numpy as np
import dash
from dash import dcc, html, Input, Output, State, callback_context
import plotly.graph_objects as go

# ── Config ─────────────────────────────────────────────────────────────────────
# Look for Excel file next to this script
_here = os.path.dirname(os.path.abspath(__file__))
EXCEL_PATH = os.path.join(_here, "market_quadrant_data.xlsx")

IND_COLORS = {
    "sentiment":   "#4a90d9",
    "economy":     "#2e8b98",
    "fundamental": "#2e7d32",
    "valuation":   "#546e7a",
}

SHEET = {
    "sentiment":   "sentiment",
    "economy":     "economy",
    "fundamental": "fundamental",
    "valuation":   "valuation",
    "history":     "Monthly Scores",
}

# ── Load Excel ─────────────────────────────────────────────────────────────────
def load_indicator(df):
    """
    Given a cleaned DataFrame for one indicator sheet:
      col 0 = date (str), col 1 = composite score (int), col 2+ = factors (int)
    Returns structured dict for dashboard use.
    """
    # Filter to rows where composite score column is numeric
    mask = pd.to_numeric(df.iloc[:, 1], errors="coerce").notna()
    df = df[mask].copy().reset_index(drop=True)

    if len(df) == 0:
        return None

    months     = df.iloc[:, 0].astype(str).tolist()
    scores     = pd.to_numeric(df.iloc[:, 1], errors="coerce").fillna(50).astype(int).tolist()
    factors    = list(df.columns[2:])
    fdata      = {f: pd.to_numeric(df[f], errors="coerce").fillna(0).astype(int).tolist() for f in factors}

    score      = scores[0]
    prev_score = scores[1] if len(scores) > 1 else score
    mom        = score - prev_score

    bar_vals   = [fdata[f][0] for f in factors]
    bar_prev   = [fdata[f][1] if len(fdata[f]) > 1 else 0 for f in factors]

    return {
        "score":        score,
        "mom":          mom,
        "months":       months,
        "scores":       scores,
        "spark_months": list(reversed(months)),
        "spark_scores": list(reversed(scores)),
        "factors":      factors,
        "bar_vals":     bar_vals,
        "bar_prev":     bar_prev,
        "latest":       months[0] if months else "Mar-26",
        "prev":         months[1] if len(months) > 1 else "Feb-26",
    }

def load_all():
    print(f"\n{'='*60}")
    print(f"  Excel path: {EXCEL_PATH}")
    print(f"  File exists: {os.path.exists(EXCEL_PATH)}")

    if not os.path.exists(EXCEL_PATH):
        print(f"  [ERROR] Excel file not found! Using built-in defaults.")
        print(f"  Place market_quadrant_data.xlsx next to dashboard.py")
        print(f"{'='*60}\n")
        return _defaults()

    try:
        xl = pd.read_excel(EXCEL_PATH, sheet_name=None, header=0)
    except Exception as e:
        print(f"  [ERROR] Cannot read Excel: {e}")
        return _defaults()

    print(f"  Sheets found: {list(xl.keys())}")

    data = {}
    for ind in ("sentiment", "economy", "fundamental", "valuation"):
        sname = SHEET[ind]
        if sname not in xl:
            print(f"  [WARN] Sheet '{sname}' not found — using defaults for {ind}")
            data[ind] = _defaults()[ind]
            continue
        result = load_indicator(xl[sname])
        if result is None:
            print(f"  [WARN] No valid data in sheet '{sname}' — using defaults")
            data[ind] = _defaults()[ind]
        else:
            data[ind] = result
            print(f"  {ind:12s}: score={result['score']:3d}  factors={len(result['factors'])}  months={result['months'][:3]}")

    # History sheet
    hname = SHEET["history"]
    if hname in xl:
        hdf = xl[hname]
        mask = pd.to_numeric(hdf.iloc[:, 1], errors="coerce").notna()
        hdf  = hdf[mask].reset_index(drop=True)
        labels = list(reversed(hdf.iloc[:, 0].astype(str).tolist()))
        series = {}
        for i, k in enumerate(("sentiment","economy","fundamental","valuation")):
            col = i + 1
            if col < len(hdf.columns):
                series[k] = list(reversed(pd.to_numeric(hdf.iloc[:, col], errors="coerce").fillna(0).astype(int).tolist()))
            else:
                series[k] = [50] * len(labels)
        data["hist_labels"] = labels
        data["hist_series"] = series
        print(f"  {'history':12s}: {len(labels)} months  {labels[0] if labels else '?'} → {labels[-1] if labels else '?'}")
    else:
        print(f"  [WARN] Sheet 'Monthly Scores' not found")
        data["hist_labels"] = []
        data["hist_series"] = {}

    print(f"{'='*60}\n")
    return data

def _defaults():
    """Built-in sample data used when Excel is missing or unreadable."""
    import numpy as np
    rng = np.random.default_rng(42)
    from datetime import date
    months_list, d = [], date(2006,1,1)
    while d <= date(2026,3,1):
        months_list.append(d.strftime("%b-%y"))
        m=d.month+1; y=d.year+(1 if m>12 else 0); d=date(y,m%12 or 12,1)
    N=len(months_list)
    ev={"sentiment":{19:-8,171:-20,174:12,192:-8},"economy":{19:-5,171:-18,174:15},"fundamental":{19:-3,171:-10,174:8},"valuation":{19:-10,171:-22,174:10,192:-15}}
    pm={"sentiment":(55,14,50),"economy":(50,10,52),"fundamental":(42,8,65),"valuation":(60,12,45)}
    fi={"sentiment":47,"economy":53,"fundamental":68,"valuation":15}
    hist={}
    for key,(start,vol,mean) in pm.items():
        data=[start]
        for i in range(1,N):
            p=data[-1]; shock=ev[key].get(i,0)
            data.append(int(np.clip(p+(mean-p)*0.04+(rng.random()-0.5)*vol+shock,3,97)))
        data[-1]=fi[key]; hist[key]=data

    def mk(ind, sc, factors, vals, prev):
        return {"score":sc,"mom":0,"months":["Mar-26","Feb-26","Jan-26","Dec-25","Nov-25","Oct-25"],
                "scores":[sc,sc,sc,sc,sc,sc],"spark_months":["Oct-25","Nov-25","Dec-25","Jan-26","Feb-26","Mar-26"],
                "spark_scores":[sc,sc,sc,sc,sc,sc],"factors":factors,"bar_vals":vals,"bar_prev":prev,
                "latest":"Mar-26","prev":"Feb-26"}

    d = {
        "sentiment": mk("sentiment",47,
            ["Market Momentum","52-Week H&L Spread","Inv. Volatility","Options Optimism","Equity Premium","High Yield Appetite","Gold Aversion","Super Sector Spread"],
            [62,72,41,49,39,73,30,12],[65,77,47,60,45,74,28,15]),
        "economy": mk("economy",53,
            ["Real GDP QoQ%","Labor Stats","Consumer Spending","PMI Index","Housing Starts","Ind. Production","World Trade","USD Strength"],
            [41,32,50,52,56,71,53,66],[44,35,52,54,58,72,55,67]),
        "fundamental": mk("fundamental",68,
            ["Op. Margin","ROA","EPS (12Mo Trail)","Profit Margin","Current Ratio","Asset/Debt"],
            [93,97,51,94,21,56],[93,97,50,94,22,53]),
        "valuation": mk("valuation",15,
            ["E/P Long Term","E/P Next Yr","Book-to-Price","CF/Price","Div Yield (12Mo)"],
            [15,19,13,13,17],[15,19,13,13,17]),
        "hist_labels": months_list,
        "hist_series": hist,
    }
    return d

DATA = load_all()

# ── Helpers ────────────────────────────────────────────────────────────────────
def scale_color(s):
    s = max(1, min(100, int(s or 50)))
    if s<=20: return "#d7191c"
    if s<=30: return "#e85b2a"
    if s<=40: return "#f5a400"
    if s<=50: return "#f5c800"
    if s<=60: return "#d4e157"
    if s<=70: return "#8bc34a"
    if s<=80: return "#4caf50"
    return "#1b7e24"

def mood(s):
    s = int(s or 50)
    if s<=20: return "Unattractive"
    if s<=35: return "Weak"
    if s<=45: return "Below Neutral"
    if s<=55: return "Neutral"
    if s<=65: return "Above Neutral"
    if s<=80: return "Favorable"
    return "Attractive"

def fmt_delta(v):
    v = int(v or 0)
    if v == 0: return "No Change"
    return f"+{v}" if v > 0 else str(v)

def delta_col(v):
    v = int(v or 0)
    if v == 0: return "#0057a8"
    return "#2e7d32" if v > 0 else "#c62828"

def shorten(f):
    """Shorten long factor names for bar chart x-axis display."""
    return (str(f)
        .replace("US Industrial Production MoM%", "Ind. Production")
        .replace("World Trade Volume MoM%",        "World Trade")
        .replace("Inverse Volatility Barometer",   "Inv. Volatility")
        .replace("Options Market Optimism",        "Options Optimism")
        .replace("52-Week High & Low Spread",      "52W H&L Spread")
        .replace("Earnings-to-Price (Long Term)",  "E/P Long")
        .replace("Earnings-to-Price (Next Yr Est.)", "E/P Next Yr")
        .replace("Equity Dividend Yield (12Mo)",   "Div Yield")
        .replace("Operating Margin (12Mo Trail)",  "Op. Margin")
        .replace("Return on Assets (ROA)",         "ROA")
        .replace("Asset to Debt Ratio",            "Asset/Debt")
        .replace("Cash Flow-to-Price",             "CF/Price")
        .replace("Consumer Spending",              "Consumer Sp.")
        .replace("Housing Starts",                 "Housing")
        .replace("US Dollar Strength",             "USD Strength"))

# ── Charts ─────────────────────────────────────────────────────────────────────
def make_spark(ind):
    d = DATA[ind]; col = IND_COLORS[ind]
    fig = go.Figure()
    fig.add_trace(go.Scatter(
        x=d["spark_months"], y=d["spark_scores"],
        mode="lines+markers", line=dict(color=col, width=2),
        marker=dict(size=5, color=col),
        hovertemplate="%{x}: %{y}<extra></extra>",
    ))
    fig.add_hline(y=50, line_color="#d0d4da", line_width=1, line_dash="dot")
    fig.update_layout(
        plot_bgcolor="white", paper_bgcolor="rgba(0,0,0,0)",
        margin=dict(l=28,r=8,t=4,b=28), height=110,
        yaxis=dict(range=[0,100], dtick=25, showgrid=False, zeroline=False,
                   tickfont=dict(size=8,color="#9ca3af"), ticklen=0),
        xaxis=dict(showgrid=False, tickfont=dict(size=8,color="#9ca3af"),
                   ticklen=0, tickangle=45),
        showlegend=False,
    )
    return fig

def make_bar(ind):
    d   = DATA[ind]
    col = IND_COLORS[ind]
    sc  = d["score"]
    lm  = d["latest"]
    pm  = d["prev"]

    factors   = d["factors"]
    bar_vals  = d["bar_vals"]
    bar_prev  = d["bar_prev"]

    # Shorten labels for display; keep full name for hover
    xlabels = [shorten(f) for f in factors]
    xfull   = [str(f) for f in factors]

    print(f"  make_bar({ind}): {len(factors)} factors, vals={bar_vals}")

    fig = go.Figure()

    # Bars
    fig.add_trace(go.Bar(
        name=lm,
        x=xlabels,
        y=bar_vals,
        marker_color=col,
        marker_line_width=0,
        customdata=xfull,
        hovertemplate="<b>%{customdata}</b><br>Score: %{y}<extra></extra>",
    ))

    # T-1 month diamonds
    if bar_prev and any(v > 0 for v in bar_prev):
        fig.add_trace(go.Scatter(
            name=pm,
            x=xlabels,
            y=bar_prev,
            mode="markers",
            marker=dict(symbol="diamond", color="#555", size=9),
            customdata=xfull,
            hovertemplate="<b>%{customdata}</b><br>Prev: %{y}<extra></extra>",
        ))

    # Score line
    fig.add_hline(
        y=sc,
        line_color="#1a3a5c", line_width=2, line_dash="dash",
        annotation_text=f"{ind.capitalize()} Score: {sc}",
        annotation_position="top left",
        annotation_font_color="#1a3a5c", annotation_font_size=11,
    )

    fig.update_layout(
        plot_bgcolor="white",
        paper_bgcolor="white",
        margin=dict(l=44, r=16, t=36, b=110),
        height=400,
        yaxis=dict(
            range=[0, 100], dtick=10,
            showgrid=True, gridcolor="rgba(0,0,0,0.06)",
            zeroline=False,
            tickfont=dict(size=10, color="#9ca3af"), ticklen=0,
        ),
        xaxis=dict(
            type="category",
            categoryorder="array",
            categoryarray=xlabels,
            showgrid=False,
            tickangle=-38,
            tickfont=dict(size=9, color="#333"),
            ticklen=0,
            automargin=True,
        ),
        legend=dict(
            orientation="h", y=-0.32,
            font=dict(size=10), bgcolor="rgba(0,0,0,0)",
        ),
        bargap=0.3,
    )
    return fig

def make_history():
    labels = DATA.get("hist_labels", [])
    series = DATA.get("hist_series", {})
    lc = {
        "sentiment":   "#4a90d9",
        "economy":     "#e07b39",
        "fundamental": "#2e7d32",
        "valuation":   "#5c35a8",
    }
    fig = go.Figure()
    for key, color in lc.items():
        vals = series.get(key, [])
        fig.add_trace(go.Scatter(
            x=list(range(len(labels))), y=vals,
            mode="lines", line=dict(color=color, width=1.5),
            name=key.capitalize()+" Score",
            hovertemplate="%{text}: %{y}<extra></extra>",
            text=labels,
        ))
    sparse = [l if i % 6 == 0 else "" for i,l in enumerate(labels)]
    fig.update_layout(
        plot_bgcolor="white", paper_bgcolor="white",
        margin=dict(l=40,r=16,t=16,b=90), height=420,
        yaxis=dict(range=[0,100], dtick=10, showgrid=True,
                   gridcolor="rgba(0,0,0,0.05)", zeroline=False,
                   tickfont=dict(size=10,color="#9ca3af"), ticklen=0),
        xaxis=dict(
            tickvals=list(range(0,len(labels),6)),
            ticktext=[labels[i] for i in range(0,len(labels),6)],
            tickangle=90, showgrid=False,
            tickfont=dict(size=9,color="#9ca3af"), ticklen=0,
        ),
        legend=dict(orientation="h", y=-0.2, font=dict(size=11), bgcolor="rgba(0,0,0,0)"),
        hovermode="x unified",
    )
    return fig

# ── CSS ────────────────────────────────────────────────────────────────────────
CSS = """
* { box-sizing:border-box; margin:0; padding:0; }
html,body,#react-entry-point,#_dash-app-content {
    height:100%; width:100%; overflow-x:hidden;
}
body { font-family:'DM Sans',system-ui,sans-serif; background:#f0f2f5; }
.nav-btn { font-size:12px; font-weight:600; letter-spacing:0.03em;
    color:rgba(255,255,255,0.6); background:transparent; border:none;
    cursor:pointer; padding:6px 14px; border-radius:4px;
    font-family:'DM Sans',sans-serif; white-space:nowrap;
    transition:background 0.15s,color 0.15s; }
.nav-btn:hover { background:rgba(255,255,255,0.12); color:white; }
.nav-btn.active { background:#c8972a !important; color:white !important; }
.kpi-card { background:white; border-radius:10px; border:1px solid #e5e7eb;
    padding:18px 18px 14px; cursor:pointer; position:relative; overflow:hidden;
    transition:border-color 0.15s,box-shadow 0.15s; }
.kpi-card:hover { border-color:#00295c; box-shadow:0 4px 16px rgba(0,41,92,0.1); }
.change-row { display:flex; justify-content:space-between; align-items:center;
    padding:10px 14px; border-bottom:0.5px solid #f3f4f6; }
.change-row:last-child { border-bottom:none; }
"""

# ── App ────────────────────────────────────────────────────────────────────────
app = dash.Dash(
    __name__,
    external_stylesheets=["https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&display=swap"],
    suppress_callback_exceptions=True,
    meta_tags=[{"name":"viewport","content":"width=device-width,initial-scale=1"}],
)
app.title = "US Market Quadrant Indicators"

app.index_string = (
    "<!DOCTYPE html><html><head>{%metas%}<title>{%title%}</title>{%favicon%}{%css%}"
    "<style>" + CSS + "</style></head><body>{%app_entry%}"
    "<footer>{%config%}{%scripts%}{%renderer%}</footer>"
    "<script>"
    "document.addEventListener('click',function(e){"
    "  var c=e.target.closest('[data-kpi]');"
    "  if(!c)return;"
    "  var b=document.getElementById('kpi-btn-'+c.getAttribute('data-kpi'));"
    "  if(b)b.click();"
    "});"
    "</script>"
    "</body></html>"
)

HIDDEN = html.Div([
    html.Button(id="kpi-btn-sentiment",   n_clicks=0, style={"display":"none"}),
    html.Button(id="kpi-btn-economy",     n_clicks=0, style={"display":"none"}),
    html.Button(id="kpi-btn-fundamental", n_clicks=0, style={"display":"none"}),
    html.Button(id="kpi-btn-valuation",   n_clicks=0, style={"display":"none"}),
], style={"display":"none"})

app.layout = html.Div([
    dcc.Store(id="page-store", data="overview"),
    HIDDEN,
    html.Div(id="topbar-slot"),
    html.Div(id="content-slot", style={"flex":"1"}),
    html.Div([
        html.Span("Source: Bloomberg, February 28, 2026.",
                  style={"fontSize":"11px","color":"rgba(255,255,255,0.4)"}),
        html.Span("Past performance is no guarantee of future results.",
                  style={"fontSize":"11px","color":"rgba(255,255,255,0.4)"}),
        html.Span("© 2026 Charles Schwab & Co., Inc.",
                  style={"fontSize":"11px","color":"rgba(255,255,255,0.4)"}),
    ], style={"display":"flex","justifyContent":"space-between","alignItems":"center",
              "padding":"12px 32px","background":"#00295c",
              "borderTop":"1px solid rgba(255,255,255,0.08)"}),
], style={"display":"flex","flexDirection":"column","minHeight":"100vh","width":"100%","background":"#f0f2f5"})

# ── Routing ────────────────────────────────────────────────────────────────────
@app.callback(
    Output("page-store","data"),
    Input("nav-overview","n_clicks"), Input("nav-sentiment","n_clicks"),
    Input("nav-economy","n_clicks"),  Input("nav-fundamental","n_clicks"),
    Input("nav-valuation","n_clicks"),Input("nav-history","n_clicks"),
    Input("kpi-btn-sentiment","n_clicks"), Input("kpi-btn-economy","n_clicks"),
    Input("kpi-btn-fundamental","n_clicks"), Input("kpi-btn-valuation","n_clicks"),
    State("page-store","data"), prevent_initial_call=True,
)
def route(*args):
    current = args[-1]
    ctx = callback_context
    if not ctx.triggered: return current
    trig = ctx.triggered[0]["prop_id"].split(".")[0]
    return {"nav-overview":"overview","nav-sentiment":"sentiment","nav-economy":"economy",
            "nav-fundamental":"fundamental","nav-valuation":"valuation","nav-history":"history",
            "kpi-btn-sentiment":"sentiment","kpi-btn-economy":"economy",
            "kpi-btn-fundamental":"fundamental","kpi-btn-valuation":"valuation"}.get(trig, current)

# ── Render ─────────────────────────────────────────────────────────────────────
@app.callback(
    Output("topbar-slot","children"),
    Output("content-slot","children"),
    Input("page-store","data"),
)
def render(page):
    pages = [("Overview","overview"),("Sentiment","sentiment"),("Economy","economy"),
             ("Fundamental","fundamental"),("Valuation","valuation"),("Monthly Scores","history")]
    nav = [html.Button(lbl, id=f"nav-{pid}", n_clicks=0,
                       className=f"nav-btn {'active' if pid==page else ''}")
           for lbl,pid in pages]
    tb = html.Div([
        html.Div([
            html.Div([
                html.Span("charles",style={"fontStyle":"italic","fontWeight":"700","fontSize":"12px","color":"#00295c","display":"block"}),
                html.Span("SCHWAB", style={"fontSize":"8px","letterSpacing":"0.15em","fontWeight":"700","color":"#00295c","display":"block"}),
            ],style={"background":"white","padding":"5px 11px","borderRadius":"4px","lineHeight":"1.2"}),
            html.Span("Asset Management",style={"fontSize":"11px","color":"rgba(255,255,255,0.45)","marginLeft":"14px"}),
        ],style={"display":"flex","alignItems":"center"}),
        html.Div(nav, style={"display":"flex","gap":"2px","alignItems":"center"}),
    ],style={"background":"#00295c","height":"60px","display":"flex","alignItems":"center",
             "justifyContent":"space-between","padding":"0 32px","borderBottom":"3px solid #c8972a","width":"100%"})

    BG = "#f0f2f5"
    MH = "calc(100vh - 123px)"

    def legend():
        segs=[("1–20","#d7191c"),("21–30","#e85b2a"),("31–40","#f5a400"),("41–50","#f5c800"),
              ("51–60","#d4e157"),("61–70","#8bc34a"),("71–80","#4caf50"),("81–100","#1b7e24")]
        return html.Div([
            html.Div("SCORE SCALE",style={"fontSize":"10px","fontWeight":"600","letterSpacing":"0.12em","color":"#9ca3af","marginBottom":"8px"}),
            html.Div([html.Div([
                html.Div(style={"background":c,"height":"10px","borderRadius":"2px","marginBottom":"3px"}),
                html.Div(l,style={"fontSize":"9px","color":"#9ca3af","textAlign":"center"}),
            ],style={"flex":"1"}) for l,c in segs],style={"display":"flex","gap":"3px","marginBottom":"5px"}),
            html.Div([html.Span("Fear / Unattractive"),html.Span("Neutral"),html.Span("Greed / Attractive")],
                     style={"display":"flex","justifyContent":"space-between","fontSize":"10px","color":"#6b7280"}),
        ],style={"background":"white","borderRadius":"10px","border":"1px solid #e5e7eb","padding":"14px 18px"})

    # ── OVERVIEW ───────────────────────────────────────────────────────────────
    if page == "overview":
        desc_texts = {
            "sentiment":   "Reflects investor mood — whether the market is fearful or greedy",
            "economy":     "Reflects internal health of the US economy — attractive or unattractive",
            "fundamental": "Reflects financial strength of US companies — attractive or unattractive",
            "valuation":   "Reflects market valuation of US companies — attractive or unattractive",
        }
        kpis = []
        for k in ("sentiment","economy","fundamental","valuation"):
            d=DATA[k]; s=d["score"]; col=scale_color(s)
            up=d["mom"]>0; diff=abs(d["mom"])
            kpis.append(html.Div([
                html.Div(k.upper(),style={"fontSize":"10px","fontWeight":"600","letterSpacing":"0.12em","color":"#9ca3af","marginBottom":"8px"}),
                html.Div(str(s),style={"fontSize":"44px","fontWeight":"700","color":col,"lineHeight":"1","marginBottom":"6px"}),
                html.Div(html.Div(style={"width":f"{s}%","height":"5px","background":col,"borderRadius":"3px"}),
                         style={"height":"5px","background":"#f0f2f5","borderRadius":"3px","marginBottom":"8px"}),
                dcc.Graph(figure=make_spark(k),config={"displayModeBar":False},style={"height":"110px","margin":"0 -4px"}),
                html.Div([
                    html.Span(mood(s),style={"fontSize":"11px","color":"#6b7280"}),
                    html.Span(f"{'▲' if up else '▼'} {diff}",
                              style={"fontSize":"11px","fontWeight":"600","color":"#2e7d32" if up else "#c62828"}),
                ],style={"display":"flex","justifyContent":"space-between","alignItems":"center","marginTop":"6px"}),
            ], className="kpi-card", **{"data-kpi":k},
               style={"borderTop":f"3px solid {IND_COLORS[k]}"}))

        descs = [html.Div([
            html.Div(k.upper(),style={"fontSize":"10px","fontWeight":"600","letterSpacing":"0.12em","color":"#9ca3af","marginBottom":"6px"}),
            html.Div(desc_texts[k],style={"fontSize":"11px","color":"#4b5563","lineHeight":"1.6"}),
        ],style={"background":"white","borderRadius":"10px","border":"1px solid #e5e7eb","padding":"14px 16px"})
        for k in ("sentiment","economy","fundamental","valuation")]

        latest = DATA["sentiment"]["latest"].upper()
        content = html.Div([
            html.Div(f"U.S. MARKET · {latest}",
                     style={"fontSize":"10px","fontWeight":"600","letterSpacing":"0.18em","color":"#c8972a","marginBottom":"6px"}),
            html.Div("US Market Quadrant Indicators",
                     style={"fontSize":"24px","fontWeight":"700","color":"#00295c","marginBottom":"4px","letterSpacing":"-0.01em"}),
            html.Div("Four indicators assess market health on a 0–100 scale. 50 = neutral. Click any card to drill in.",
                     style={"fontSize":"13px","color":"#6b7280","marginBottom":"24px"}),
            html.Div(kpis, style={"display":"grid","gridTemplateColumns":"repeat(4,1fr)","gap":"16px","marginBottom":"16px"}),
            html.Div(descs,style={"display":"grid","gridTemplateColumns":"repeat(4,1fr)","gap":"16px","marginBottom":"16px"}),
            legend(),
        ],style={"padding":"28px 32px","background":BG,"minHeight":MH})

    # ── DETAIL ─────────────────────────────────────────────────────────────────
    elif page in ("sentiment","economy","fundamental","valuation"):
        d=DATA[page]; s=d["score"]; col=scale_color(s); ic=IND_COLORS[page]
        lm=d["latest"]; pm_lbl=d["prev"]
        meta = {
            "sentiment":   ("Market Sentiment Indicator","fearful","greedy","#4a90d9"),
            "economy":     ("Economy Indicator","attractive","unattractive","#2e7d8a"),
            "fundamental": ("Fundamental Indicator","attractive","unattractive","#2e7d32"),
            "valuation":   ("Valuation Indicator","attractive","unattractive","#546e7a"),
        }
        name,w1,w2,bc = meta[page]
        sc=d["scores"]
        qoq  = s - sc[2] if len(sc)>2 else 0
        mid  = s - sc[5] if len(sc)>5 else 0
        hist_vals = DATA.get("hist_series",{}).get(page,[])
        long_t = s - hist_vals[0] if hist_vals else 0

        def cr(period, val):
            return html.Div([
                html.Span(period, style={"fontSize":"12px","color":"#6b7280"}),
                html.Span(
                    ("▲ " if val>0 else "▼ " if val<0 else "") + fmt_delta(val),
                    style={"fontSize":"12px","fontWeight":"600","color":delta_col(val)}
                ),
            ], className="change-row")

        content = html.Div([
            html.Div([
                html.Div(f"INDICATOR DETAIL · {lm.upper()}",
                         style={"fontSize":"10px","fontWeight":"600","letterSpacing":"0.18em","color":"#c8972a","marginBottom":"4px"}),
                html.Div(name, style={"fontSize":"22px","fontWeight":"700","color":"#00295c","letterSpacing":"-0.01em"}),
                html.Div(f"Reflects whether market is {w1} or {w2}",
                         style={"fontSize":"12px","color":"#9ca3af","marginTop":"2px"}),
            ],style={"marginBottom":"20px"}),
            html.Div([
                # Chart
                html.Div([
                    html.Div([
                        html.Span(f"Sub-indicator breakdown — {lm}",
                                  style={"fontSize":"13px","fontWeight":"600","color":"#374151"}),
                        html.Div([
                            html.Div([html.Div(style={"width":"10px","height":"10px","borderRadius":"2px","background":ic,"marginRight":"5px"}),html.Span(lm,style={"fontSize":"11px","color":"#6b7280"})],style={"display":"flex","alignItems":"center"}),
                            html.Div([html.Div(style={"width":"14px","height":"2px","background":"#1a3a5c","marginRight":"5px"}),html.Span(f"Score ({s})",style={"fontSize":"11px","color":"#6b7280"})],style={"display":"flex","alignItems":"center"}),
                            html.Div([html.Span("◆",style={"fontSize":"11px","color":"#888","marginRight":"4px"}),html.Span(pm_lbl,style={"fontSize":"11px","color":"#6b7280"})],style={"display":"flex","alignItems":"center"}),
                        ],style={"display":"flex","gap":"16px"}),
                    ],style={"display":"flex","justifyContent":"space-between","alignItems":"center","marginBottom":"12px"}),
                    dcc.Graph(figure=make_bar(page), config={"displayModeBar":False}, style={"height":"420px"}),
                ],style={"background":"white","borderRadius":"10px","border":"1px solid #e5e7eb","padding":"20px","flex":"1","minWidth":"0"}),
                # Stats
                html.Div([
                    html.Div([
                        html.Div(f"{page.upper()} SCORE",
                                 style={"fontSize":"10px","fontWeight":"600","letterSpacing":"0.12em","color":"#9ca3af","marginBottom":"8px","textAlign":"center"}),
                        html.Div(str(s),
                                 style={"fontSize":"60px","fontWeight":"700","color":col,"lineHeight":"1","textAlign":"center","marginBottom":"4px"}),
                        html.Div(mood(s), style={"fontSize":"13px","color":"#6b7280","textAlign":"center"}),
                    ],style={"background":"white","borderRadius":"10px","border":"1px solid #e5e7eb","padding":"24px 16px"}),
                    html.Div([
                        html.Div("SCORE CHANGES",
                                 style={"fontSize":"10px","fontWeight":"600","letterSpacing":"0.1em","color":"#374151",
                                        "padding":"10px 14px","background":"#f9fafb","borderBottom":"1px solid #e5e7eb"}),
                        cr("Month over month",     d["mom"]),
                        cr("Quarter over quarter", qoq),
                        cr("6-month trend",        mid),
                        cr("Long-term trend",      long_t),
                    ],style={"background":"white","borderRadius":"10px","border":"1px solid #e5e7eb","overflow":"hidden"}),
                    html.Div([
                        html.Div("6-MONTH TREND",style={"fontSize":"10px","fontWeight":"600","letterSpacing":"0.1em","color":"#374151","marginBottom":"4px"}),
                        dcc.Graph(figure=make_spark(page),config={"displayModeBar":False},style={"height":"120px"}),
                    ],style={"background":"white","borderRadius":"10px","border":"1px solid #e5e7eb","padding":"14px"}),
                    html.Div([
                        html.P([
                            html.Strong(name,style={"color":"#00295c"}),
                            " reflects overall market indicators — conditions are ",
                            html.Em(w1,style={"color":bc,"fontStyle":"italic","fontWeight":"600"}),
                            " or ",
                            html.Em(w2,style={"color":bc,"fontStyle":"italic","fontWeight":"600"}),
                            " for investors.",
                        ],style={"fontSize":"12px","color":"#4b5563","lineHeight":"1.7","margin":"0"}),
                    ],style={"background":"white","padding":"14px","borderLeft":f"3px solid {bc}",
                             "border":"1px solid #e5e7eb","borderRadius":"0 10px 10px 0"}),
                ],style={"display":"flex","flexDirection":"column","gap":"14px","width":"300px","flexShrink":"0"}),
            ],style={"display":"flex","gap":"20px","alignItems":"flex-start"}),
        ],style={"padding":"28px 32px","background":BG,"minHeight":MH})

    # ── HISTORY ────────────────────────────────────────────────────────────────
    else:
        labels=DATA.get("hist_labels",[]); series=DATA.get("hist_series",{})
        def hmom(k):
            v=series.get(k,[])
            return v[-1]-v[-2] if len(v)>=2 else 0
        mom_row=[(lbl,hmom(k)) for k,lbl in [("sentiment","Sentiment"),("economy","Economy"),("fundamental","Fundamental"),("valuation","Valuation")]]
        ic2={"Sentiment":"#4a90d9","Economy":"#e07b39","Fundamental":"#2e7d32","Valuation":"#5c35a8"}

        content = html.Div([
            html.Div("HISTORICAL VIEW · ALL DATA",
                     style={"fontSize":"10px","fontWeight":"600","letterSpacing":"0.18em","color":"#c8972a","marginBottom":"4px"}),
            html.Div("Monthly Quadrant Scores",
                     style={"fontSize":"22px","fontWeight":"700","color":"#00295c","marginBottom":"4px","letterSpacing":"-0.01em"}),
            html.Div(f"{labels[0] if labels else '—'} → {labels[-1] if labels else '—'} · {len(labels)} monthly observations",
                     style={"fontSize":"12px","color":"#9ca3af","marginBottom":"20px"}),
            html.Div(
                dcc.Graph(figure=make_history(),config={"displayModeBar":False},style={"height":"440px"}),
                style={"background":"white","borderRadius":"10px","border":"1px solid #e5e7eb","padding":"20px","marginBottom":"16px"},
            ),
            html.Div([
                html.Div("LATEST MONTH-OVER-MONTH CHANGES",
                         style={"fontSize":"10px","fontWeight":"600","letterSpacing":"0.1em","color":"#374151",
                                "padding":"10px 16px","background":"#f9fafb","borderBottom":"1px solid #e5e7eb"}),
                html.Div([
                    html.Div("Period",style={"padding":"10px 16px","fontSize":"12px","color":"#6b7280","fontWeight":"600","flex":"1.4"}),
                    *[html.Div(lbl,style={"padding":"10px","textAlign":"center","fontSize":"12px","fontWeight":"700","color":ic2[lbl],"flex":"1"}) for lbl,_ in mom_row],
                ],style={"display":"flex","borderBottom":"0.5px solid #f3f4f6"}),
                html.Div([
                    html.Div("MoM change",style={"padding":"10px 16px","fontSize":"13px","color":"#374151","fontWeight":"500","flex":"1.4"}),
                    *[html.Div(fmt_delta(v),style={"padding":"10px","textAlign":"center","fontSize":"14px","fontWeight":"700",
                              "color":"#c62828" if v<0 else "#2e7d32" if v>0 else "#0057a8","flex":"1"}) for _,v in mom_row],
                ],style={"display":"flex"}),
            ],style={"background":"white","borderRadius":"10px","border":"1px solid #e5e7eb","overflow":"hidden"}),
        ],style={"padding":"28px 32px","background":BG,"minHeight":MH})

    return tb, content

if __name__ == "__main__":
    app.run(debug=True)
