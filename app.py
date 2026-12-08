"""
StayVista | Owner Success & Key Account Management Command Center


Run:
    pip install -r requirements.txt
    streamlit run app.py

Data:
    Reads `StayVista_Data.xlsx` from the same folder (sheets: Owner Portfolio,
    Escalations, Project Tracker) or any workbook uploaded via the sidebar.
    The raw data is never modified; every calculated field is derived in memory.

Key modelling decisions (also documented inside the app, Methodology expander)
------------------------------------------------------------------------------
* "Today" is a selectable as-of date. The workbook is a snapshot taken around
  21-Oct-2026; evaluating SLAs against the real calendar date would flag every
  ticket as breached. Default = latest date found in the data.
* Risk Score = (10 - NPS) + 2 x Open Tickets + Oldest Open Ticket Days / 3
  Healthy < 9 | Warning 9 - <16 | Critical >= 16
* KAM Score = 40% Avg NPS (x10) + 30% Activation + 20% SLA/ticket health
              + 10% portfolio risk health (inverted, capped at RISK_CAP)
* SLA: Days Open = As-of - Date Raised (open tickets). Closed tickets use
  Last Update as the closure proxy because the sheet has no close date.
* Project health compares Completion % with time-elapsed (expected) progress.
"""

from __future__ import annotations

import inspect
from datetime import date, datetime
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

# ----------------------------------------------------------------------------
# 0. PAGE CONFIG, DESIGN TOKENS & GLOBAL CSS
# ----------------------------------------------------------------------------
st.set_page_config(
    page_title="StayVista | Owner Success Command Center",
    page_icon="🏡",
    layout="wide",
    initial_sidebar_state="expanded",
)

NAVY = "#0F172A"
GREEN = "#22C55E"
AMBER = "#F59E0B"
RED = "#EF4444"
BG = "#F8FAFC"
SLATE = "#64748B"
BORDER = "#E2E8F0"
BLUE = "#3B82F6"
TEAL = "#14B8A6"

RISK_COLORS = {"Healthy": GREEN, "Warning": AMBER, "Critical": RED}
NPS_COLORS = {"Promoter": GREEN, "Passive": AMBER, "Detractor": RED}
HEALTH_COLORS = {"Green": GREEN, "Amber": AMBER, "Red": RED}
RISK_CAP = 25.0           # risk score at which the "risk health" component of KAM score hits 0
RECENT_LOGIN_DAYS_DEFAULT = 30

CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
html, body, [class*="css"], .stApp { font-family: 'Inter', -apple-system, 'Segoe UI', sans-serif; }
.stApp { background: #F8FAFC; }
#MainMenu, footer, [data-testid="stToolbar"] { visibility: hidden; }
header[data-testid="stHeader"] { background: transparent; }
.block-container { padding-top: 1.4rem; padding-bottom: 3rem; max-width: 1480px; }

/* Sidebar */
section[data-testid="stSidebar"] { background: #0F172A; }
section[data-testid="stSidebar"] * { color: #CBD5E1; }
section[data-testid="stSidebar"] h1, section[data-testid="stSidebar"] h2,
section[data-testid="stSidebar"] h3 { color: #F8FAFC !important; }
section[data-testid="stSidebar"] [data-baseweb="select"] * { color: #0F172A !important; }
section[data-testid="stSidebar"] input { color: #0F172A !important; }
section[data-testid="stSidebar"] hr { border-color: #1E293B; }

/* Header */
.sv-header { display:flex; justify-content:space-between; align-items:flex-end; margin-bottom: 14px; }
.sv-title { font-size: 26px; font-weight: 800; color: #0F172A; letter-spacing: -0.5px; line-height: 1.15; }
.sv-sub { font-size: 13px; color: #64748B; margin-top: 4px; }
.sv-pill { background:#fff; border:1px solid #E2E8F0; border-radius:999px; padding:6px 14px;
           font-size:12px; color:#475569; font-weight:500; box-shadow:0 1px 2px rgba(15,23,42,.04); }
.sv-pill b { color:#0F172A; }

/* Tabs */
.stTabs [data-baseweb="tab-list"] { gap: 4px; border-bottom: 1px solid #E2E8F0; }
.stTabs [data-baseweb="tab"] { height: 44px; padding: 0 18px; font-weight: 600; color: #64748B; border-radius: 8px 8px 0 0; }
.stTabs [aria-selected="true"] { color: #0F172A !important; }
.stTabs [data-baseweb="tab-highlight"] { background-color: #0F172A; height: 3px; }

/* KPI cards */
.kpi { background:#fff; border:1px solid #E2E8F0; border-radius:14px; padding:16px 18px 14px;
       box-shadow:0 1px 3px rgba(15,23,42,.05), 0 4px 14px rgba(15,23,42,.04); height:100%; min-height:132px; }
.kpi-label { font-size:11.5px; font-weight:600; color:#64748B; text-transform:uppercase; letter-spacing:.6px; }
.kpi-value { font-size:30px; font-weight:800; color:#0F172A; letter-spacing:-1px; margin:6px 0 6px; line-height:1.05; }
.kpi-sub { font-size:12px; color:#64748B; margin-top:6px; }
.chip { display:inline-block; font-size:11.5px; font-weight:600; padding:2px 8px; border-radius:999px; }
.chip.good { background:#DCFCE7; color:#15803D; } .chip.bad { background:#FEE2E2; color:#B91C1C; }
.chip.warn { background:#FEF3C7; color:#B45309; } .chip.neutral { background:#F1F5F9; color:#475569; }

/* Panels (bordered containers) */
div[data-testid="stVerticalBlockBorderWrapper"], [class*="st-key-panel"] {
    background:#fff; border-radius:14px; }
[class*="st-key-panel"] { border:1px solid #E2E8F0; padding:18px 20px 10px;
    box-shadow:0 1px 3px rgba(15,23,42,.05), 0 4px 14px rgba(15,23,42,.04); }
.panel-title { font-size:15px; font-weight:700; color:#0F172A; margin-bottom:2px; }
.panel-sub { font-size:12px; color:#64748B; margin-bottom:8px; }

/* Insight cards */
.ins { background:#fff; border:1px solid #E2E8F0; border-radius:14px; padding:16px 18px;
       box-shadow:0 1px 3px rgba(15,23,42,.05), 0 4px 14px rgba(15,23,42,.04); height:100%; }
.ins h4 { margin:0 0 10px; font-size:13px; font-weight:700; text-transform:uppercase; letter-spacing:.6px; }
.ins.risk { border-top:4px solid #EF4444; } .ins.risk h4 { color:#B91C1C; }
.ins.act { border-top:4px solid #F59E0B; } .ins.act h4 { color:#B45309; }
.ins.pos { border-top:4px solid #22C55E; } .ins.pos h4 { color:#15803D; }
.ins ul { margin:0; padding-left:18px; } .ins li { font-size:13px; color:#334155; line-height:1.55; margin-bottom:7px; }
.ins li b { color:#0F172A; }

/* KAM scorecard */
.kam { background:#fff; border:1px solid #E2E8F0; border-radius:14px; padding:18px;
       box-shadow:0 1px 3px rgba(15,23,42,.05), 0 4px 14px rgba(15,23,42,.04); }
.kam-top { display:flex; justify-content:space-between; align-items:center; }
.kam-name { font-size:18px; font-weight:800; color:#0F172A; }
.rank { background:#0F172A; color:#fff; font-size:11px; font-weight:700; padding:3px 10px; border-radius:999px; }
.kam-score { font-size:38px; font-weight:800; letter-spacing:-1.5px; color:#0F172A; margin:8px 0 2px; }
.kam-grid { display:grid; grid-template-columns:1fr 1fr 1fr; gap:10px; margin-top:12px; }
.kam-grid div { background:#F8FAFC; border-radius:10px; padding:8px 10px; }
.kam-grid span { display:block; font-size:10.5px; color:#64748B; text-transform:uppercase; letter-spacing:.4px; }
.kam-grid b { font-size:15px; color:#0F172A; }

/* Project cards */
.proj { background:#fff; border:1px solid #E2E8F0; border-radius:14px; padding:16px 18px; margin-bottom:12px;
        box-shadow:0 1px 3px rgba(15,23,42,.05); }
.proj-top { display:flex; justify-content:space-between; align-items:flex-start; gap:8px; }
.proj-name { font-size:14.5px; font-weight:700; color:#0F172A; }
.proj-meta { font-size:12px; color:#64748B; margin-top:3px; }
.bar-bg { background:#E2E8F0; border-radius:999px; height:9px; margin:12px 0 6px; position:relative; }
.bar-fill { height:9px; border-radius:999px; }
.bar-mark { position:absolute; top:-4px; width:2px; height:17px; background:#0F172A; }
.proj-foot { display:flex; justify-content:space-between; font-size:12px; color:#475569; }
.proj-next { font-size:12px; color:#475569; margin-top:8px; padding-top:8px; border-top:1px dashed #E2E8F0; }
.badge { font-size:11px; font-weight:700; padding:3px 10px; border-radius:999px; white-space:nowrap; }
.badge.Green { background:#DCFCE7; color:#15803D; } .badge.Amber { background:#FEF3C7; color:#B45309; }
.badge.Red { background:#FEE2E2; color:#B91C1C; }

/* Readability safeguards (keep text dark on light cards even if the viewer's browser/OS is in dark mode) */
[data-testid="stMain"] h1, [data-testid="stMain"] h2, [data-testid="stMain"] h3,
[data-testid="stMain"] h4, [data-testid="stMain"] h5 { color:#0F172A !important; }
[data-testid="stExpander"] { background:#fff; border:1px solid #E2E8F0; border-radius:12px; }
[data-testid="stExpander"] summary, [data-testid="stExpander"] summary * { color:#0F172A !important; }
[data-testid="stExpander"] [data-testid="stMarkdownContainer"] * { color:#334155 !important; }
[data-testid="stExpander"] [data-testid="stMarkdownContainer"] strong { color:#0F172A !important; }
[data-testid="stMain"] [data-testid="stCaptionContainer"] * { color:#64748B !important; }
[data-testid="stMain"] label p { color:#334155 !important; }
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)


# ----------------------------------------------------------------------------
# 1. SMALL UI HELPERS
# ----------------------------------------------------------------------------
_panel_counter = {"n": 0}


def panel(title: str = "", subtitle: str = ""):
    """Rounded, shadowed card container with optional title block."""
    _panel_counter["n"] += 1
    c = st.container(key=f"panel_{_panel_counter['n']}")
    if title:
        c.markdown(f'<div class="panel-title">{title}</div><div class="panel-sub">{subtitle}</div>',
                   unsafe_allow_html=True)
    return c


def show_chart(fig: go.Figure, key: str | None = None) -> None:
    """Version-safe plotly render (Streamlit renamed use_container_width -> width)."""
    params = inspect.signature(st.plotly_chart).parameters
    kwargs = {"width": "stretch"} if "width" in params else {"use_container_width": True}
    st.plotly_chart(fig, key=key, config={"displayModeBar": False}, **kwargs)


def show_df(obj, height: int | None = None, **kw) -> None:
    """Version-safe dataframe render."""
    params = inspect.signature(st.dataframe).parameters
    kwargs = {"width": "stretch"} if "width" in params else {"use_container_width": True}
    if height is not None:
        kwargs["height"] = height
    st.dataframe(obj, hide_index=True, **kwargs, **kw)


def style_fig(fig: go.Figure, height: int = 340, legend: bool = True) -> go.Figure:
    fig.update_layout(
        height=height, margin=dict(l=8, r=8, t=10, b=8),
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Inter, sans-serif", size=12, color="#334155"),
        showlegend=legend, legend=dict(orientation="h", y=-0.18, x=0, font=dict(size=11)),
        hoverlabel=dict(bgcolor=NAVY, font=dict(color="white", family="Inter")),
    )
    fig.update_xaxes(showgrid=False, linecolor=BORDER, zeroline=False)
    fig.update_yaxes(gridcolor="#EEF2F7", zeroline=False)
    return fig


def kpi_card(label: str, value: str, sub: str = "", chip: str = "", kind: str = "neutral") -> str:
    chip_html = f'<span class="chip {kind}">{chip}</span>' if chip else ""
    return (f'<div class="kpi"><div class="kpi-label">{label}</div><div class="kpi-value">{value}</div>'
            f'{chip_html}<div class="kpi-sub">{sub}</div></div>')


def fmt_date(d) -> str:
    return pd.Timestamp(d).strftime("%d %b %Y")


def pct(x: float, d: int = 0) -> str:
    return f"{x * 100:.{d}f}%"


# ----------------------------------------------------------------------------
# 2. DATA LOADING & CLEANING
# ----------------------------------------------------------------------------
DEFAULT_FILE = Path(__file__).parent / "StayVista_Data.xlsx"

COLUMN_MAP = {
    "property id": "Property ID", "property name": "Property Name", "region": "Region", "kam": "KAM",
    "owner segment": "Owner Segment", "owner nps": "Owner NPS", "app activated": "App Activated",
    "last app login": "Last App Login", "open tickets": "Open Tickets",
    "oldest open ticket (days)": "Oldest Open Ticket Days", "last owner contact": "Last Owner Contact",
    "current status": "Current Status",
    "ticket id": "Ticket ID", "issue category": "Issue Category", "date raised": "Date Raised",
    "priority": "Priority", "assigned team": "Assigned Team", "current owner": "Current Owner",
    "last update": "Last Update", "status": "Status", "target tat (days)": "Target TAT Days",
    "target tat days": "Target TAT Days",
    "initiative id": "Initiative ID", "initiative": "Initiative", "objective": "Objective",
    "owner": "Owner", "start date": "Start Date", "due date": "Due Date", "completion %": "Completion %",
    "dependency / risk": "Dependency Risk", "dependency/risk": "Dependency Risk", "next action": "Next Action",
}


def _clean_cols(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [COLUMN_MAP.get(str(c).strip().lower(), str(c).strip()) for c in df.columns]
    return df


@st.cache_data(show_spinner=False)
def load_workbook(file_bytes: bytes | None, path: str):
    """Read the three source sheets; returns (owners, escalations, projects) raw-cleaned frames."""
    src = pd.io.common.BytesIO(file_bytes) if file_bytes else path
    sheets = pd.read_excel(src, sheet_name=None)
    lookup = {k.strip().lower(): v for k, v in sheets.items()}
    owners = _clean_cols(lookup["owner portfolio"])
    esc = _clean_cols(lookup["escalations"])
    proj = _clean_cols(lookup["project tracker"])

    # --- type coercion & light standardisation ---
    for c in ["Last App Login", "Last Owner Contact"]:
        owners[c] = pd.to_datetime(owners[c], errors="coerce")
    for c in ["Owner NPS", "Open Tickets", "Oldest Open Ticket Days"]:
        owners[c] = pd.to_numeric(owners[c], errors="coerce").fillna(0).astype(int)
    owners["App Activated"] = owners["App Activated"].astype(str).str.strip().str.title()
    owners["Owner Segment"] = owners["Owner Segment"].astype(str).str.strip().str.title()

    for c in ["Date Raised", "Last Update"]:
        esc[c] = pd.to_datetime(esc[c], errors="coerce")
    esc["Target TAT Days"] = pd.to_numeric(esc["Target TAT Days"], errors="coerce").fillna(5).astype(int)
    # The source mixes casing ("Owner App access", "Owner complaint") -> normalise for clean grouping
    esc["Issue Category"] = esc["Issue Category"].astype(str).str.strip().str.title()
    for c in ["Priority", "Status", "Assigned Team"]:
        esc[c] = esc[c].astype(str).str.strip().str.title() if c != "Assigned Team" else esc[c].astype(str).str.strip()

    for c in ["Start Date", "Due Date"]:
        proj[c] = pd.to_datetime(proj[c], errors="coerce")
    proj["Completion %"] = pd.to_numeric(proj["Completion %"], errors="coerce").fillna(0)
    return owners, esc, proj


def snapshot_date(owners: pd.DataFrame, esc: pd.DataFrame) -> pd.Timestamp:
    """Latest activity date in the data = the as-of date of the snapshot."""
    cands = [owners["Last App Login"].max(), owners["Last Owner Contact"].max(),
             esc["Date Raised"].max(), esc["Last Update"].max()]
    return pd.Timestamp(max(c for c in cands if pd.notna(c))).normalize()


# ----------------------------------------------------------------------------
# 3. CALCULATED METRICS
# ----------------------------------------------------------------------------
def risk_category(score: float) -> str:
    if score < 9:
        return "Healthy"
    if score < 16:
        return "Warning"
    return "Critical"


def nps_group(n: int) -> str:
    return "Promoter" if n >= 9 else ("Passive" if n >= 7 else "Detractor")


def enrich_owners(df: pd.DataFrame, asof: pd.Timestamp, recent_days: int) -> pd.DataFrame:
    """Owner Risk Score, categories, NPS group, login recency."""
    d = df.copy()
    d["Risk Score"] = ((10 - d["Owner NPS"]) + d["Open Tickets"] * 2 + d["Oldest Open Ticket Days"] / 3).round(1)
    d["Risk Category"] = d["Risk Score"].apply(risk_category)
    d["NPS Group"] = d["Owner NPS"].apply(nps_group)
    d["Activated"] = d["App Activated"].eq("Yes")
    d["Days Since Login"] = (asof - d["Last App Login"]).dt.days
    d["Recent Login"] = d["Activated"] & d["Days Since Login"].le(recent_days)
    d["Days Since Contact"] = (asof - d["Last Owner Contact"]).dt.days
    return d


def enrich_escalations(esc: pd.DataFrame, owners: pd.DataFrame, asof: pd.Timestamp) -> pd.DataFrame:
    """Relationship: Owner Portfolio.Property ID <-> Escalations.Property ID, plus SLA logic."""
    e = esc.merge(owners[["Property ID", "Property Name", "Region", "KAM", "Owner Segment"]],
                  on="Property ID", how="inner")  # inner => respects sidebar filters on the portfolio
    e["Is Open"] = e["Status"].ne("Closed")
    end = np.where(e["Is Open"], asof, e["Last Update"])           # closed tickets: Last Update = closure proxy
    e["Days Open"] = (pd.to_datetime(end) - e["Date Raised"]).dt.days.clip(lower=0)
    e["SLA Status"] = np.where(e["Days Open"] > e["Target TAT Days"], "SLA Breached", "Within SLA")
    e["Days Over TAT"] = (e["Days Open"] - e["Target TAT Days"]).clip(lower=0)
    e["Aging Bucket"] = pd.cut(e["Days Open"], [-1, 3, 7, 14, 10_000],
                               labels=["0-3 Days", "4-7 Days", "8-14 Days", "15+ Days"])
    return e


def enrich_projects(p: pd.DataFrame, asof: pd.Timestamp, amber_tol: float = 15.0) -> pd.DataFrame:
    """Project health: actual completion vs time-elapsed (expected) progress."""
    d = p.copy()
    span = (d["Due Date"] - d["Start Date"]).dt.days.clip(lower=1)
    d["Expected %"] = (((asof - d["Start Date"]).dt.days / span).clip(0, 1) * 100).round(0)
    d["Gap (pts)"] = (d["Expected %"] - d["Completion %"]).round(0)
    d["Days To Due"] = (d["Due Date"] - asof).dt.days

    def health(r) -> str:
        if r["Status"] == "At Risk":                         # explicit flag from the tracker always wins
            return "Red"
        if r["Completion %"] >= 100:
            return "Green"
        if r["Days To Due"] < 0:                             # overdue and not finished
            return "Red"
        if r["Status"] == "Not Started":                     # late start = Amber, not Red, until work begins to slip
            return "Amber" if r["Start Date"] <= asof else "Green"
        if r["Completion %"] >= r["Expected %"]:
            return "Green"
        return "Amber" if r["Gap (pts)"] <= amber_tol else "Red"

    d["Health"] = d.apply(health, axis=1)
    return d


def kam_scorecard(o: pd.DataFrame, e: pd.DataFrame) -> pd.DataFrame:
    """KAM Performance Score = 40% NPS + 30% Activation + 20% Ticket/SLA health + 10% Portfolio risk health."""
    rows = []
    for kam, g in o.groupby("KAM"):
        t = e[e["KAM"] == kam]
        n_t, n_b = len(t), int((t["SLA Status"] == "SLA Breached").sum())
        sla_score = 100.0 if n_t == 0 else (1 - n_b / n_t) * 100
        avg_risk = g["Risk Score"].mean()
        risk_health = max(0.0, 100 - avg_risk / RISK_CAP * 100)
        nps_c, act_c = g["Owner NPS"].mean() * 10, g["Activated"].mean() * 100
        score = 0.40 * nps_c + 0.30 * act_c + 0.20 * sla_score + 0.10 * risk_health
        rows.append({
            "KAM": kam, "Portfolio Size": len(g), "Avg NPS": g["Owner NPS"].mean(),
            "Activation Rate": g["Activated"].mean() * 100, "Open Tickets": int(t["Is Open"].sum()),
            "Portfolio Open Tickets": int(g["Open Tickets"].sum()), "Avg Risk Score": avg_risk,
            "Critical Properties": int((g["Risk Category"] == "Critical").sum()),
            "SLA Score": sla_score, "SLA Breaches": n_b, "Risk Health": risk_health,
            "KAM Score": score,
        })
    k = pd.DataFrame(rows).sort_values("KAM Score", ascending=False).reset_index(drop=True)
    k.insert(0, "Rank", k.index + 1)
    return k


def region_adoption(o: pd.DataFrame) -> pd.DataFrame:
    r = o.groupby("Region").agg(Owners=("Property ID", "count"), Activated=("Activated", "sum"),
                                 Recent=("Recent Login", "sum"), Avg_NPS=("Owner NPS", "mean")).reset_index()
    r["Adoption %"] = r["Activated"] / r["Owners"] * 100
    return r.sort_values(["Adoption %", "Owners"], ascending=[False, False])


# ----------------------------------------------------------------------------
# 4. INSIGHTS ENGINE (rule-based narrative generation)
# ----------------------------------------------------------------------------
def build_insights(o, e, proj, kam, reg, asof) -> dict:
    risks, actions, positives = [], [], []

    # --- Highest-risk property
    top = o.sort_values("Risk Score", ascending=False).iloc[0]
    risks.append(f"<b>{top['Property Name']}</b> ({top['Region']}, KAM {top['KAM']}) is the highest-risk account: "
                 f"risk score <b>{top['Risk Score']:.1f}</b> driven by NPS {top['Owner NPS']}, "
                 f"{top['Open Tickets']} open tickets and a {top['Oldest Open Ticket Days']}-day-old issue.")
    crit = o[o["Risk Category"] == "Critical"]
    if len(crit):
        risks.append(f"<b>{len(crit)} propert{'y is' if len(crit) == 1 else 'ies are'} Critical</b> "
                     f"({', '.join(crit.sort_values('Risk Score', ascending=False)['Property Name'])}) "
                     f"- {int((crit['Owner Segment'] == 'Premium').sum())} of them Premium.")

    # --- Lowest adoption region (handles ties)
    low = reg["Adoption %"].min()
    low_regs = reg[reg["Adoption %"] == low]
    names = " and ".join(low_regs["Region"])
    risks.append(f"Lowest app adoption: <b>{names}</b> at <b>{low:.0f}%</b> "
                 f"({int(low_regs['Activated'].sum())} of {int(low_regs['Owners'].sum())} owners activated).")

    # --- Weakest KAM
    if len(kam) > 1:
        w = kam.iloc[-1]
        risks.append(f"<b>{w['KAM']}</b> has the weakest portfolio: score <b>{w['KAM Score']:.0f}</b>, "
                     f"avg NPS {w['Avg NPS']:.1f}, activation {w['Activation Rate']:.0f}%, "
                     f"avg risk {w['Avg Risk Score']:.1f}.")

    # --- Overdue high-priority tickets
    hp = e[(e["Is Open"]) & (e["Priority"] == "High") & (e["SLA Status"] == "SLA Breached")]
    if len(hp):
        worst = hp.sort_values("Days Over TAT", ascending=False).iloc[0]
        risks.append(f"<b>{len(hp)} high-priority ticket{'s' if len(hp) > 1 else ''} past TAT</b>; worst is "
                     f"{worst['Ticket ID']} ({worst['Property Name']}, {worst['Issue Category']}) "
                     f"at {int(worst['Days Open'])}d vs {int(worst['Target TAT Days'])}d target.")

    # --- Projects at risk
    ar = proj[proj["Health"] == "Red"]
    if len(ar):
        risks.append(f"<b>{len(ar)} initiative{'s' if len(ar) > 1 else ''} at risk</b>: "
                     f"{', '.join(ar['Initiative'])}.")

    # --- Priority actions
    npa = o[(~o["Activated"]) & (o["Owner Segment"] == "Premium")]
    if len(npa):
        actions.append(f"Run assisted onboarding for <b>{len(npa)} non-activated Premium owners</b> "
                       f"(avg NPS {npa['Owner NPS'].mean():.1f}); start with {', '.join(npa.sort_values('Risk Score', ascending=False)['Property Name'].head(3))}.")
    if len(crit):
        actions.append(f"Leadership call with <b>{crit.sort_values('Risk Score', ascending=False).iloc[0]['Property Name']}</b> "
                       f"owner within 48h and assign a single ticket owner.")
    if len(hp):
        teams = hp["Assigned Team"].value_counts()
        actions.append(f"Clear the overdue high-priority queue; <b>{teams.index[0]}</b> holds the most "
                       f"({int(teams.iloc[0])}). Agree a daily stand-up until closed.")
    stale = o[o["Activated"] & ~o["Recent Login"]]
    if len(stale):
        actions.append(f"Re-engage <b>{len(stale)} activated-but-dormant owner{'s' if len(stale) > 1 else ''}</b> "
                       f"({', '.join(stale['Property Name'])}) - no login in 30+ days.")
    for _, r in ar.iterrows():
        actions.append(f"<b>{r['Initiative']}</b>: {r['Next Action'].rstrip('.')}.")

    # --- Positive highlights
    prom = int((o["NPS Group"] == "Promoter").sum())
    positives.append(f"<b>{prom} Promoter owners</b> ({prom / len(o) * 100:.0f}% of portfolio) - strong advocacy base to leverage for referrals.")
    best = reg.iloc[0]
    positives.append(f"<b>{best['Region']}</b> leads adoption at <b>{best['Adoption %']:.0f}%</b> "
                     f"({int(best['Activated'])}/{int(best['Owners'])}) with avg NPS {best['Avg_NPS']:.1f} - a playbook for other regions.")
    if len(kam):
        b = kam.iloc[0]
        positives.append(f"<b>{b['KAM']}</b> tops the KAM ranking with a score of <b>{b['KAM Score']:.0f}</b>.")
    zero = int((o["Open Tickets"] == 0).sum())
    positives.append(f"<b>{zero} properties</b> have zero open tickets.")
    prog = proj.sort_values("Completion %", ascending=False).iloc[0]
    positives.append(f"<b>{prog['Initiative']}</b> is furthest along at {prog['Completion %']:.0f}% complete.")
    return {"risks": risks, "actions": actions, "positives": positives}


def ins_card(kind: str, title: str, items: list[str]) -> str:
    lis = "".join(f"<li>{i}</li>" for i in items) or "<li>Nothing to flag for the current filters.</li>"
    return f'<div class="ins {kind}"><h4>{title}</h4><ul>{lis}</ul></div>'


# ----------------------------------------------------------------------------
# 5. SIDEBAR: DATA SOURCE, FILTERS, ASSUMPTIONS
# ----------------------------------------------------------------------------
with st.sidebar:
    st.markdown("### 🏡 StayVista")
    st.caption("Owner Success Command Center")
    up = st.file_uploader("Replace data workbook (.xlsx)", type=["xlsx"], help="Must contain the 3 standard sheets.")
    try:
        raw_o, raw_e, raw_p = load_workbook(up.getvalue() if up else None, str(DEFAULT_FILE))
    except Exception as exc:  # noqa: BLE001
        st.error(f"Could not read workbook: {exc}")
        st.stop()

    snap = snapshot_date(raw_o, raw_e)
    st.markdown("---")
    st.markdown("**Reporting date**")
    mode = st.radio("As-of date", ["Data snapshot", "Today (system)", "Custom"], label_visibility="collapsed",
                    help="SLA ageing, login recency and project expected-progress are evaluated as of this date.")
    if mode == "Data snapshot":
        ASOF = snap
    elif mode == "Today (system)":
        ASOF = pd.Timestamp(date.today())
    else:
        ASOF = pd.Timestamp(st.date_input("Custom date", value=snap.date()))
    st.caption(f"Evaluating as of **{fmt_date(ASOF)}**")

    st.markdown("---")
    st.markdown("**Filters**")
    f_region = st.multiselect("Region", sorted(raw_o["Region"].unique()), default=sorted(raw_o["Region"].unique()))
    f_kam = st.multiselect("KAM", sorted(raw_o["KAM"].unique()), default=sorted(raw_o["KAM"].unique()))
    f_seg = st.multiselect("Owner segment", sorted(raw_o["Owner Segment"].unique()),
                           default=sorted(raw_o["Owner Segment"].unique()))
    f_risk = st.multiselect("Risk category", ["Healthy", "Warning", "Critical"],
                            default=["Healthy", "Warning", "Critical"])

    with st.expander("Targets & thresholds"):
        T_NPS = st.slider("NPS target", 5.0, 10.0, 8.0, 0.5)
        T_ADOPT = st.slider("App adoption target (%)", 30, 100, 70, 5)
        RECENT_DAYS = st.slider("'Recent login' window (days)", 7, 90, RECENT_LOGIN_DAYS_DEFAULT, 1)

    st.markdown("---")
    st.caption("Project tracker is portfolio-wide and is not affected by the property filters.")

# Enrich with calculated metrics, then apply filters
OWN_ALL = enrich_owners(raw_o, ASOF, RECENT_DAYS)
OWN = OWN_ALL[OWN_ALL["Region"].isin(f_region) & OWN_ALL["KAM"].isin(f_kam)
              & OWN_ALL["Owner Segment"].isin(f_seg) & OWN_ALL["Risk Category"].isin(f_risk)].copy()
if OWN.empty:
    st.warning("No properties match the current filters. Please widen your selection.")
    st.stop()
ESC = enrich_escalations(raw_e, OWN, ASOF)
PROJ = enrich_projects(raw_p, ASOF)
KAM = kam_scorecard(OWN, ESC)
REG = region_adoption(OWN)
INS = build_insights(OWN, ESC, PROJ, KAM, REG, ASOF)

# ----------------------------------------------------------------------------
# 6. HEADER
# ----------------------------------------------------------------------------
st.markdown(
    f"""<div class="sv-header"><div><div class="sv-title">Owner Success Command Center</div>
    <div class="sv-sub">Key Account Management · Owner health, adoption, escalations and strategic execution</div></div>
    <div class="sv-pill">As of <b>{fmt_date(ASOF)}</b> &nbsp;·&nbsp; {len(OWN)} of {len(OWN_ALL)} properties in view</div></div>""",
    unsafe_allow_html=True)

tabs = st.tabs(["Executive Summary", "Owner Portfolio Health", "App Adoption", "Escalation Management",
                "KAM Performance", "Project Tracker"])

# ============================================================================
# TAB 1: EXECUTIVE SUMMARY
# ============================================================================
with tabs[0]:
    n_prop = len(OWN)
    n_act = int(OWN["Activated"].sum())
    adoption = n_act / n_prop * 100
    avg_nps = OWN["Owner NPS"].mean()
    open_df = ESC[ESC["Is Open"]]
    n_open = len(open_df)
    n_breach = int((open_df["SLA Status"] == "SLA Breached").sum())
    n_risk_proj = int((PROJ["Health"] == "Red").sum())
    n_prom = int((OWN["NPS Group"] == "Promoter").sum())
    n_det = int((OWN["NPS Group"] == "Detractor").sum())

    # Real trend: tickets raised in last 7 days vs previous 7 days (as-of anchored)
    wk_now = int(ESC["Date Raised"].between(ASOF - pd.Timedelta(days=6), ASOF).sum())
    wk_prev = int(ESC["Date Raised"].between(ASOF - pd.Timedelta(days=13), ASOF - pd.Timedelta(days=7)).sum())
    wk_delta = wk_now - wk_prev

    d_ad = adoption - T_ADOPT
    d_nps = avg_nps - T_NPS
    cards = [
        kpi_card("Total Properties", f"{n_prop}",
                 f"{int((OWN['Owner Segment'] == 'Premium').sum())} Premium · {int((OWN['Owner Segment'] == 'Standard').sum())} Standard",
                 f"{int((OWN['Risk Category'] == 'Critical').sum())} critical", "bad" if (OWN['Risk Category'] == 'Critical').any() else "good"),
        kpi_card("Activated Owners", f"{n_act}", f"of {n_prop} owners on the Owner App",
                 f"{int(OWN['Recent Login'].sum())} active in {RECENT_DAYS}d", "neutral"),
        kpi_card("App Adoption", f"{adoption:.0f}%", f"Target {T_ADOPT}%",
                 f"{'▲' if d_ad >= 0 else '▼'} {abs(d_ad):.0f} pts vs target", "good" if d_ad >= 0 else "bad"),
        kpi_card("Avg Owner NPS", f"{avg_nps:.1f}", f"{n_prom} promoters · {n_det} detractors",
                 f"{'▲' if d_nps >= 0 else '▼'} {abs(d_nps):.1f} vs target {T_NPS:.1f}", "good" if d_nps >= 0 else "bad"),
        kpi_card("Open Tickets", f"{n_open}", f"Portfolio counter: {int(OWN['Open Tickets'].sum())} (see data checks)",
                 f"{'▲' if wk_delta > 0 else ('▼' if wk_delta < 0 else '●')} {wk_now} new this wk vs {wk_prev}",
                 "bad" if wk_delta > 0 else ("good" if wk_delta < 0 else "neutral")),
        kpi_card("SLA Breaches", f"{n_breach}", f"{(n_breach / n_open * 100 if n_open else 0):.0f}% of open tickets",
                 "Needs action" if n_breach else "On track", "bad" if n_breach else "good"),
        kpi_card("Projects At Risk", f"{n_risk_proj}", f"of {len(PROJ)} initiatives",
                 "Red health" if n_risk_proj else "All on track", "bad" if n_risk_proj else "good"),
    ]
    for col, html in zip(st.columns(7), cards):
        col.markdown(html, unsafe_allow_html=True)

    st.markdown("<div style='height:18px'></div>", unsafe_allow_html=True)
    st.markdown("##### AI insights engine")
    c1, c2, c3 = st.columns(3)
    c1.markdown(ins_card("risk", "Key risks", INS["risks"]), unsafe_allow_html=True)
    c2.markdown(ins_card("act", "Priority actions", INS["actions"]), unsafe_allow_html=True)
    c3.markdown(ins_card("pos", "Positive highlights", INS["positives"]), unsafe_allow_html=True)

    st.markdown("<div style='height:18px'></div>", unsafe_allow_html=True)
    a, b = st.columns([1.1, 1])
    with a:
        with panel("Ticket intake, last 14 days", "Tickets raised per day (escalation log)"):
            days = pd.date_range(ASOF - pd.Timedelta(days=13), ASOF)
            daily = ESC.groupby("Date Raised").size().reindex(days, fill_value=0)
            fig = go.Figure(go.Bar(x=days, y=daily.values, marker_color=NAVY, marker_cornerradius=4,
                                   hovertemplate="%{x|%d %b}: %{y} tickets<extra></extra>"))
            fig.update_xaxes(tickformat="%d %b")
            fig.update_yaxes(dtick=1)
            show_chart(style_fig(fig, 270, legend=False), key="exec_intake")
    with b:
        with panel("Risk mix by KAM", "Properties by risk category"):
            mix = OWN.groupby(["KAM", "Risk Category"]).size().reset_index(name="n")
            fig = go.Figure()
            for cat in ["Healthy", "Warning", "Critical"]:
                m = mix[mix["Risk Category"] == cat]
                fig.add_bar(x=m["KAM"], y=m["n"], name=cat, marker_color=RISK_COLORS[cat], marker_cornerradius=3)
            fig.update_layout(barmode="stack")
            fig.update_yaxes(dtick=1)
            show_chart(style_fig(fig, 270), key="exec_mix")

    with st.expander("Data quality checks & methodology"):
        recon = OWN[["Property Name", "Open Tickets"]].merge(
            ESC[ESC["Is Open"]].groupby("Property Name").size().rename("Open in escalation log").reset_index(),
            on="Property Name", how="left").fillna(0)
        recon["Open in escalation log"] = recon["Open in escalation log"].astype(int)
        recon["Difference"] = recon["Open Tickets"] - recon["Open in escalation log"]
        mism = recon[recon["Difference"] != 0]
        st.markdown(
            f"**Ticket reconciliation:** the Owner Portfolio *Open Tickets* counter totals **{int(OWN['Open Tickets'].sum())}** "
            f"but the Escalations log has **{n_open}** open tickets. **{len(mism)} of {len(recon)}** properties don't reconcile - "
            "the portfolio counter likely includes tickets outside this escalation log. Risk scores use the portfolio counter "
            "(per the brief); SLA metrics use the ticket-level log. Recommend confirming the system of record.")
        show_df(mism.sort_values("Difference", ascending=False), height=220)
        st.markdown(f"""
**Methodology**
- **Risk score** = (10 − NPS) + 2 × open tickets + oldest ticket days ÷ 3 → Healthy < 9, Warning 9–<16, Critical ≥ 16.
- **KAM score** = 40% avg NPS (×10) + 30% activation rate + 20% SLA compliance + 10% portfolio risk health (100 − avg risk ÷ {RISK_CAP:.0f} × 100).
- **SLA breach** = days open > target TAT. Closed tickets use *Last Update* as the closure date (no close date in source).
- **Project health** = actual completion vs. time-elapsed progress; tracker status "At Risk" is always Red; Amber = ≤ 15 pts behind; "Not Started" after its start date = Amber.
- **Trend chips** compare against targets (sidebar) or the prior 7-day ticket intake; the workbook has no historical snapshots, so no fabricated time-series is shown.
""")

# ============================================================================
# TAB 2: OWNER PORTFOLIO HEALTH
# ============================================================================
with tabs[1]:
    c1, c2 = st.columns([1, 1.5])
    with c1:
        with panel("NPS distribution", "Promoter 9–10 · Passive 7–8 · Detractor 0–6"):
            g = OWN["NPS Group"].value_counts().reindex(["Promoter", "Passive", "Detractor"]).fillna(0)
            fig = go.Figure(go.Pie(labels=g.index, values=g.values, hole=0.66, sort=False,
                                   marker=dict(colors=[NPS_COLORS[k] for k in g.index], line=dict(color="white", width=3)),
                                   textinfo="value+percent", hovertemplate="%{label}: %{value} properties<extra></extra>"))
            fig.add_annotation(text=f"<b>{OWN['Owner NPS'].mean():.1f}</b><br><span style='font-size:11px;color:#64748B'>Avg NPS</span>",
                               showarrow=False, font=dict(size=26, color=NAVY))
            show_chart(style_fig(fig, 340), key="nps_donut")
    with c2:
        with panel("Risk heatmap", "NPS vs open tickets · bubble size = oldest open ticket (days) · colour = risk category"):
            rng = np.random.default_rng(11)                    # tiny jitter so overlapping properties stay visible
            jx = rng.normal(0, 0.09, len(OWN))
            jy = rng.normal(0, 0.07, len(OWN))
            fig = go.Figure()
            for cat in ["Healthy", "Warning", "Critical"]:
                m = OWN["Risk Category"].eq(cat).to_numpy()
                if not m.any():
                    continue
                sub = OWN[m]
                fig.add_trace(go.Scatter(
                    x=sub["Owner NPS"].to_numpy() + jx[m], y=sub["Open Tickets"].to_numpy() + jy[m],
                    mode="markers", name=cat,
                    marker=dict(size=sub["Oldest Open Ticket Days"] + 6, sizemode="area",
                                sizeref=2 * (OWN["Oldest Open Ticket Days"].max() + 6) / (46 ** 2), sizemin=7,
                                color=RISK_COLORS[cat], opacity=0.78, line=dict(color="white", width=1.5)),
                    customdata=np.stack([sub["Property Name"], sub["Owner NPS"], sub["Open Tickets"],
                                         sub["Oldest Open Ticket Days"], sub["Risk Score"]], axis=-1),
                    hovertemplate="<b>%{customdata[0]}</b><br>NPS %{customdata[1]} · %{customdata[2]} open tickets"
                                  "<br>Oldest ticket %{customdata[3]}d · Risk %{customdata[4]}<extra></extra>"))
            fig.add_vrect(x0=-0.5, x1=6.5, fillcolor=RED, opacity=0.04, line_width=0)
            fig.update_xaxes(title="Owner NPS", range=[-0.5, 10.7], dtick=1, showgrid=True, gridcolor="#EEF2F7")
            fig.update_yaxes(title="Open tickets", dtick=1, range=[-0.7, OWN["Open Tickets"].max() + 1])
            show_chart(style_fig(fig, 340), key="risk_heat")

    c3, c4 = st.columns([1.1, 1])
    with c3:
        with panel("Property leaderboard · top high-risk", "Highest risk scores in current view"):
            t = OWN.sort_values("Risk Score", ascending=False).head(8).iloc[::-1]
            fig = go.Figure(go.Bar(
                y=t["Property Name"], x=t["Risk Score"], orientation="h", marker_color=[RISK_COLORS[c] for c in t["Risk Category"]],
                marker_cornerradius=4, text=t["Risk Score"].map("{:.1f}".format), textposition="outside",
                customdata=np.stack([t["KAM"], t["Region"], t["Owner NPS"], t["Open Tickets"]], axis=-1),
                hovertemplate="<b>%{y}</b><br>KAM %{customdata[0]} · %{customdata[1]}<br>NPS %{customdata[2]} · "
                              "%{customdata[3]} tickets<extra></extra>"))
            fig.add_vline(x=16, line_dash="dot", line_color=RED, annotation_text="Critical ≥16", annotation_font_size=10)
            fig.add_vline(x=9, line_dash="dot", line_color=AMBER, annotation_text="Warning ≥9", annotation_font_size=10,
                          annotation_position="bottom")
            fig.update_xaxes(range=[0, max(26, t["Risk Score"].max() + 4)], showgrid=True, gridcolor="#EEF2F7")
            show_chart(style_fig(fig, 340, legend=False), key="risk_lb")
    with c4:
        with panel("Risk category summary", "Count and avg score per category"):
            s = OWN.groupby("Risk Category").agg(Properties=("Property ID", "count"), Avg_Risk=("Risk Score", "mean"),
                                                  Avg_NPS=("Owner NPS", "mean"), Tickets=("Open Tickets", "sum")
                                                  ).reindex(["Critical", "Warning", "Healthy"]).dropna().reset_index()
            for _, r in s.iterrows():
                col = RISK_COLORS[r["Risk Category"]]
                st.markdown(
                    f"""<div style="display:flex;align-items:center;justify-content:space-between;padding:12px 14px;margin-bottom:10px;
                    border-radius:12px;background:#F8FAFC;border-left:5px solid {col}">
                    <div><div style="font-weight:700;color:{NAVY}">{r['Risk Category']}</div>
                    <div style="font-size:12px;color:{SLATE}">Avg risk {r['Avg_Risk']:.1f} · Avg NPS {r['Avg_NPS']:.1f} · {int(r['Tickets'])} open tickets</div></div>
                    <div style="font-size:26px;font-weight:800;color:{NAVY}">{int(r['Properties'])}</div></div>""",
                    unsafe_allow_html=True)

    with panel("Owner health table", "Search by property, region, KAM or status; click column headers to sort"):
        q = st.text_input("Search", placeholder="e.g. Orchid, Goa, Meera, Critical…", label_visibility="collapsed")
        tbl = OWN[["Property ID", "Property Name", "Region", "KAM", "Owner Segment", "Owner NPS", "NPS Group", "App Activated",
                   "Open Tickets", "Oldest Open Ticket Days", "Days Since Contact", "Risk Score", "Risk Category"]
                  ].sort_values("Risk Score", ascending=False)
        if q:
            mask = tbl.astype(str).apply(lambda c: c.str.contains(q, case=False, regex=False)).any(axis=1)
            tbl = tbl[mask]

        def _risk_style(v):
            c = RISK_COLORS.get(v)
            return f"background-color:{c}22;color:{c};font-weight:700" if c else ""

        def _nps_style(v):
            c = NPS_COLORS.get(v)
            return f"color:{c};font-weight:600" if c else ""

        sty = tbl.style
        sty = (sty.map if hasattr(sty, "map") else sty.applymap)(_risk_style, subset=["Risk Category"])
        sty = (sty.map if hasattr(sty, "map") else sty.applymap)(_nps_style, subset=["NPS Group"])
        show_df(sty, height=min(520, 38 * (len(tbl) + 1) + 3), column_config={
            "Risk Score": st.column_config.ProgressColumn("Risk Score", min_value=0, max_value=30, format="%.1f"),
            "Oldest Open Ticket Days": st.column_config.NumberColumn("Oldest Ticket (d)"),
            "Days Since Contact": st.column_config.NumberColumn("Days Since Contact"),
        })
        st.caption(f"{len(tbl)} properties shown")

# ============================================================================
# TAB 3: APP ADOPTION
# ============================================================================
with tabs[2]:
    n_recent = int(OWN["Recent Login"].sum())
    c1, c2 = st.columns([1, 1.2])
    with c1:
        with panel("Adoption funnel", f"Owners → Activated → Logged in within {RECENT_DAYS} days"):
            fig = go.Figure(go.Funnel(
                y=["Total owners", "App activated", f"Recent login ({RECENT_DAYS}d)"], x=[n_prop, n_act, n_recent],
                textinfo="value+percent initial", marker=dict(color=[NAVY, BLUE, TEAL]),
                connector=dict(line=dict(color=BORDER))))
            show_chart(style_fig(fig, 330, legend=False), key="funnel")
            st.caption(f"Activation → recent login conversion: **{(n_recent / n_act * 100 if n_act else 0):.0f}%**. "
                       f"{n_act - n_recent} activated owner(s) are dormant.")
    with c2:
        with panel("Region analysis", "App adoption % by region (labels show activated / owners)"):
            r = REG.sort_values("Adoption %")
            fig = go.Figure(go.Bar(
                y=r["Region"], x=r["Adoption %"], orientation="h", marker_cornerradius=4,
                marker_color=[GREEN if v >= T_ADOPT else (AMBER if v >= T_ADOPT / 2 else RED) for v in r["Adoption %"]],
                text=[f"{v:.0f}%  ({int(a)}/{int(n)})" for v, a, n in zip(r["Adoption %"], r["Activated"], r["Owners"])],
                textposition="outside", hovertemplate="%{y}: %{x:.0f}%<extra></extra>"))
            fig.add_vline(x=T_ADOPT, line_dash="dot", line_color=NAVY, annotation_text=f"Target {T_ADOPT}%", annotation_font_size=10)
            fig.update_xaxes(range=[0, 125], showgrid=True, gridcolor="#EEF2F7", ticksuffix="%")
            show_chart(style_fig(fig, 330, legend=False), key="region_adopt")

    c3, c4 = st.columns([1, 1.2])
    with c3:
        with panel("KAM adoption performance", "Ranked by activation rate"):
            ka = OWN.groupby("KAM").agg(Owners=("Property ID", "count"), Activated=("Activated", "sum"),
                                         Recent=("Recent Login", "sum")).reset_index()
            ka["Rate"] = ka["Activated"] / ka["Owners"] * 100
            ka = ka.sort_values("Rate", ascending=False).reset_index(drop=True)
            fig = go.Figure()
            fig.add_bar(x=ka["KAM"], y=ka["Rate"], name="Activation %", marker_color=NAVY, marker_cornerradius=4,
                        text=[f"{v:.0f}%" for v in ka["Rate"]], textposition="outside")
            fig.add_bar(x=ka["KAM"], y=ka["Recent"] / ka["Owners"] * 100, name=f"Recent login %", marker_color=TEAL,
                        marker_cornerradius=4, text=[f"{v:.0f}%" for v in ka["Recent"] / ka["Owners"] * 100], textposition="outside")
            fig.update_layout(barmode="group")
            fig.update_yaxes(range=[0, 115], ticksuffix="%")
            show_chart(style_fig(fig, 300), key="kam_adopt")
    with c4:
        with panel("KAM adoption ranking", "Who is converting owners to the app"):
            ka2 = ka.copy()
            ka2.insert(0, "Rank", range(1, len(ka2) + 1))
            ka2["Non-activated"] = ka2["Owners"] - ka2["Activated"]
            ka2 = ka2.rename(columns={"Rate": "Activation %"})
            show_df(ka2[["Rank", "KAM", "Owners", "Activated", "Non-activated", "Recent", "Activation %"]], column_config={
                "Activation %": st.column_config.ProgressColumn("Activation %", min_value=0, max_value=100, format="%.0f%%"),
                "Recent": st.column_config.NumberColumn("Recent login")}, height=150)
            st.caption("Ranks reflect the filtered portfolio; small portfolios make rates volatile.")

    with panel("Attention list · non-adopted Premium owners",
               "Premium owners without the app, ranked by risk. These are the highest-value intervention targets."):
        att = OWN[(~OWN["Activated"]) & (OWN["Owner Segment"] == "Premium")].sort_values("Risk Score", ascending=False).copy()

        def _action(r):
            if r["Risk Category"] == "Critical":
                return "Escalate: leadership call + resolve oldest ticket, then assisted app onboarding"
            if r["Owner NPS"] <= 5:
                return "KAM-led app walkthrough; pair with ticket closure update"
            return "Schedule onboarding session and send activation nudge"

        if att.empty:
            st.success("All Premium owners in this view have activated the app.")
        else:
            att["Priority"] = np.where(att["Risk Category"].eq("Critical"), "Intervene now",
                                       np.where(att["Owner NPS"] <= 5, "This week", "Planned"))
            att["Suggested action"] = att.apply(_action, axis=1)
            view = att[["Property Name", "Region", "KAM", "Owner NPS", "Open Tickets", "Oldest Open Ticket Days",
                        "Days Since Contact", "Risk Score", "Risk Category", "Priority", "Suggested action"]]

            def _prio(v):
                return {"Intervene now": f"background-color:{RED}22;color:{RED};font-weight:700",
                        "This week": f"background-color:{AMBER}22;color:#B45309;font-weight:700",
                        "Planned": f"background-color:{GREEN}22;color:#15803D;font-weight:700"}.get(v, "")

            def _rc(v):
                c = RISK_COLORS.get(v)
                return f"color:{c};font-weight:700" if c else ""

            sty = view.style
            m = sty.map if hasattr(sty, "map") else sty.applymap
            sty = m(_prio, subset=["Priority"])
            sty = (sty.map if hasattr(sty, "map") else sty.applymap)(_rc, subset=["Risk Category"])
            show_df(sty, height=min(420, 38 * (len(view) + 1) + 3), column_config={
                "Oldest Open Ticket Days": "Oldest Ticket (d)",
                "Risk Score": st.column_config.NumberColumn(format="%.1f"),
                "Suggested action": st.column_config.TextColumn(width="large")})
        dormant = OWN[OWN["Activated"] & ~OWN["Recent Login"]]
        if len(dormant):
            st.markdown(f"**Watch-list:** {', '.join(dormant['Property Name'])} activated the app but haven't logged in for "
                        f"over {RECENT_DAYS} days (last login: "
                        f"{', '.join(dormant['Last App Login'].dt.strftime('%d %b'))}).")

# ============================================================================
# TAB 4: ESCALATION MANAGEMENT
# ============================================================================
with tabs[3]:
    tot = len(ESC)
    k = [("Total Tickets", tot, "In escalation log", "neutral", ""),
         ("Open", int((ESC["Status"] == "Open").sum()), "Not yet picked up", "warn", ""),
         ("In Progress", int((ESC["Status"] == "In Progress").sum()), "Being worked", "neutral", ""),
         ("Closed", int((ESC["Status"] == "Closed").sum()), f"{(ESC['Status'].eq('Closed').mean() * 100 if tot else 0):.0f}% closure rate", "good", ""),
         ("High Priority", int((ESC["Priority"] == "High").sum()), f"{int(((ESC['Priority'] == 'High') & ESC['Is Open']).sum())} still open", "bad", ""),
         ("SLA Breaches", n_breach, f"{(n_breach / n_open * 100 if n_open else 0):.0f}% of open tickets", "bad" if n_breach else "good", "")]
    for col, (lbl, val, sub, kind, _) in zip(st.columns(6), k):
        col.markdown(kpi_card(lbl, str(val), sub, "", kind), unsafe_allow_html=True)
    st.markdown("<div style='height:16px'></div>", unsafe_allow_html=True)

    c1, c2, c3 = st.columns(3)
    with c1:
        with panel("Tickets by priority", "Open vs closed"):
            p = ESC.groupby(["Priority", "Is Open"]).size().unstack(fill_value=0).reindex(["High", "Medium", "Low"]).fillna(0)
            fig = go.Figure()
            fig.add_bar(x=p.index, y=p.get(True, 0), name="Open / In progress", marker_color=RED, marker_cornerradius=3)
            fig.add_bar(x=p.index, y=p.get(False, 0), name="Closed", marker_color=GREEN, marker_cornerradius=3)
            fig.update_layout(barmode="stack")
            fig.update_yaxes(dtick=1)
            show_chart(style_fig(fig, 300), key="esc_prio")
    with c2:
        with panel("Tickets by team", "Workload by assigned team (open tickets highlighted)"):
            tm = ESC.groupby(["Assigned Team", "SLA Status"]).size().unstack(fill_value=0)
            fig = go.Figure()
            fig.add_bar(y=tm.index, x=tm.get("SLA Breached", 0), name="SLA breached", orientation="h", marker_color=RED)
            fig.add_bar(y=tm.index, x=tm.get("Within SLA", 0), name="Within SLA", orientation="h", marker_color=NAVY)
            fig.update_layout(barmode="stack")
            fig.update_xaxes(dtick=1)
            show_chart(style_fig(fig, 300), key="esc_team")
    with c3:
        with panel("Ticket ageing", "Open tickets by days since raised"):
            order = ["0-3 Days", "4-7 Days", "8-14 Days", "15+ Days"]
            ag = open_df["Aging Bucket"].value_counts().reindex(order).fillna(0)
            fig = go.Figure(go.Bar(x=ag.index.astype(str), y=ag.values, marker_color=[GREEN, AMBER, "#F97316", RED],
                                   marker_cornerradius=4, text=ag.values.astype(int), textposition="outside"))
            fig.update_yaxes(dtick=1, range=[0, max(2, ag.max() + 1)])
            show_chart(style_fig(fig, 300, legend=False), key="esc_age")

    with panel("Escalation drilldown", "Filter, sort and export. Red = SLA breached · Amber = at ≥75% of TAT · Green = within SLA"):
        f1, f2, f3, f4 = st.columns(4)
        s_status = f1.multiselect("Status", ["Open", "In Progress", "Closed"], default=["Open", "In Progress", "Closed"])
        s_prio = f2.multiselect("Priority", ["High", "Medium", "Low"], default=["High", "Medium", "Low"])
        s_team = f3.multiselect("Team", sorted(ESC["Assigned Team"].unique()), default=sorted(ESC["Assigned Team"].unique()))
        s_breach = f4.selectbox("SLA", ["All", "SLA Breached", "Within SLA"])
        dd = ESC[ESC["Status"].isin(s_status) & ESC["Priority"].isin(s_prio) & ESC["Assigned Team"].isin(s_team)]
        if s_breach != "All":
            dd = dd[dd["SLA Status"] == s_breach]
        dd = dd.sort_values(["Is Open", "Days Over TAT", "Days Open"], ascending=False)
        view = dd[["Ticket ID", "Property Name", "Issue Category", "Priority", "Status", "Assigned Team", "Current Owner",
                   "Date Raised", "Days Open", "Target TAT Days", "Days Over TAT", "SLA Status"]].copy()
        view["Date Raised"] = view["Date Raised"].dt.strftime("%d %b %Y")
        view = view.rename(columns={"Property Name": "Property", "Current Owner": "Owner", "Target TAT Days": "Target TAT"})

        def _row_sla(row):
            """Conditional formatting: red breach / amber nearing TAT / green within."""
            if row["SLA Status"] == "SLA Breached":
                c = RED
            elif row["Days Open"] >= 0.75 * row["Target TAT"]:
                c = AMBER
            else:
                c = GREEN
            return [""] * (len(row) - 2) + [f"background-color:{c}22;color:{'#B45309' if c == AMBER else c};font-weight:700"] * 2

        def _prio_c(v):
            return {"High": f"color:{RED};font-weight:700", "Medium": "color:#B45309;font-weight:600",
                    "Low": f"color:{GREEN};font-weight:600"}.get(v, "")

        sty = view.style.apply(_row_sla, axis=1)
        sty = (sty.map if hasattr(sty, "map") else sty.applymap)(_prio_c, subset=["Priority"])
        show_df(sty, height=min(480, 38 * (len(view) + 1) + 3))
        st.download_button("⬇ Export drilldown (CSV)", view.to_csv(index=False).encode(), "escalations_drilldown.csv", "text/csv")
        st.caption("Closed tickets are measured to Last Update (no close date in source). Days Open = as-of date − Date Raised for open tickets.")

# ============================================================================
# TAB 5: KAM PERFORMANCE
# ============================================================================
with tabs[4]:
    kcolors = {n: c for n, c in zip(sorted(KAM["KAM"]), [NAVY, BLUE, TEAL, "#8B5CF6", "#EC4899"])}
    c1, c2 = st.columns([1, 1])
    with c1:
        with panel("KAM leaderboard", "Weighted score: 40% NPS · 30% activation · 20% SLA · 10% risk health"):
            t = KAM.sort_values("KAM Score")
            fig = go.Figure(go.Bar(y=t["KAM"], x=t["KAM Score"], orientation="h", marker_cornerradius=5,
                                   marker_color=[GREEN if r == 1 else (RED if r == len(KAM) and len(KAM) > 1 else NAVY) for r in t["Rank"]],
                                   text=t["KAM Score"].map("{:.1f}".format), textposition="outside"))
            fig.update_xaxes(range=[0, 100], showgrid=True, gridcolor="#EEF2F7")
            show_chart(style_fig(fig, 300, legend=False), key="kam_lb")
    with c2:
        with panel("Performance radar", "All axes normalised 0-100 (higher is better)"):
            axes = ["Avg NPS", "Activation", "SLA Score", "Risk Health", "Ticket Load"]
            max_open = max(1, KAM["Portfolio Open Tickets"].max() / KAM["Portfolio Size"].min())
            fig = go.Figure()
            for _, r in KAM.iterrows():
                load = 100 - (r["Portfolio Open Tickets"] / r["Portfolio Size"]) / max(max_open, 1) * 100
                vals = [r["Avg NPS"] * 10, r["Activation Rate"], r["SLA Score"], r["Risk Health"], load]
                fig.add_trace(go.Scatterpolar(r=vals + vals[:1], theta=axes + axes[:1], name=r["KAM"], fill="toself",
                                              line=dict(color=kcolors[r["KAM"]], width=2.5), opacity=0.55))
            fig.update_layout(polar=dict(radialaxis=dict(range=[0, 100], gridcolor="#E2E8F0", tickfont=dict(size=9)),
                                         angularaxis=dict(gridcolor="#E2E8F0"), bgcolor="rgba(0,0,0,0)"))
            show_chart(style_fig(fig, 300), key="kam_radar")

    st.markdown("##### Performance scorecards")
    cols = st.columns(len(KAM))
    for col, (_, r) in zip(cols, KAM.iterrows()):
        sc_col = GREEN if r["KAM Score"] >= 65 else (AMBER if r["KAM Score"] >= 50 else RED)
        col.markdown(f"""<div class="kam"><div class="kam-top"><div class="kam-name">{r['KAM']}</div>
        <div class="rank">#{int(r['Rank'])} of {len(KAM)}</div></div>
        <div class="kam-score" style="color:{sc_col}">{r['KAM Score']:.1f}<span style="font-size:14px;color:{SLATE};font-weight:600"> / 100</span></div>
        <div style="font-size:12px;color:{SLATE}">KAM performance score</div>
        <div class="kam-grid">
          <div><span>Portfolio</span><b>{int(r['Portfolio Size'])}</b></div>
          <div><span>Avg NPS</span><b>{r['Avg NPS']:.1f}</b></div>
          <div><span>Activation</span><b>{r['Activation Rate']:.0f}%</b></div>
          <div><span>Open tickets</span><b>{int(r['Open Tickets'])}</b></div>
          <div><span>Avg risk</span><b>{r['Avg Risk Score']:.1f}</b></div>
          <div><span>SLA score</span><b>{r['SLA Score']:.0f}</b></div></div></div>""", unsafe_allow_html=True)

    st.markdown("<div style='height:16px'></div>", unsafe_allow_html=True)
    with panel("Manager ranking table", "Overall ranking with coaching signal"):
        rk = KAM.copy()
        med = rk["KAM Score"].median()

        def _focus(r):
            if r["Rank"] == 1:
                return "Role model - share playbook"
            if r["Critical Properties"] > 0 and r["Activation Rate"] < 50:
                return "Coaching: critical accounts + app adoption"
            if r["Critical Properties"] > 0:
                return "Coaching: critical account recovery"
            return "Maintain momentum" if r["KAM Score"] >= med else "Monitor closely"

        rk["Focus area"] = rk.apply(_focus, axis=1)
        out = rk[["Rank", "KAM", "KAM Score", "Portfolio Size", "Avg NPS", "Activation Rate", "Open Tickets",
                  "Avg Risk Score", "Critical Properties", "SLA Score", "Focus area"]]
        show_df(out, height=38 * (len(out) + 1) + 3, column_config={
            "KAM Score": st.column_config.ProgressColumn("KAM Score", min_value=0, max_value=100, format="%.1f"),
            "Avg NPS": st.column_config.NumberColumn(format="%.1f"),
            "Activation Rate": st.column_config.NumberColumn("Activation", format="%.0f%%"),
            "Avg Risk Score": st.column_config.NumberColumn("Avg Risk", format="%.1f"),
            "SLA Score": st.column_config.NumberColumn(format="%.0f"),
            "Critical Properties": st.column_config.NumberColumn("Critical props")})
        st.caption(f"Open tickets = escalation log. Risk health component = 100 − avg risk ÷ {RISK_CAP:.0f} × 100 (floored at 0). "
                   "With 3 KAMs and 15 properties, treat rankings as directional.")

# ============================================================================
# TAB 6: PROJECT TRACKER
# ============================================================================
with tabs[5]:
    c1, c2 = st.columns([1, 1.4])
    with c1:
        with panel("Initiative status breakdown", "Status as recorded in the tracker"):
            sc = PROJ["Status"].value_counts()
            cmap = {"In Progress": BLUE, "At Risk": RED, "Not Started": "#94A3B8", "Completed": GREEN, "On Hold": AMBER}
            fig = go.Figure(go.Pie(labels=sc.index, values=sc.values, hole=0.65, sort=False,
                                   marker=dict(colors=[cmap.get(s, NAVY) for s in sc.index], line=dict(color="white", width=3)),
                                   textinfo="value"))
            fig.add_annotation(text=f"<b>{len(PROJ)}</b><br><span style='font-size:11px;color:#64748B'>Initiatives</span>",
                               showarrow=False, font=dict(size=26, color=NAVY))
            show_chart(style_fig(fig, 300), key="proj_donut")
    with c2:
        with panel("Gantt timeline", "Light bar = planned window · dark bar = completed share · dashed line = as-of date"):
            g = PROJ.sort_values("Start Date", ascending=False)
            dur = (g["Due Date"] - g["Start Date"]).dt.total_seconds() * 1000
            fig = go.Figure()
            fig.add_bar(y=g["Initiative"], x=dur, base=g["Start Date"], orientation="h", name="Planned",
                        marker_color=[HEALTH_COLORS[h] for h in g["Health"]], opacity=0.28,
                        hovertemplate="<b>%{y}</b><br>Planned window<extra></extra>")
            fig.add_bar(y=g["Initiative"], x=dur * g["Completion %"] / 100, base=g["Start Date"], orientation="h",
                        name="Completed", marker_color=[HEALTH_COLORS[h] for h in g["Health"]],
                        text=[f"{c:.0f}%" for c in g["Completion %"]], textposition="inside", insidetextanchor="start",
                        textfont=dict(color="white", size=11), hovertemplate="<b>%{y}</b><br>%{text} complete<extra></extra>")
            fig.update_layout(barmode="overlay", bargap=0.45)
            fig.add_shape(type="line", x0=ASOF, x1=ASOF, y0=0, y1=1, yref="paper", line=dict(color=NAVY, width=1.5, dash="dash"))
            fig.add_annotation(x=ASOF, y=1.06, yref="paper", text=f"As of {ASOF:%d %b}", showarrow=False, font=dict(size=10, color=NAVY))
            fig.update_xaxes(type="date", tickformat="%d %b", showgrid=True, gridcolor="#EEF2F7")
            show_chart(style_fig(fig, 300, legend=False), key="proj_gantt")

    st.markdown("##### Completion progress board")
    pc = st.columns(2)
    for i, (_, r) in enumerate(PROJ.sort_values(["Health", "Due Date"], key=lambda s: s.map({"Red": 0, "Amber": 1, "Green": 2}) if s.name == "Health" else s).iterrows()):
        col = HEALTH_COLORS[r["Health"]]
        due_txt = (f"{abs(int(r['Days To Due']))}d overdue" if r["Days To Due"] < 0 else f"{int(r['Days To Due'])}d left")
        pc[i % 2].markdown(f"""<div class="proj">
        <div class="proj-top"><div><div class="proj-name">{r['Initiative']}</div>
        <div class="proj-meta">{r['Objective']} · Owner: {r['Owner']}</div></div>
        <span class="badge {r['Health']}">{r['Health'].upper()} · {r['Status']}</span></div>
        <div class="bar-bg"><div class="bar-fill" style="width:{min(r['Completion %'], 100):.0f}%;background:{col}"></div>
        <div class="bar-mark" style="left:{min(r['Expected %'], 100):.0f}%" title="Expected progress"></div></div>
        <div class="proj-foot"><span><b>{r['Completion %']:.0f}%</b> complete · expected {r['Expected %']:.0f}%</span>
        <span>Due {fmt_date(r['Due Date'])} · {due_txt}</span></div>
        <div class="proj-next"><b>Risk:</b> {r['Dependency Risk']}<br><b>Next:</b> {r['Next Action']}</div></div>""",
                              unsafe_allow_html=True)
    st.caption("Black marker on each bar = expected progress based on time elapsed. Health: Green = on/above plan · "
               "Amber = ≤15 pts behind or late start · Red = tracker flag 'At Risk', overdue, or >15 pts behind.")

    with panel("Initiative register", "Full detail"):
        reg = PROJ[["Initiative ID", "Initiative", "Owner", "Start Date", "Due Date", "Status", "Completion %", "Expected %",
                    "Health", "Dependency Risk", "Next Action"]].copy()
        for c in ["Start Date", "Due Date"]:
            reg[c] = reg[c].dt.strftime("%d %b %Y")

        def _h(v):
            c = HEALTH_COLORS.get(v)
            return f"background-color:{c}22;color:{c};font-weight:700" if c else ""

        sty = reg.style
        sty = (sty.map if hasattr(sty, "map") else sty.applymap)(_h, subset=["Health"])
        show_df(sty, column_config={"Completion %": st.column_config.ProgressColumn("Completion %", min_value=0, max_value=100, format="%.0f%%"),
                                    "Expected %": st.column_config.NumberColumn(format="%.0f%%")})

st.markdown(f"<div style='text-align:center;color:{SLATE};font-size:11.5px;margin-top:28px'>StayVista Owner Success · "
            f"Data snapshot {fmt_date(snap)} · Built with Streamlit & Plotly</div>", unsafe_allow_html=True)
