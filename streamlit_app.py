"""
Performance Marketing — Uninstall Control & Actions Dashboard
Streamlit app. No charts. Tables and KPIs only.

Run locally:
    pip install -r requirements.txt
    streamlit run streamlit_app.py

Deploy free on Streamlit Community Cloud:
    1. Push this folder to a GitHub repo
    2. Go to share.streamlit.io → New app → point to streamlit_app.py
    3. Click Deploy. You get a permanent public URL.
"""
import streamlit as st
import pandas as pd
import numpy as np
from datetime import date, timedelta
from io import BytesIO
from pathlib import Path

# ─────────────────────────────────────────────────────────────
# Config
# ─────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Uninstall Control & Actions",
    page_icon="◐",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Editorial light theme with serif headings
st.markdown(
    """
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&family=Instrument+Serif:ital@0;1&family=JetBrains+Mono:wght@400;500&display=swap" rel="stylesheet">
<style>
:root {
  --ink: #1a1a18;
  --muted: #6f6e68;
  --muted-2: #9c9b94;
  --bg-warm: #f5f3eb;
  --accent: #5b3aae;
  --pos: #0a7c4a;
  --neg: #c43b1a;
  --warn: #b8842b;
  --line: #ececea;
}
html, body, [class*="css"] { font-family: 'DM Sans', sans-serif !important; }
h1, h2, h3 { font-family: 'Instrument Serif', serif !important; font-style: italic; letter-spacing: -0.015em; font-weight: 400 !important; color: var(--ink) !important; }
h1 { font-size: 56px !important; line-height: 1 !important; margin-top: -8px !important; }
h2 { font-size: 30px !important; line-height: 1.1 !important; margin-bottom: 4px !important; }
h3 { font-size: 22px !important; }
.title-breadcrumb { font-size: 11px !important; text-transform: uppercase; letter-spacing: 0.12em; color: var(--muted); font-weight: 600; margin-bottom: 8px; font-family: 'DM Sans', sans-serif !important; }
.title-meta { font-family: 'JetBrains Mono', monospace !important; font-size: 12px; color: var(--muted); margin-top: 10px; }

/* KPI metrics */
[data-testid="stMetricValue"] { font-family: 'Instrument Serif', serif !important; font-size: 40px !important; font-weight: 400 !important; letter-spacing: -0.02em; color: var(--ink) !important; }
[data-testid="stMetricLabel"] { font-size: 11px !important; text-transform: uppercase !important; letter-spacing: 0.1em !important; color: var(--muted) !important; font-weight: 600 !important; }
[data-testid="stMetricDelta"] { font-family: 'JetBrains Mono', monospace !important; font-size: 11px !important; }

/* Tighter dataframes */
[data-testid="stDataFrame"] { border: 1px solid var(--line); border-radius: 10px; }
[data-testid="stDataFrame"] div { font-variant-numeric: tabular-nums !important; }

/* Sidebar */
section[data-testid="stSidebar"] { background: #ffffff; border-right: 1px solid var(--line); }
section[data-testid="stSidebar"] h2 { font-size: 24px !important; }

/* Hide footer / decoration */
footer, [data-testid="stToolbar"] { visibility: hidden; }

/* Tag pills */
.tag-pause, .tag-watch, .tag-scale, .tag-stable, .tag-none {
  display: inline-block; padding: 3px 10px; border-radius: 999px;
  font-size: 10px; font-weight: 600; text-transform: uppercase;
  letter-spacing: 0.06em; font-family: 'DM Sans', sans-serif;
}
.tag-pause { background: rgba(196,59,26,0.14); color: var(--neg); }
.tag-watch { background: rgba(184,132,43,0.14); color: var(--warn); }
.tag-scale { background: rgba(10,124,74,0.14); color: var(--pos); }
.tag-stable { background: rgba(0,0,0,0.05); color: var(--muted); }
.tag-none { background: transparent; color: var(--muted-2); }

/* Banner card */
.banner {
  display: flex; gap: 28px; align-items: center;
  background: #fff; padding: 18px 22px; border-radius: 10px;
  border: 1px solid var(--line); margin: 10px 0 20px;
}
.banner .num { font-family: 'Instrument Serif', serif; font-style: italic; font-size: 28px; }
.banner .label { font-size: 10px; text-transform: uppercase; letter-spacing: 0.1em; color: var(--muted); font-weight: 600; margin-top: 2px; }

.divider-line { height: 1px; background: var(--line); margin: 24px 0; }
</style>
""",
    unsafe_allow_html=True,
)


# ─────────────────────────────────────────────────────────────
# Data loading
# ─────────────────────────────────────────────────────────────
DATA_PATH = Path(__file__).parent / "data" / "data.parquet"
TTMK_APPS = {"Nerchuko", "Arivu", "Vidhya", "Kali"}


@st.cache_data(show_spinner="Loading data…")
def load_default():
    if DATA_PATH.exists():
        df = pd.read_parquet(DATA_PATH)
        df["date"] = pd.to_datetime(df["date"]).dt.date
        return df
    return pd.DataFrame()


@st.cache_data(show_spinner="Parsing Excel…")
def parse_excel(file_bytes: bytes):
    """Parse a freshly uploaded .xlsx with 'raw file' and optional 'raw-file L30D' sheets."""
    xl = pd.ExcelFile(BytesIO(file_bytes))

    def proc(sheet, has_seg):
        df = pd.read_excel(xl, sheet_name=sheet)
        df = df.dropna(subset=["source", "campaign", "ad_set", "date_tz"]).copy()
        if has_seg:
            df["app"] = df["App Seggregation"].astype(str)
        else:
            df["app"] = df["App"].apply(lambda a: "TTMK" if a in TTMK_APPS else ("Seekho" if a == "Seekho" else None))
        df = df[df["app"].isin(["Seekho", "TTMK"])].copy()
        df["date"] = pd.to_datetime(df["date_tz"]).dt.date
        df["campaign_type"] = df.get("Campaign Type", "Unclassified").astype(str).fillna("Unclassified").replace("nan", "Unclassified")
        df = df.rename(columns={
            "ad_set": "adset", "total_cost": "cost", "D0_paid_users": "orders",
            "p0_unin_users": "uninstalls", "p0_cancel_users": "cancellations",
            "P1_paid_users": "paid_subs",
        })
        for c in ["app", "source", "campaign_type", "campaign", "adset"]:
            df[c] = df[c].astype(str)
        for c in ["cost", "orders", "uninstalls", "cancellations", "paid_subs", "installs", "clicks", "impressions"]:
            df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0).round().astype("int64")
        return df[["date", "app", "source", "campaign_type", "campaign", "adset",
                   "cost", "orders", "uninstalls", "cancellations", "paid_subs",
                   "installs", "clicks", "impressions"]]

    parts = []
    if "raw file" in xl.sheet_names:
        parts.append(proc("raw file", True))
    if "raw-file L30D" in xl.sheet_names:
        parts.append(proc("raw-file L30D", False))
    if not parts:
        st.error("File doesn't contain 'raw file' or 'raw-file L30D' sheets.")
        return pd.DataFrame()
    combined = pd.concat(parts, ignore_index=True).drop_duplicates(
        subset=["date", "app", "source", "campaign", "adset"], keep="last"
    )
    return combined


# ─────────────────────────────────────────────────────────────
# Sidebar
# ─────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## Settings")

    with st.expander("📂 Data source", expanded=False):
        uploaded = st.file_uploader("Upload latest .xlsx", type=["xlsx"])
        st.caption("Or use the bundled data (37 days, Seekho + TTMK).")

    df = parse_excel(uploaded.read()) if uploaded else load_default()

    if df.empty:
        st.error("No data loaded. Upload a file above.")
        st.stop()

    st.markdown("---")
    st.markdown("**View**")
    view = st.radio("View", ["Weekly", "Daily"], horizontal=True, label_visibility="collapsed")

    all_dates = sorted(df["date"].unique())
    min_d, max_d = all_dates[0], all_dates[-1]

    if view == "Weekly":
        end_date = st.date_input(
            "Week ending", value=max_d, min_value=all_dates[6], max_value=max_d,
        )
        start_date = end_date - timedelta(days=6)
        prev_end = start_date - timedelta(days=1)
        prev_start = prev_end - timedelta(days=6)
        period_label = f"{start_date.strftime('%b %d')} → {end_date.strftime('%b %d')}"
        prev_label = "prior 7d"
    else:
        anchor = st.date_input("Day", value=max_d, min_value=min_d, max_value=max_d)
        start_date = end_date = anchor
        prev_start = prev_end = anchor - timedelta(days=1)
        period_label = anchor.strftime("%a %b %d, %Y")
        prev_label = "prior day"

    st.markdown("---")
    st.markdown("**Filters**")
    apps_all = sorted(df["app"].unique())
    sources_all = sorted(df["source"].unique())
    cts_all = sorted(df["campaign_type"].unique())
    sel_apps = st.multiselect("App", apps_all, default=apps_all)
    sel_sources = st.multiselect("Source", sources_all, default=sources_all)
    sel_cts = st.multiselect("Campaign Type", cts_all, default=cts_all)

    st.markdown("---")
    with st.expander("⚙ Action rules", expanded=False):
        st.markdown("**Pause if any:**")
        t_p_subscac = st.number_input("Subs-CAC > ₹", value=3000, step=100)
        t_p_cost = st.number_input("AND cost > ₹", value=50000, step=5000)
        t_p_unin = st.number_input("OR unin% >", value=25.0, step=0.5)
        t_p_canc = st.number_input("OR canc% >", value=35.0, step=0.5)
        st.markdown("**Watch if any:**")
        t_w_unin = st.number_input("unin% >", value=18.0, step=0.5)
        t_w_canc = st.number_input("OR canc% >", value=28.0, step=0.5)
        t_w_cac = st.number_input("OR CAC > ₹", value=700)
        t_w_subscac = st.number_input("OR Subs-CAC > ₹", value=2000)
        st.markdown("**Scale if all:**")
        t_s_subscac = st.number_input("Subs-CAC < ₹", value=1200)
        t_s_cost = st.number_input("AND cost > ₹", value=50000, step=5000, key="ts_cost")
        t_s_unin = st.number_input("AND unin% <", value=12.0, step=0.5)
        t_s_canc = st.number_input("AND canc% <", value=22.0, step=0.5)
        st.markdown("**Min thresholds for tagging:**")
        t_min_cost = st.number_input("Min cost ₹", value=10000)
        t_min_orders = st.number_input("Min orders", value=20)


THRESH = {
    "p_subscac": t_p_subscac, "p_cost": t_p_cost, "p_unin": t_p_unin, "p_canc": t_p_canc,
    "w_unin": t_w_unin, "w_canc": t_w_canc, "w_cac": t_w_cac, "w_subscac": t_w_subscac,
    "s_subscac": t_s_subscac, "s_cost": t_s_cost, "s_unin": t_s_unin, "s_canc": t_s_canc,
    "min_cost": t_min_cost, "min_orders": t_min_orders,
}


# ─────────────────────────────────────────────────────────────
# Computation helpers
# ─────────────────────────────────────────────────────────────
def filter_df(df, start_d, end_d):
    mask = (
        (df["date"] >= start_d) & (df["date"] <= end_d)
        & df["app"].isin(sel_apps)
        & df["source"].isin(sel_sources)
        & df["campaign_type"].isin(sel_cts)
    )
    return df[mask]


def aggregate(df: pd.DataFrame, group_cols=None):
    """Returns a dict (overall) or DataFrame with derived metrics."""
    if group_cols:
        g = df.groupby(group_cols, as_index=False, dropna=False).agg(
            cost=("cost", "sum"), orders=("orders", "sum"),
            uninstalls=("uninstalls", "sum"), cancellations=("cancellations", "sum"),
            paid_subs=("paid_subs", "sum"), installs=("installs", "sum"),
            clicks=("clicks", "sum"), impressions=("impressions", "sum"),
        )
    else:
        g = pd.DataFrame([df[["cost", "orders", "uninstalls", "cancellations",
                              "paid_subs", "installs", "clicks", "impressions"]].sum()])
    with np.errstate(divide="ignore", invalid="ignore"):
        g["cac"] = np.where(g["orders"] > 0, g["cost"] / g["orders"], np.nan)
        g["t2p"] = np.where(g["orders"] > 0, g["paid_subs"] / g["orders"] * 100, np.nan)
        g["subscac"] = np.where(g["paid_subs"] > 0, g["cost"] / g["paid_subs"], np.nan)
        g["unin_pct"] = np.where(g["orders"] > 0, g["uninstalls"] / g["orders"] * 100, np.nan)
        g["canc_pct"] = np.where(g["orders"] > 0, g["cancellations"] / g["orders"] * 100, np.nan)
        g["ctr"] = np.where(g["impressions"] > 0, g["clicks"] / g["impressions"] * 100, np.nan)
        g["cpm"] = np.where(g["impressions"] > 0, g["cost"] / g["impressions"] * 1000, np.nan)
        g["cpi"] = np.where(g["installs"] > 0, g["cost"] / g["installs"], np.nan)
        g["i_conv"] = np.where(g["installs"] > 0, g["orders"] / g["installs"] * 100, np.nan)
    return g


def tag_row(row, thresh):
    if row["cost"] < thresh["min_cost"] or row["orders"] < thresh["min_orders"]:
        return None
    sc = row.get("subscac")
    un = row.get("unin_pct")
    cn = row.get("canc_pct")
    cac = row.get("cac")

    if (
        (pd.notna(sc) and sc > thresh["p_subscac"] and row["cost"] > thresh["p_cost"])
        or (pd.notna(un) and un > thresh["p_unin"])
        or (pd.notna(cn) and cn > thresh["p_canc"])
    ):
        return "pause"
    if (
        pd.notna(sc) and sc < thresh["s_subscac"] and row["cost"] > thresh["s_cost"]
        and (pd.isna(un) or un < thresh["s_unin"])
        and (pd.isna(cn) or cn < thresh["s_canc"])
    ):
        return "scale"
    if (
        (pd.notna(un) and un > thresh["w_unin"])
        or (pd.notna(cn) and cn > thresh["w_canc"])
        or (pd.notna(cac) and cac > thresh["w_cac"])
        or (pd.notna(sc) and sc > thresh["w_subscac"])
    ):
        return "watch"
    return "stable"


def fmt_inr(v):
    if pd.isna(v) or v is None:
        return "—"
    v = float(v)
    if v >= 1e7:
        return f"₹{v/1e7:.1f} cr"
    if v >= 1e5:
        return f"₹{v/1e5:.1f} L"
    if v >= 1e3:
        return f"₹{v/1e3:.1f} k"
    return f"₹{v:,.0f}"


def fmt_num(v):
    if pd.isna(v) or v is None:
        return "—"
    v = float(v)
    if v >= 1e7:
        return f"{v/1e7:.2f} cr"
    if v >= 1e5:
        return f"{v/1e5:.1f} L"
    if v >= 1e3:
        return f"{v/1e3:.1f} k"
    return f"{v:,.0f}"


def fmt_pct(v, decimals=1):
    return "—" if pd.isna(v) or v is None else f"{float(v):.{decimals}f}%"


def delta_pct(cur, prev):
    if pd.isna(cur) or pd.isna(prev) or prev == 0:
        return None
    return (cur - prev) / prev * 100


# ─────────────────────────────────────────────────────────────
# Title
# ─────────────────────────────────────────────────────────────
st.markdown('<div class="title-breadcrumb">growth · paid acquisition · daily monitor</div>', unsafe_allow_html=True)
st.markdown(f"# uninstall <i>control</i> & actions", unsafe_allow_html=True)
n_rows = len(df)
n_camps = df["campaign"].nunique()
n_ads = df["adset"].nunique()
st.markdown(
    f'<div class="title-meta">{period_label} · comparing to {prev_label} · '
    f'{n_rows:,} rows · {n_camps} campaigns · {n_ads:,} adsets</div>',
    unsafe_allow_html=True,
)
st.write("")


# ─────────────────────────────────────────────────────────────
# KPI rows
# ─────────────────────────────────────────────────────────────
cur_data = filter_df(df, start_date, end_date)
prev_data = filter_df(df, prev_start, prev_end)

m_cur = aggregate(cur_data).iloc[0].to_dict()
m_prev = aggregate(prev_data).iloc[0].to_dict()


def metric_card(col, label, cur_val, prev_val, fmt_fn, dir_lower_is_better=False):
    d = delta_pct(cur_val, prev_val)
    delta_str = None if d is None else f"{d:+.1f}% vs {prev_label}"
    delta_color = "inverse" if dir_lower_is_better else "normal"
    col.metric(label, fmt_fn(cur_val), delta_str, delta_color=delta_color)


r1 = st.columns(6)
metric_card(r1[0], "Spend", m_cur["cost"], m_prev["cost"], fmt_inr)
metric_card(r1[1], "D0 Orders", m_cur["orders"], m_prev["orders"], fmt_num)
metric_card(r1[2], "CAC", m_cur["cac"], m_prev["cac"], fmt_inr, dir_lower_is_better=True)
metric_card(r1[3], "t2p %", m_cur["t2p"], m_prev["t2p"], fmt_pct)
metric_card(r1[4], "Subs-CAC", m_cur["subscac"], m_prev["subscac"], fmt_inr, dir_lower_is_better=True)
metric_card(r1[5], "Uninstall %", m_cur["unin_pct"], m_prev["unin_pct"], fmt_pct, dir_lower_is_better=True)

r2 = st.columns(6)
metric_card(r2[0], "Cancel %", m_cur["canc_pct"], m_prev["canc_pct"], fmt_pct, dir_lower_is_better=True)
metric_card(r2[1], "CTR %", m_cur["ctr"], m_prev["ctr"], lambda v: fmt_pct(v, 2))
metric_card(r2[2], "CPM", m_cur["cpm"], m_prev["cpm"], fmt_inr, dir_lower_is_better=True)
metric_card(r2[3], "CPI", m_cur["cpi"], m_prev["cpi"], fmt_inr, dir_lower_is_better=True)
metric_card(r2[4], "Install → Order", m_cur["i_conv"], m_prev["i_conv"], fmt_pct)
metric_card(r2[5], "Impressions", m_cur["impressions"], m_prev["impressions"], fmt_num)


# ─────────────────────────────────────────────────────────────
# Tag counts banner
# ─────────────────────────────────────────────────────────────
adset_agg = aggregate(cur_data, ["app", "source", "campaign_type", "campaign", "adset"])
adset_agg["action"] = adset_agg.apply(lambda r: tag_row(r, THRESH), axis=1)

tag_counts = adset_agg["action"].value_counts().to_dict()

st.markdown(
    f'''
<div class="banner">
  <div><div class="num" style="color:var(--neg);">⏸ {tag_counts.get('pause', 0)}</div><div class="label">Pause</div></div>
  <div><div class="num" style="color:var(--warn);">◐ {tag_counts.get('watch', 0)}</div><div class="label">Watch</div></div>
  <div><div class="num" style="color:var(--pos);">▲ {tag_counts.get('scale', 0)}</div><div class="label">Scale</div></div>
  <div><div class="num" style="color:var(--muted);">● {tag_counts.get('stable', 0)}</div><div class="label">Stable</div></div>
  <div style="border-left:1px solid var(--line);padding-left:24px;"><div class="num">{int(adset_agg['action'].isna().sum())}</div><div class="label">Untagged (too small)</div></div>
  <div style="margin-left:auto;font-size:11px;color:var(--muted);font-style:italic;font-family:'Instrument Serif',serif;">adset-level signals · tweak rules in the sidebar</div>
</div>
''',
    unsafe_allow_html=True,
)


# ─────────────────────────────────────────────────────────────
# Tabs
# ─────────────────────────────────────────────────────────────
tab_adsets, tab_hier, tab_movers = st.tabs(["📋  Adset table", "🏗  Hierarchy", "🚨  Top movers"])


def style_df(df, columns_config, hide_cols=None):
    return st.dataframe(
        df,
        column_config=columns_config,
        hide_index=True,
        use_container_width=True,
        height=560,
        column_order=[c for c in df.columns if (not hide_cols or c not in hide_cols)],
    )


def make_action_emoji(tag):
    if tag == "pause": return "⏸ pause"
    if tag == "watch": return "◐ watch"
    if tag == "scale": return "▲ scale"
    if tag == "stable": return "● stable"
    return "—"


# ── Adset table ──
with tab_adsets:
    search = st.text_input("Search campaign or adset", placeholder="e.g. utilise time, sarkari, top sub")

    show = adset_agg.copy()
    if search:
        mask = (show["campaign"].str.lower().str.contains(search.lower())
                | show["adset"].str.lower().str.contains(search.lower()))
        show = show[mask]

    # Compute prior period to attach a delta column for cost (most-watched)
    prev_adset = aggregate(prev_data, ["app", "source", "campaign_type", "campaign", "adset"])
    prev_lookup = prev_adset.set_index(["app", "source", "campaign_type", "campaign", "adset"])
    show["_key"] = list(zip(show["app"], show["source"], show["campaign_type"], show["campaign"], show["adset"]))
    show["cost_prev"] = show["_key"].map(lambda k: prev_lookup["cost"].get(k, np.nan) if k in prev_lookup.index else np.nan)
    show["cost_delta_pct"] = (show["cost"] - show["cost_prev"]) / show["cost_prev"].replace(0, np.nan) * 100
    show["action_display"] = show["action"].map(make_action_emoji)
    show = show.drop(columns=["_key", "cost_prev"])

    show = show.sort_values("cost", ascending=False).reset_index(drop=True)

    display = show[[
        "action_display", "app", "source", "campaign_type", "campaign", "adset",
        "cost", "cost_delta_pct", "orders", "cac", "t2p", "subscac",
        "unin_pct", "canc_pct", "ctr", "cpm", "cpi",
    ]].rename(columns={
        "action_display": "Action", "campaign_type": "Type",
        "cost_delta_pct": "Cost Δ%",
    })

    style_df(
        display,
        {
            "Action": st.column_config.TextColumn(width="small"),
            "app": st.column_config.TextColumn("App", width="small"),
            "source": st.column_config.TextColumn("Source", width="small"),
            "Type": st.column_config.TextColumn(width="small"),
            "campaign": st.column_config.TextColumn("Campaign", width="medium"),
            "adset": st.column_config.TextColumn("Adset", width="medium"),
            "cost": st.column_config.NumberColumn("Cost ₹", format="₹%d"),
            "Cost Δ%": st.column_config.NumberColumn(format="%+.1f%%"),
            "orders": st.column_config.NumberColumn("Orders", format="%d"),
            "cac": st.column_config.NumberColumn("CAC ₹", format="₹%.0f"),
            "t2p": st.column_config.NumberColumn("t2p %", format="%.1f%%"),
            "subscac": st.column_config.NumberColumn("Subs-CAC ₹", format="₹%.0f"),
            "unin_pct": st.column_config.NumberColumn("Unin %", format="%.2f%%"),
            "canc_pct": st.column_config.NumberColumn("Canc %", format="%.2f%%"),
            "ctr": st.column_config.NumberColumn("CTR %", format="%.2f%%"),
            "cpm": st.column_config.NumberColumn("CPM ₹", format="₹%.0f"),
            "cpi": st.column_config.NumberColumn("CPI ₹", format="₹%.0f"),
        },
    )

    # Download
    csv = display.to_csv(index=False).encode("utf-8")
    st.download_button(
        "↓ Download as CSV",
        csv,
        file_name=f"adset_actions_{start_date}_to_{end_date}.csv",
        mime="text/csv",
        type="secondary",
    )


# ── Hierarchy view (drill via selectboxes) ──
with tab_hier:
    st.caption("Drill down level by level. Each table shows the same metrics, narrowed by your selections above it.")

    # Level 1: App summary
    st.markdown("##### app level")
    app_summary = aggregate(cur_data, ["app"]).sort_values("cost", ascending=False)
    style_df(
        app_summary[["app", "cost", "orders", "cac", "t2p", "subscac", "unin_pct", "canc_pct"]],
        {
            "app": "App",
            "cost": st.column_config.NumberColumn("Cost ₹", format="₹%d"),
            "orders": st.column_config.NumberColumn("Orders", format="%d"),
            "cac": st.column_config.NumberColumn("CAC ₹", format="₹%.0f"),
            "t2p": st.column_config.NumberColumn("t2p %", format="%.1f%%"),
            "subscac": st.column_config.NumberColumn("Subs-CAC ₹", format="₹%.0f"),
            "unin_pct": st.column_config.NumberColumn("Unin %", format="%.2f%%"),
            "canc_pct": st.column_config.NumberColumn("Canc %", format="%.2f%%"),
        },
    )

    pick_app = st.selectbox("Drill into App", ["—"] + list(app_summary["app"]))
    if pick_app != "—":
        sub = cur_data[cur_data["app"] == pick_app]

        st.markdown(f"##### source within `{pick_app}`")
        src_summary = aggregate(sub, ["source"]).sort_values("cost", ascending=False)
        style_df(
            src_summary[["source", "cost", "orders", "cac", "t2p", "subscac", "unin_pct", "canc_pct"]],
            {
                "source": "Source",
                "cost": st.column_config.NumberColumn("Cost ₹", format="₹%d"),
                "orders": st.column_config.NumberColumn("Orders", format="%d"),
                "cac": st.column_config.NumberColumn("CAC ₹", format="₹%.0f"),
                "t2p": st.column_config.NumberColumn("t2p %", format="%.1f%%"),
                "subscac": st.column_config.NumberColumn("Subs-CAC ₹", format="₹%.0f"),
                "unin_pct": st.column_config.NumberColumn("Unin %", format="%.2f%%"),
                "canc_pct": st.column_config.NumberColumn("Canc %", format="%.2f%%"),
            },
        )

        pick_src = st.selectbox("Drill into Source", ["—"] + list(src_summary["source"]))
        if pick_src != "—":
            sub2 = sub[sub["source"] == pick_src]

            st.markdown(f"##### campaign within `{pick_app}` × `{pick_src}`")
            cm_summary = aggregate(sub2, ["campaign_type", "campaign"]).sort_values("cost", ascending=False)
            style_df(
                cm_summary[["campaign_type", "campaign", "cost", "orders", "cac", "t2p", "subscac", "unin_pct", "canc_pct"]],
                {
                    "campaign_type": st.column_config.TextColumn("Type", width="small"),
                    "campaign": st.column_config.TextColumn("Campaign", width="large"),
                    "cost": st.column_config.NumberColumn("Cost ₹", format="₹%d"),
                    "orders": st.column_config.NumberColumn("Orders", format="%d"),
                    "cac": st.column_config.NumberColumn("CAC ₹", format="₹%.0f"),
                    "t2p": st.column_config.NumberColumn("t2p %", format="%.1f%%"),
                    "subscac": st.column_config.NumberColumn("Subs-CAC ₹", format="₹%.0f"),
                    "unin_pct": st.column_config.NumberColumn("Unin %", format="%.2f%%"),
                    "canc_pct": st.column_config.NumberColumn("Canc %", format="%.2f%%"),
                },
            )

            pick_cm = st.selectbox("Drill into Campaign", ["—"] + list(cm_summary["campaign"]))
            if pick_cm != "—":
                sub3 = sub2[sub2["campaign"] == pick_cm]
                st.markdown(f"##### adsets within `{pick_cm}`")
                ad_summary = aggregate(sub3, ["adset"]).sort_values("cost", ascending=False)
                ad_summary["action"] = ad_summary.apply(lambda r: tag_row(r, THRESH), axis=1)
                ad_summary["Action"] = ad_summary["action"].map(make_action_emoji)
                style_df(
                    ad_summary[["Action", "adset", "cost", "orders", "cac", "t2p", "subscac", "unin_pct", "canc_pct", "ctr", "cpm"]],
                    {
                        "Action": st.column_config.TextColumn(width="small"),
                        "adset": st.column_config.TextColumn("Adset", width="large"),
                        "cost": st.column_config.NumberColumn("Cost ₹", format="₹%d"),
                        "orders": st.column_config.NumberColumn("Orders", format="%d"),
                        "cac": st.column_config.NumberColumn("CAC ₹", format="₹%.0f"),
                        "t2p": st.column_config.NumberColumn("t2p %", format="%.1f%%"),
                        "subscac": st.column_config.NumberColumn("Subs-CAC ₹", format="₹%.0f"),
                        "unin_pct": st.column_config.NumberColumn("Unin %", format="%.2f%%"),
                        "canc_pct": st.column_config.NumberColumn("Canc %", format="%.2f%%"),
                        "ctr": st.column_config.NumberColumn("CTR %", format="%.2f%%"),
                        "cpm": st.column_config.NumberColumn("CPM ₹", format="₹%.0f"),
                    },
                )


# ── Top movers ──
with tab_movers:
    st.caption(f"Adsets with the biggest swings vs {prev_label}. Filtered to adsets above min cost / min orders.")

    prev_full = aggregate(prev_data, ["app", "source", "campaign_type", "campaign", "adset"])
    merged = adset_agg.merge(
        prev_full[["app", "source", "campaign_type", "campaign", "adset", "cost", "cac", "subscac", "unin_pct"]].rename(
            columns={"cost": "cost_prev", "cac": "cac_prev", "subscac": "subscac_prev", "unin_pct": "unin_prev"}),
        on=["app", "source", "campaign_type", "campaign", "adset"], how="left",
    )
    merged = merged[(merged["cost"] >= THRESH["min_cost"]) & (merged["orders"] >= THRESH["min_orders"])].copy()

    merged["spend_change_inr"] = merged["cost"] - merged["cost_prev"]
    merged["spend_change_pct"] = (merged["cost"] - merged["cost_prev"]) / merged["cost_prev"].replace(0, np.nan) * 100
    merged["cac_change_pct"] = (merged["cac"] - merged["cac_prev"]) / merged["cac_prev"].replace(0, np.nan) * 100
    merged["subscac_change_pct"] = (merged["subscac"] - merged["subscac_prev"]) / merged["subscac_prev"].replace(0, np.nan) * 100

    col_a, col_b = st.columns(2)

    with col_a:
        st.markdown("##### biggest spend increases")
        biggest = merged.dropna(subset=["spend_change_inr"]).nlargest(10, "spend_change_inr")
        biggest["Action"] = biggest["action"].map(make_action_emoji)
        style_df(
            biggest[["Action", "app", "source", "campaign", "adset", "cost_prev", "cost", "spend_change_inr", "spend_change_pct", "cac", "subscac"]].rename(columns={
                "cost_prev": "Prev cost", "cost": "Cur cost",
                "spend_change_inr": "Δ ₹", "spend_change_pct": "Δ %",
            }),
            {
                "Action": st.column_config.TextColumn(width="small"),
                "app": "App", "source": "Source",
                "campaign": st.column_config.TextColumn("Campaign", width="medium"),
                "adset": st.column_config.TextColumn("Adset", width="medium"),
                "Prev cost": st.column_config.NumberColumn(format="₹%d"),
                "Cur cost": st.column_config.NumberColumn(format="₹%d"),
                "Δ ₹": st.column_config.NumberColumn(format="₹%+d"),
                "Δ %": st.column_config.NumberColumn(format="%+.1f%%"),
                "cac": st.column_config.NumberColumn("CAC ₹", format="₹%.0f"),
                "subscac": st.column_config.NumberColumn("Subs-CAC ₹", format="₹%.0f"),
            },
        )

    with col_b:
        st.markdown("##### biggest CAC deteriorations")
        worst_cac = merged.dropna(subset=["cac_change_pct"]).nlargest(10, "cac_change_pct")
        worst_cac["Action"] = worst_cac["action"].map(make_action_emoji)
        style_df(
            worst_cac[["Action", "app", "source", "campaign", "adset", "cac_prev", "cac", "cac_change_pct", "cost", "subscac"]].rename(columns={
                "cac_prev": "Prev CAC", "cac": "Cur CAC",
                "cac_change_pct": "CAC Δ %",
            }),
            {
                "Action": st.column_config.TextColumn(width="small"),
                "app": "App", "source": "Source",
                "campaign": st.column_config.TextColumn("Campaign", width="medium"),
                "adset": st.column_config.TextColumn("Adset", width="medium"),
                "Prev CAC": st.column_config.NumberColumn(format="₹%.0f"),
                "Cur CAC": st.column_config.NumberColumn(format="₹%.0f"),
                "CAC Δ %": st.column_config.NumberColumn(format="%+.1f%%"),
                "cost": st.column_config.NumberColumn("Cost ₹", format="₹%d"),
                "subscac": st.column_config.NumberColumn("Subs-CAC ₹", format="₹%.0f"),
            },
        )

    col_c, col_d = st.columns(2)

    with col_c:
        st.markdown("##### subs-CAC improvements (cheaper paid subs)")
        best_subscac = merged.dropna(subset=["subscac_change_pct"]).nsmallest(10, "subscac_change_pct")
        best_subscac["Action"] = best_subscac["action"].map(make_action_emoji)
        style_df(
            best_subscac[["Action", "app", "source", "campaign", "adset", "subscac_prev", "subscac", "subscac_change_pct", "cost"]].rename(columns={
                "subscac_prev": "Prev Subs-CAC", "subscac": "Cur Subs-CAC",
                "subscac_change_pct": "Δ %",
            }),
            {
                "Action": st.column_config.TextColumn(width="small"),
                "app": "App", "source": "Source",
                "campaign": st.column_config.TextColumn("Campaign", width="medium"),
                "adset": st.column_config.TextColumn("Adset", width="medium"),
                "Prev Subs-CAC": st.column_config.NumberColumn(format="₹%.0f"),
                "Cur Subs-CAC": st.column_config.NumberColumn(format="₹%.0f"),
                "Δ %": st.column_config.NumberColumn(format="%+.1f%%"),
                "cost": st.column_config.NumberColumn("Cost ₹", format="₹%d"),
            },
        )

    with col_d:
        st.markdown("##### uninstall % deteriorations")
        worst_unin = merged.copy()
        worst_unin["unin_change"] = worst_unin["unin_pct"] - worst_unin["unin_prev"]
        worst_unin = worst_unin.dropna(subset=["unin_change"]).nlargest(10, "unin_change")
        worst_unin["Action"] = worst_unin["action"].map(make_action_emoji)
        style_df(
            worst_unin[["Action", "app", "source", "campaign", "adset", "unin_prev", "unin_pct", "unin_change", "cost"]].rename(columns={
                "unin_prev": "Prev Unin %", "unin_pct": "Cur Unin %", "unin_change": "Δ pp",
            }),
            {
                "Action": st.column_config.TextColumn(width="small"),
                "app": "App", "source": "Source",
                "campaign": st.column_config.TextColumn("Campaign", width="medium"),
                "adset": st.column_config.TextColumn("Adset", width="medium"),
                "Prev Unin %": st.column_config.NumberColumn(format="%.2f%%"),
                "Cur Unin %": st.column_config.NumberColumn(format="%.2f%%"),
                "Δ pp": st.column_config.NumberColumn(format="%+.2f"),
                "cost": st.column_config.NumberColumn("Cost ₹", format="₹%d"),
            },
        )


st.markdown('<div class="divider-line"></div>', unsafe_allow_html=True)
st.caption(
    f"Comparing {period_label} vs {prev_label}. All metrics computed from raw adset-day rows. "
    "Adjust action rules in the sidebar — table re-tags instantly."
)
