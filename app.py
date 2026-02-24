"""
Data Pipeline Dashboard
Upload CSV/Excel → Map Columns → Explore + Generate Reports
Run: streamlit run app.py
"""

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import numpy as np
import json, os, sys

st.set_page_config(
    page_title="Data Pipeline Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown("""
<style>
  @import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@300;400;500;600;700&family=DM+Mono:wght@400;500&display=swap');
  html, body, [class*="css"] { font-family: 'DM Sans', sans-serif; }
  #MainMenu, footer, header { visibility: hidden; }
  .block-container { padding: 2rem 2.5rem 2rem; }
  .stApp { background: #060d1a; }
  .kpi-card {
    background: linear-gradient(145deg, #1e293b, #0f172a);
    border: 1px solid rgba(148,163,184,0.1);
    border-radius: 16px; padding: 22px 24px; text-align: center;
    position: relative; overflow: hidden;
  }
  .kpi-card::before {
    content:''; position:absolute; top:0; left:0; right:0; height:3px;
    background: linear-gradient(90deg, #3b82f6, #60a5fa);
  }
  .kpi-val { font-size: 2rem; font-weight:700; color:#f1f5f9; font-family:'DM Mono'; }
  .kpi-lbl { font-size:0.75rem; color:#64748b; text-transform:uppercase; letter-spacing:0.08em; margin-top:4px; }
  .sec-title {
    font-size:1.05rem; font-weight:600; color:#94a3b8;
    text-transform:uppercase; letter-spacing:0.08em;
    padding-bottom:10px; border-bottom:1px solid rgba(148,163,184,0.1); margin-bottom:16px;
  }
  .chip {
    display:inline-block; background:rgba(59,130,246,0.15); color:#60a5fa;
    border:1px solid rgba(59,130,246,0.3); border-radius:999px;
    padding:3px 12px; font-size:0.75rem; font-weight:500; margin:2px;
  }
  .stSelectbox>div>div {
    background-color:#1e293b !important; border-color:rgba(148,163,184,0.2)!important;
    color:#f1f5f9!important; border-radius:10px!important;
  }
  .stFileUploader>div {
    background:rgba(30,41,59,0.5)!important;
    border:2px dashed rgba(99,102,241,0.4)!important; border-radius:16px!important;
  }
  .stButton>button { border-radius:10px!important; font-weight:600!important; font-family:'DM Sans'!important; }
  div[data-testid="stMetric"] { background:#1e293b; border-radius:12px; padding:16px; border:1px solid rgba(148,163,184,0.1); }
  [data-testid="stMetricValue"] { color:#f1f5f9!important; font-family:'DM Mono'!important; }
  [data-testid="stMetricLabel"] { color:#64748b!important; }
  div[data-baseweb="tab-list"] { background:#1e293b; border-radius:10px; padding:4px; }
  button[data-baseweb="tab"] { color:#94a3b8!important; }
  button[aria-selected="true"] { background:#3b82f6!important; border-radius:8px!important; color:white!important; }
</style>
""", unsafe_allow_html=True)

CHART_LAYOUT = dict(
    paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(15,23,42,0.6)",
    font=dict(family="DM Sans", color="#94a3b8"),
    xaxis=dict(gridcolor="rgba(148,163,184,0.07)", showline=False, zeroline=False),
    yaxis=dict(gridcolor="rgba(148,163,184,0.07)", showline=False, zeroline=False),
    margin=dict(l=16, r=16, t=36, b=16),
)
COLORS = ["#3b82f6","#60a5fa","#34d399","#f59e0b","#a78bfa","#f472b6"]

for key, default in [("df",None),("col_map",{}),("step","upload"),("file_name","")]:
    if key not in st.session_state:
        st.session_state[key] = default


def guess_col(cols, keywords):
    low = [c.lower() for c in cols]
    for kw in keywords:
        for i, c in enumerate(low):
            if kw in c:
                return cols[i]
    return "— (skip) —"


def fmt_num(n):
    if pd.isna(n): return "—"
    if n >= 1_000_000: return f"{n/1_000_000:.1f}M"
    if n >= 1_000: return f"{n/1_000:.1f}K"
    return f"{n:,.0f}"


# ── STEP 1: UPLOAD ──────────────────────────────────────────────────────────
def step_upload():
    st.markdown("""
    <div style="background:linear-gradient(135deg,#0f172a 0%,#1e293b 50%,#0f2044 100%);
         border-radius:24px; padding:60px 40px; text-align:center;
         border:1px solid rgba(148,163,184,0.15);
         box-shadow:0 25px 60px rgba(0,0,0,0.4), inset 0 1px 0 rgba(255,255,255,0.05);">
      <div style="font-size:2.2rem; font-weight:700; color:#f1f5f9; margin-bottom:8px;">
        📊 Data Pipeline Dashboard
      </div>
      <div style="color:#64748b; font-size:1rem;">Upload your data file to get started</div>
    </div>
    """, unsafe_allow_html=True)
    st.markdown("<br>", unsafe_allow_html=True)

    col_up, col_demo = st.columns([3,1], gap="large")
    with col_up:
        uploaded = st.file_uploader("Drop your file here", type=["csv","xlsx","xls"], label_visibility="collapsed")
        if uploaded:
            try:
                with st.spinner("Reading file…"):
                    if uploaded.name.endswith((".xlsx",".xls")):
                        df = pd.read_excel(uploaded)
                    else:
                        df = pd.read_csv(uploaded)
                st.session_state.df = df
                st.session_state.file_name = uploaded.name
                st.session_state.step = "map"
                st.rerun()
            except Exception as e:
                st.error(f"Could not read file: {e}")

    with col_demo:
        st.markdown("<br>", unsafe_allow_html=True)
        st.markdown('<div style="color:#475569; font-size:0.85rem; margin-bottom:8px;">Or try sample data</div>', unsafe_allow_html=True)
        if st.button("🎲 Load Sample", use_container_width=True):
            df = pd.read_csv("data/sample_data.csv", parse_dates=["date"])
            st.session_state.df = df
            st.session_state.file_name = "sample_data.csv"
            st.session_state.col_map = {"date":"date","category":"category","region":"region","value":"value","quantity":"quantity","status":"status"}
            st.session_state.step = "dashboard"
            st.rerun()

    st.markdown("""
    <div style="margin-top:32px; padding:20px; background:rgba(30,41,59,0.5);
         border-radius:14px; border:1px solid rgba(148,163,184,0.08);">
      <div style="color:#64748b; font-size:0.8rem; font-weight:600; text-transform:uppercase; letter-spacing:0.08em; margin-bottom:10px;">Supported formats</div>
      <span class="chip">CSV</span><span class="chip">Excel .xlsx</span><span class="chip">Excel .xls</span>
      <div style="color:#475569; font-size:0.78rem; margin-top:10px;">
        Best results with: date, category/group, numeric value, optional region &amp; status columns
      </div>
    </div>
    """, unsafe_allow_html=True)


# ── STEP 2: MAP COLUMNS ─────────────────────────────────────────────────────
def step_map():
    df = st.session_state.df
    cols = list(df.columns)
    opts = ["— (skip) —"] + cols

    st.markdown(f"""
    <div style="display:flex; align-items:center; gap:12px; margin-bottom:24px;">
      <div style="background:#3b82f6; border-radius:8px; width:36px; height:36px;
           display:flex; align-items:center; justify-content:center; font-size:1.2rem;">📁</div>
      <div>
        <div style="color:#f1f5f9; font-weight:600; font-size:1.1rem;">{st.session_state.file_name}</div>
        <div style="color:#64748b; font-size:0.82rem;">{len(df):,} rows × {len(cols)} columns</div>
      </div>
    </div>
    """, unsafe_allow_html=True)

    with st.expander("👀 Preview data", expanded=False):
        st.dataframe(df.head(8), use_container_width=True, height=220)

    st.markdown('<div class="sec-title">Map your columns</div>', unsafe_allow_html=True)
    st.markdown('<div style="color:#64748b; font-size:0.85rem; margin-bottom:20px;">Tell us what each column represents. Only <b style="color:#f1f5f9">Value</b> is required.</div>', unsafe_allow_html=True)

    guesses = {
        "date":     guess_col(cols, ["date","time","timestamp","tgl","tanggal"]),
        "category": guess_col(cols, ["cat","kategori","type","tipe","product","produk","name","nama"]),
        "region":   guess_col(cols, ["region","area","loc","city","kota","wilayah","branch","cabang"]),
        "value":    guess_col(cols, ["value","nilai","amount","jumlah","total","revenue","sales","harga","price"]),
        "quantity": guess_col(cols, ["qty","quantity","count","unit","num"]),
        "status":   guess_col(cols, ["status","state","kondisi","flag"]),
    }

    roles = {
        "date":     ("📅 Date column",     "For time-based charts"),
        "category": ("🏷️ Category column", "Groups your data (product, type, dept)"),
        "region":   ("🗺️ Region column",   "Geographic or org grouping"),
        "value":    ("💰 Value column *",   "Main numeric metric — REQUIRED"),
        "quantity": ("🔢 Quantity column",  "Secondary numeric metric"),
        "status":   ("🚦 Status column",    "Categorical state (Completed, Pending…)"),
    }

    c1, c2 = st.columns(2, gap="large")
    mapping = {}
    for i, (role, (label, hint)) in enumerate(roles.items()):
        col = c1 if i%2==0 else c2
        with col:
            def_idx = opts.index(guesses[role]) if guesses[role] in opts else 0
            mapping[role] = st.selectbox(label, opts, index=def_idx, help=hint, key=f"map_{role}")

    st.markdown("<br>", unsafe_allow_html=True)
    b1, b2, _ = st.columns([1,1,3])
    with b1:
        if st.button("← Back", use_container_width=True):
            st.session_state.step = "upload"
            st.rerun()
    with b2:
        if st.button("Go to Dashboard →", type="primary", use_container_width=True):
            if mapping["value"] == "— (skip) —":
                st.error("Please select a Value column.")
            else:
                st.session_state.col_map = mapping
                st.session_state.step = "dashboard"
                st.rerun()


# ── STEP 3: DASHBOARD ───────────────────────────────────────────────────────
def prep_df(df, col_map):
    rename = {v: k for k, v in col_map.items() if v and v != "— (skip) —"}
    df2 = df.rename(columns=rename).copy()
    if "date" in df2.columns:
        df2["date"] = pd.to_datetime(df2["date"], errors="coerce")
        df2["month"] = df2["date"].dt.to_period("M").astype(str)
        df2["quarter"] = "Q" + df2["date"].dt.quarter.astype(str)
    if "value" in df2.columns:
        df2["value"] = pd.to_numeric(df2["value"], errors="coerce")
    if "quantity" in df2.columns:
        df2["quantity"] = pd.to_numeric(df2["quantity"], errors="coerce")
    return df2


def step_dashboard():
    df_raw = prep_df(st.session_state.df, st.session_state.col_map)
    col_map = st.session_state.col_map
    has = {k: (v not in ("— (skip) —", None, "")) for k, v in col_map.items()}

    top_l, top_r = st.columns([6,2])
    with top_l:
        st.markdown(f"""
        <div style="display:flex; align-items:center; gap:10px;">
          <span style="font-size:1.6rem">📊</span>
          <span style="font-size:1.4rem; font-weight:700; color:#f1f5f9;">Data Dashboard</span>
          <span style="font-size:0.78rem; color:#475569; background:#1e293b;
               padding:2px 10px; border-radius:999px;">{st.session_state.file_name}</span>
        </div>
        """, unsafe_allow_html=True)
    with top_r:
        if st.button("⬆️ Upload new file", use_container_width=True):
            for k in ["df","col_map","file_name"]:
                st.session_state[k] = None if k!="col_map" else {}
            st.session_state.step = "upload"
            st.rerun()

    st.markdown("<hr style='border-color:rgba(148,163,184,0.08); margin:12px 0 20px;'>", unsafe_allow_html=True)

    # Sidebar filters
    with st.sidebar:
        st.markdown("### 🔧 Filters")
        df = df_raw.copy()
        if has.get("category"):
            cats = ["All"] + sorted(df["category"].dropna().unique().tolist())
            sc = st.selectbox("Category", cats)
            if sc != "All": df = df[df["category"] == sc]
        if has.get("region"):
            regs = ["All"] + sorted(df["region"].dropna().unique().tolist())
            sr = st.selectbox("Region", regs)
            if sr != "All": df = df[df["region"] == sr]
        if has.get("status"):
            stats = ["All"] + sorted(df["status"].dropna().unique().tolist())
            ss = st.selectbox("Status", stats)
            if ss != "All": df = df[df["status"] == ss]
        if has.get("date"):
            mn, mx = df["date"].min().date(), df["date"].max().date()
            dr = st.date_input("Date Range", (mn, mx), min_value=mn, max_value=mx)
            if len(dr)==2:
                df = df[(df["date"].dt.date >= dr[0]) & (df["date"].dt.date <= dr[1])]
        st.markdown("---")
        st.caption(f"{len(df):,} of {len(df_raw):,} records")
        if st.button("🔁 Remap columns"):
            st.session_state.step = "map"
            st.rerun()

    # KPIs
    kpi_cols = st.columns(4)
    kpis = [
        ("Total Value",    fmt_num(df["value"].sum()) if has.get("value") else "—"),
        ("Total Quantity", fmt_num(df["quantity"].sum()) if has.get("quantity") else "—"),
        ("Avg per Record", fmt_num(df["value"].mean()) if has.get("value") else "—"),
        ("Records",        f"{len(df):,}"),
    ]
    for col, (lbl, val) in zip(kpi_cols, kpis):
        with col:
            st.markdown(f'<div class="kpi-card"><div class="kpi-val">{val}</div><div class="kpi-lbl">{lbl}</div></div>', unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)

    # Tabs
    t1, t2, t3 = st.tabs(["📈 Overview", "📋 Raw Data", "⬇️ Export"])

    with t1:
        chart_pairs = []

        if has.get("category") and has.get("value"):
            by_cat = df.groupby("category")["value"].sum().reset_index().sort_values("value", ascending=True)
            fig = px.bar(by_cat, x="value", y="category", orientation="h",
                         color="value", color_continuous_scale=["#1d4ed8","#60a5fa"], title="Value by Category")
            fig.update_layout(**CHART_LAYOUT, coloraxis_showscale=False, height=300)
            chart_pairs.append(fig)

        if has.get("region") and has.get("value"):
            by_reg = df.groupby("region")["value"].sum().reset_index()
            fig2 = px.pie(by_reg, names="region", values="value", title="Value by Region",
                          hole=0.45, color_discrete_sequence=COLORS)
            fig2.update_layout(**CHART_LAYOUT, height=300, showlegend=True,
                               legend=dict(bgcolor="rgba(0,0,0,0)", font=dict(color="#94a3b8")))
            fig2.update_traces(textfont_color="white")
            chart_pairs.append(fig2)

        if len(chart_pairs) == 2:
            ca, cb = st.columns(2, gap="medium")
            with ca: st.plotly_chart(chart_pairs[0], use_container_width=True)
            with cb: st.plotly_chart(chart_pairs[1], use_container_width=True)
        elif len(chart_pairs) == 1:
            st.plotly_chart(chart_pairs[0], use_container_width=True)

        if has.get("date") and has.get("value"):
            by_m = df.groupby("month")["value"].sum().reset_index()
            fig3 = go.Figure()
            fig3.add_trace(go.Scatter(
                x=by_m["month"], y=by_m["value"], mode="lines+markers",
                line=dict(color="#3b82f6", width=3), marker=dict(size=7, color="#60a5fa"),
                fill="tozeroy", fillcolor="rgba(59,130,246,0.08)", name="Value",
            ))
            fig3.update_layout(**CHART_LAYOUT, title="Monthly Trend", height=280)
            st.plotly_chart(fig3, use_container_width=True)

        if has.get("status") and has.get("value"):
            by_s = df.groupby("status")["value"].sum().reset_index().sort_values("value", ascending=False)
            fig4 = px.bar(by_s, x="status", y="value", title="Value by Status",
                          color="status", color_discrete_sequence=COLORS)
            fig4.update_layout(**CHART_LAYOUT, height=260, showlegend=False)
            st.plotly_chart(fig4, use_container_width=True)

        if not has.get("value"):
            st.info("Map a **Value** column to see charts.")

    with t2:
        sc2, dlc = st.columns([4,1])
        with sc2:
            q = st.text_input("🔍 Search", placeholder="Filter any column…", label_visibility="collapsed")
        with dlc:
            st.download_button("⬇️ CSV", df.to_csv(index=False).encode(),
                               "filtered_data.csv", "text/csv", use_container_width=True)
        show_df = df
        if q:
            mask = df.apply(lambda r: r.astype(str).str.contains(q, case=False).any(), axis=1)
            show_df = df[mask]
            st.caption(f"{len(show_df):,} matches")
        st.dataframe(show_df, use_container_width=True, height=440)

    with t3:
        st.markdown('<div class="sec-title">Generate Reports</div>', unsafe_allow_html=True)
        ecol, pcol = st.columns(2, gap="large")

        with ecol:
            st.markdown("""
            <div style="background:#1e293b; border-radius:14px; padding:24px;
                 border:1px solid rgba(148,163,184,0.1); margin-bottom:16px;">
              <div style="font-size:2rem;">📊</div>
              <div style="color:#f1f5f9; font-weight:600;">Excel Report</div>
              <div style="color:#64748b; font-size:0.82rem; margin-top:6px;">
                5 sheets: Summary, Raw Data, By Category, By Region, Monthly Trend
              </div>
            </div>""", unsafe_allow_html=True)
            if st.button("Generate Excel", type="primary", use_container_width=True, key="gen_xl"):
                with st.spinner("Building Excel…"):
                    try:
                        sys.path.insert(0, "scripts")
                        from pipeline import compute_summaries_from_std, write_excel_std
                        bc, br, bm, bq, kpi = compute_summaries_from_std(df)
                        os.makedirs("outputs", exist_ok=True)
                        write_excel_std(df, bc, br, bm, bq, kpi, "outputs/report.xlsx")
                        st.success("Excel ready!")
                        with open("outputs/report.xlsx","rb") as f:
                            st.download_button("⬇️ Download Excel", f, "report.xlsx",
                                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                use_container_width=True, key="dl_xl")
                    except Exception as e:
                        st.error(f"Error: {e}")

        with pcol:
            st.markdown("""
            <div style="background:#1e293b; border-radius:14px; padding:24px;
                 border:1px solid rgba(148,163,184,0.1); margin-bottom:16px;">
              <div style="font-size:2rem;">🎞️</div>
              <div style="color:#f1f5f9; font-weight:600;">PowerPoint Report</div>
              <div style="color:#64748b; font-size:0.82rem; margin-top:6px;">
                6 slides: Title, KPI, Category, Region, Trend, Closing
              </div>
            </div>""", unsafe_allow_html=True)
            if st.button("Generate PPT", use_container_width=True, key="gen_ppt"):
                with st.spinner("Building PPT…"):
                    try:
                        sys.path.insert(0, "scripts")
                        from pipeline import compute_summaries_from_std, write_pptx_std
                        bc, br, bm, bq, kpi = compute_summaries_from_std(df)
                        os.makedirs("outputs", exist_ok=True)
                        write_pptx_std(bc, br, bm, bq, kpi, "outputs/report.pptx")
                        st.success("PPT ready!")
                        with open("outputs/report.pptx","rb") as f:
                            st.download_button("⬇️ Download PPT", f, "report.pptx",
                                "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                                use_container_width=True, key="dl_ppt")
                    except Exception as e:
                        st.error(f"Error: {e}")


# ── ROUTER ──────────────────────────────────────────────────────────────────
{"upload": step_upload, "map": step_map, "dashboard": step_dashboard}[st.session_state.step]()
