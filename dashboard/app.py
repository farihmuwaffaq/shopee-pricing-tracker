"""Streamlit dashboard for NPD pricing analytics (local demo, synthetic data).

Run: streamlit run dashboard/app.py
"""
from __future__ import annotations

import sys
from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "analytics"))
import pricing_analytics as pa  # noqa: E402

st.set_page_config(page_title="FM/ NPD Pricing Analytics", layout="wide")

# FM/ tokens (silver-white canvas, graphite ink, emerald signal)
st.markdown("""
<style>
:root { --canvas:#f2f4f3; --paper:#fbfcfb; --ink:#101714; --soft:#46514c; --muted:#6e7974;
        --signal:#0d6b48; --signal-deep:#064832; --wash:#dcece5; --line:rgba(16,23,20,.09); }
.stApp { background: var(--canvas); color: var(--ink); }
h1, h2, h3 { font-family: 'Geist', 'Segoe UI', sans-serif; color: var(--ink); letter-spacing: -0.02em; }
div[data-testid="stMetric"] { background: var(--paper); border: 1px solid var(--line); border-radius: 14px; padding: 14px 18px; }
div[data-testid="stMetricLabel"] { color: var(--muted); font-family: 'Geist Mono', monospace; font-size: 12px; }
div[data-testid="stMetricValue"] { color: var(--ink); }
section[data-testid="stSidebar"] { background: var(--paper); border-right: 1px solid var(--line); }
.fm-kicker { font-family: 'Geist Mono', monospace; font-size: 12px; color: var(--signal); letter-spacing: .12em; text-transform: uppercase; }
.fm-sub { color: var(--soft); margin-top: -8px; }
</style>
""", unsafe_allow_html=True)

DATA = ROOT / "data"
res = pa.run_all(DATA / "npd_daily_demo.csv", DATA / "tracking_product_demo.csv")
latest, gaps, srp, anomalies, missing, summary = (res[k] for k in
    ["latest", "gaps", "srp_compliance", "anomalies", "missing", "channel_summary"])

st.markdown('<div class="fm-kicker">FM / 03 / PRICING INTELLIGENCE</div>', unsafe_allow_html=True)
st.title("NPD Pricing Analytics")
st.markdown('<div class="fm-sub">Online vs offline price gaps, SRP compliance, anomaly detection. Synthetic demo data.</div>', unsafe_allow_html=True)

c1, c2, c3, c4 = st.columns(4)
c1.metric("Tracked SKUs", latest["SKU"].nunique())
c2.metric("Channels", latest["Channel"].nunique())
c3.metric("Avg gap vs Shopee", f"{summary['mean_gap_pct'].mean()*100:+.1f}%")
c4.metric("Anomalies flagged", len(anomalies))

st.subheader("Channel summary: price gap vs Shopee")
fig = px.bar(summary.sort_values("mean_gap_pct"), x="Channel", y="mean_gap_pct", color="Channel",
             color_discrete_sequence=["#0d6b48", "#285573", "#8d601c", "#46514c"],
             labels={"mean_gap_pct": "Mean gap vs Shopee", "Channel": ""})
fig.update_layout(showlegend=False, plot_bgcolor="#fbfcfb", paper_bgcolor="#fbfcfb",
                  font=dict(color="#101714"), yaxis_tickformat=".0%", margin=dict(t=20, b=20))
fig.update_yaxes(gridcolor="rgba(16,23,20,.08)")
st.plotly_chart(fig, use_container_width=True)

col_a, col_b = st.columns([1.3, 1])
with col_a:
    st.subheader("SRP compliance by SKU")
    piv = srp.pivot_table(index="SKU", columns="channel", values="deviation_pct", aggfunc="mean")
    heat = go.Figure(go.Heatmap(z=piv.values, x=piv.columns, y=piv.index, zmid=0, zmin=-0.3, zmax=0.3,
                                colorscale=[[0, "#8d601c"], [0.5, "#fbfcfb"], [1, "#0d6b48"]],
                                text=[[f"{v*100:+.1f}%" for v in row] for row in piv.values],
                                texttemplate="%{text}", colorbar=dict(title="dev vs SRP")))
    heat.update_layout(plot_bgcolor="#fbfcfb", paper_bgcolor="#fbfcfb", font=dict(color="#101714"),
                       height=520, margin=dict(t=20, b=20))
    st.plotly_chart(heat, use_container_width=True)
with col_b:
    st.subheader("Anomalies")
    if len(anomalies):
        st.dataframe(anomalies[["SKU", "Channel", "shopee_price", "price", "gap_pct", "anomaly"]]
                     .style.format({"gap_pct": "{:+.1%}", "shopee_price": "{:,.0f}", "price": "{:,.0f}"}),
                     use_container_width=True, hide_index=True)
    else:
        st.info("No anomalies flagged in current snapshot.")
    st.subheader("SRP status mix")
    mix = srp["status"].value_counts().reset_index()
    pie = px.pie(mix, names="status", values="count", hole=0.55,
                 color="status", color_discrete_map={"below": "#8d601c", "within": "#0d6b48", "above": "#285573"})
    pie.update_layout(plot_bgcolor="#fbfcfb", paper_bgcolor="#fbfcfb", font=dict(color="#101714"), height=280, margin=dict(t=10, b=10))
    st.plotly_chart(pie, use_container_width=True)

st.subheader("Latest price matrix")
piv2 = latest.pivot_table(index=["SKU"], columns="Channel", values="price", aggfunc="last")
st.dataframe(piv2.style.format("{:,.0f}"), use_container_width=True)
