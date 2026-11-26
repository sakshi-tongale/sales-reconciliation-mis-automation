"""Sales vs Finance Reconciliation & MIS - run with:  streamlit run app.py"""
from io import BytesIO
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

import recon_core as core
from report import build_report

st.set_page_config(page_title="Reconciliation & MIS", page_icon="🧾", layout="wide")
DATA = Path(__file__).parent / "data"

st.title("🧾 Sales vs Finance Reconciliation & MIS Automation")
st.caption("Upload two files, or use the sample data. The tool validates, reconciles and builds the MIS report.")

c1, c2 = st.columns(2)
up_s = c1.file_uploader("Sales system extract (CSV)", type="csv")
up_f = c2.file_uploader("Finance ledger (CSV)", type="csv")
try:
    sales = pd.read_csv(up_s) if up_s else pd.read_csv(DATA / "sales_system.csv")
    fin = pd.read_csv(up_f) if up_f else pd.read_csv(DATA / "finance_ledger.csv")
    res = core.run_all(sales, fin)
except Exception as e:  # shows a friendly message for wrong files / missing columns
    st.error(f"Could not process the files: {e}")
    st.stop()
if not (up_s and up_f):
    st.info("Showing sample data. Upload both files to analyse your own.")

recon, exc, clean = res["recon"], res["exceptions"], res["clean"]
matched = int((recon.status == "Matched").sum())
k = st.columns(5)
k[0].metric("Orders compared", len(recon))
k[1].metric("Match rate", f"{matched / max(len(recon), 1) * 100:.1f}%")
k[2].metric("Net variance (Rs)", f"{recon.difference.sum():,.0f}")
k[3].metric("Exceptions", len(exc))
k[4].metric("High severity", int((exc.severity == "High").sum()))

t1, t2, t3, t4 = st.tabs(["Exceptions", "Reconciliation", "MIS charts", "Download report"])
with t1:
    sev = st.multiselect("Severity", ["High", "Medium", "Low"], default=["High", "Medium", "Low"])
    kinds = st.multiselect("Issue type", sorted(exc.issue_type.unique()))
    view = exc[exc.severity.isin(sev)]
    if kinds:
        view = view[view.issue_type.isin(kinds)]
    st.dataframe(view, hide_index=True, width="stretch")
    st.plotly_chart(px.bar(exc.issue_type.value_counts().reset_index(), x="count", y="issue_type",
                           orientation="h", title="Exceptions by type").update_layout(yaxis_title=""),
                    width="stretch")
with t2:
    st.write(recon.status.value_counts().rename("orders").to_frame().T)
    pick = st.multiselect("Status", sorted(recon.status.unique()), default=["Amount Mismatch", "Missing in Finance", "Missing in Sales"])
    st.dataframe(recon[recon.status.isin(pick)] if pick else recon, hide_index=True, width="stretch")
with t3:
    monthly = clean.groupby("month").amount.sum().reset_index()
    a, b = st.columns(2)
    a.plotly_chart(px.bar(monthly, x="month", y="amount", title="Monthly revenue (clean data)"), width="stretch")
    reg = clean.groupby("region").amount.sum().reset_index()
    b.plotly_chart(px.pie(reg, names="region", values="amount", hole=0.45, title="Revenue by region"), width="stretch")
    top = clean.groupby("customer").amount.sum().nlargest(10).reset_index().sort_values("amount")
    st.plotly_chart(px.bar(top, x="amount", y="customer", orientation="h", title="Top 10 customers"), width="stretch")
with t4:
    buf = BytesIO()
    build_report(res, buf)
    st.write("The workbook has live formulas, charts and an Exceptions sheet with Owner/Status columns.")
    st.download_button("⬇️ Download Excel MIS report", buf.getvalue(), file_name="MIS_Reconciliation_Report.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
