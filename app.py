import streamlit as st
from cleaner import load, clean, export, kind

st.set_page_config(page_title="Data Cleaner", layout="wide")
st.title("Excel Data Cleaner + Dashboard")
files = st.file_uploader("Excel, CSV ya PDF (ek ya zyada)", type=["xlsx", "csv", "pdf"], accept_multiple_files=True)
if files:
    raw, problems = load(files)
    for p in problems:
        st.warning(p)
    if raw.empty:
        st.stop()
    good, bad, dup, log = clean(raw)
    a, b, c = st.columns(3)
    a.metric("Saaf rows", len(good)); b.metric("Errors", len(bad)); c.metric("Duplicates", len(dup))
    view = good
    st.sidebar.header("Filters")
    for col in good.columns:
        if kind(col) == "date" and len(good):
            lo, hi = good[col].min().date(), good[col].max().date()
            r = st.sidebar.date_input(col, (lo, hi), min_value=lo, max_value=hi)
            if len(r) == 2:
                view = view[view[col].dt.date.between(*r)]
        elif kind(col) == "amount" and len(good) and good[col].min() < good[col].max():
            r = st.sidebar.slider(col, float(good[col].min()), float(good[col].max()),
                                  (float(good[col].min()), float(good[col].max())))
            view = view[view[col].between(*r)]
        elif 1 < good[col].nunique() <= 100:
            pick = st.sidebar.multiselect(col, sorted(good[col].astype(str).unique()))
            if pick:
                view = view[view[col].astype(str).isin(pick)]
    st.caption(f"Filter ke baad {len(view)} rows. Excel me yahi rows jayengi.")
    st.dataframe(view.head(500))
    if st.button("Excel report banayein"):
        st.download_button("Download", export(view, bad, dup, log), "clean_report.xlsx")
