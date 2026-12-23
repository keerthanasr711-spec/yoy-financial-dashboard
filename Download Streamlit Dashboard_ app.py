import io
import re
import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st

st.set_page_config(page_title="YoY Dashboard", layout="wide")
YEARS = list(range(2021, 2027))
NEEDED = ["Account", "Opportunity ID", "Win/Loss Year", "Region", "BA", "TCV (m$)", "EBIT"] + [f"Rev {y}" for y in YEARS]

@st.cache_data
def read_book(content):
    book = pd.ExcelFile(io.BytesIO(content))
    matches = []
    for sheet in book.sheet_names:
        for header in (1, 0):
            df = pd.read_excel(book, sheet_name=sheet, header=header)
            df.columns = [str(c).strip() for c in df.columns]
            score = sum(c in df.columns for c in NEEDED)
            if score >= 5:
                matches.append((score, sheet, header, df))
    return sorted(matches, key=lambda x: x[0], reverse=True)

def transform(df):
    d = df.copy().dropna(how="all")
    for col in ["Account", "Region", "BA", "Opportunity", "Sales", "Sales Phase", "New Business Vertical 2"]:
        if col not in d:
            d[col] = "Unassigned"
        d[col] = d[col].astype("string").fillna("Unassigned").str.strip().replace("", "Unassigned")
    d["Region"] = d["Region"].replace({"APAC": "SE"})
    d["Opportunity ID"] = d["Opportunity ID"].astype("string").fillna("").str.strip().str.replace(r"\.0$", "", regex=True)
    missing = d["Opportunity ID"].eq("")
    d.loc[missing, "Opportunity ID"] = [f"Missing-{i}" for i in d.index[missing]]
    for col in ["TCV (m$)", "EBIT"] + [f"Rev {y}" for y in YEARS]:
        d[col] = pd.to_numeric(d[col], errors="coerce").fillna(0)
    status = d["Win/Loss Year"].astype("string").fillna("")
    won = status.map(lambda x: set(int(v) for v in re.findall(r"Won\s+(20\d{2})", str(x))))
    pieces = []
    for year in YEARS:
        f = d[["Account", "Opportunity ID", "Opportunity", "Sales", "Sales Phase", "Region", "BA", "New Business Vertical 2"]].copy()
        f["Year"] = year
        f["Revenue (m$)"] = d[f"Rev {year}"]
        f["Won"] = won.map(lambda ys: year in ys)
        f["TCV (m$)"] = d["TCV (m$)"].where(f["Won"], 0)
        f["Weighted EBIT"] = f["TCV (m$)"] * d["EBIT"]
        pieces.append(f)
    return pd.concat(pieces, ignore_index=True)

def group(f, columns):
    a = f.groupby(columns, as_index=False).agg(TCV=("TCV (m$)", "sum"), Revenue=("Revenue (m$)", "sum"), Weighted=("Weighted EBIT", "sum"), Opportunities=("Opportunity ID", "nunique"))
    a["EBIT %"] = np.where(a.TCV.ne(0), a.Weighted / a.TCV * 100, np.nan)
    return a.drop(columns="Weighted").rename(columns={"TCV": "TCV (m$)", "Revenue": "Revenue (m$)"})

def chart(f, x, y, color=None):
    fig = px.bar(f, x=x, y=y, color=color, color_discrete_sequence=["#2563eb", "#16a34a", "#f97316", "#7c3aed"])
    fig.update_layout(template="plotly_white", height=420, margin=dict(t=30, b=20))
    st.plotly_chart(fig, use_container_width=True)

def excel_button(f, filename):
    b = io.BytesIO()
    with pd.ExcelWriter(b, engine="openpyxl") as w:
        f.to_excel(w, sheet_name="Dashboard Data", index=False)
    st.download_button("Download Excel", b.getvalue(), filename, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

st.title("YoY Financial Dashboard")
st.caption("Upload an Excel file to explore year-wise, region-wise, BA-wise, TCV, Revenue and EBIT performance.")
upload = st.file_uploader("Upload Excel (.xlsx)", type="xlsx")
if upload is None:
    st.info("Upload a workbook containing the YoY Consolidated columns to generate the dashboard.")
    st.stop()
try:
    options = read_book(upload.getvalue())
    if not options:
        st.error("No matching worksheet found. Check your Excel column headers.")
        st.stop()
    idx = st.selectbox("Worksheet", range(len(options)), format_func=lambda i: f"{options[i][1]} (header row {options[i][2]+1})")
    raw = options[idx][3]
    absent = [c for c in NEEDED if c not in raw]
    if absent:
        st.error("Missing columns: " + ", ".join(absent))
        st.stop()
    data = transform(raw)
except Exception as e:
    st.error(f"Cannot process Excel: {e}")
    st.stop()

st.sidebar.header("Dashboard filters")
years = st.sidebar.multiselect("Year", YEARS, default=YEARS)
regions = st.sidebar.multiselect("Region", sorted(data.Region.unique()), default=sorted(data.Region.unique()))
bas = st.sidebar.multiselect("BA", sorted(data.BA.unique()), default=sorted(data.BA.unique()))
verticals = st.sidebar.multiselect("Business Vertical", sorted(data["New Business Vertical 2"].unique()), default=sorted(data["New Business Vertical 2"].unique()))
f = data[data.Year.isin(years) & data.Region.isin(regions) & data.BA.isin(bas) & data["New Business Vertical 2"].isin(verticals)]
if f.empty:
    st.warning("No rows match the selected filters.")
    st.stop()
t = f["TCV (m$)"].sum()
r = f["Revenue (m$)"].sum()
e = f["Weighted EBIT"].sum() / t * 100 if t else np.nan
k = st.columns(4)
k[0].metric("Won TCV (m$)", f"{t:,.2f}")
k[1].metric("Revenue (m$)", f"{r:,.2f}")
k[2].metric("Weighted EBIT %", f"{e:.2f}%" if np.isfinite(e) else "N/A")
k[3].metric("Won Opportunities", f[f.Won]["Opportunity ID"].nunique())

pages = st.tabs(["Year-wise", "Region-wise", "BA-wise", "TCV / Revenue / EBIT", "Vertical-wise", "Opportunities", "Downloads"])
metrics = ["TCV (m$)", "Revenue (m$)", "EBIT %"]
with pages[0]:
    a = group(f, ["Year"])
    st.dataframe(a, hide_index=True, use_container_width=True)
    m = st.selectbox("Measure", metrics, key="year")
    chart(a, "Year", m)
with pages[1]:
    a = group(f, ["Region"])
    m = st.selectbox("Measure", metrics, key="region")
    chart(a, "Region", m)
    st.dataframe(a, hide_index=True, use_container_width=True)
    chart(group(f, ["Year", "Region"]), "Year", m, "Region")
with pages[2]:
    a = group(f, ["BA"])
    m = st.selectbox("Measure", metrics, key="ba")
    chart(a, "BA", m)
    st.dataframe(a, hide_index=True, use_container_width=True)
    chart(group(f, ["Year", "BA"]), "Year", m, "BA")
with pages[3]:
    a = group(f, ["Year"])
    for m in metrics:
        st.subheader(m + " by year")
        chart(a, "Year", m)
with pages[4]:
    st.caption("Uses New Business Vertical 2 in the uploaded sheet, not the separate historical master-based Vertical tab.")
    a = group(f, ["New Business Vertical 2"])
    m = st.selectbox("Measure", metrics, key="vertical")
    chart(a, "New Business Vertical 2", m)
    st.dataframe(a, hide_index=True, use_container_width=True)
with pages[5]:
    q = st.text_input("Search Account / Opportunity ID")
    details = f if not q else f[f.Account.str.contains(q, case=False, regex=False, na=False) | f["Opportunity ID"].str.contains(q, case=False, regex=False, na=False)]
    st.dataframe(details.drop(columns="Weighted EBIT"), hide_index=True, use_container_width=True)
    excel_button(details.drop(columns="Weighted EBIT"), "filtered_opportunities.xlsx")
with pages[6]:
    excel_button(group(f, ["Year"]), "yoy_dashboard_summary.xlsx")
    st.info("Won TCV uses the Win/Loss Year field. Revenue uses each Rev YYYY column. EBIT % is TCV-weighted. Source rows must be consolidated; duplicate rows can inflate totals. This app does not forecast 2027.")
    st.warning("A public app has no salesperson-specific access control. Do not upload confidential business data without company approval and appropriate authentication.")
