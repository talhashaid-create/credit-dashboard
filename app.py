# Collection Dashboard (single file)
# Credit Recovery Monitoring — Excel/CSV upload করে auto-calculate করে
import random
from datetime import date, timedelta

import pandas as pd
import plotly.express as px
import streamlit as st

st.set_page_config(page_title="Credit Recovery Dashboard", layout="wide")

TEAL, RED, YELLOW, DARK, GRAY = "#17a398", "#e74c3c", "#f1c40f", "#2c3e50", "#95a5a6"
STATUS_COLORS = {"Recovered": TEAL, "In Progress": RED, "At Risk": YELLOW, "Not Started": GRAY}
STATUS_MAP = {
    "recovered": "Recovered", "completed": "Recovered", "passed": "Recovered", "done": "Recovered",
    "in progress": "In Progress", "active": "In Progress", "ongoing": "In Progress",
    "at risk": "At Risk", "atrisk": "At Risk", "failing": "At Risk",
    "not started": "Not Started", "pending": "Not Started", "new": "Not Started",
}
# অনেক রকম column name চিনবে (আপনার file-এর নাম যাই হোক)
ALIASES = {
    "course": "subject", "class": "subject", "department": "subject", "category": "subject",
    "area": "subject", "collector": "subject", "vehicle": "subject", "model": "subject",
    "level": "grade", "year": "grade",
    "credits": "credits_attempted", "total credits": "credits_attempted", "total": "credits_attempted",
    "credit": "credits_attempted", "amount": "credits_attempted", "invoice": "credits_attempted",
    "invoice amount": "credits_attempted", "total amount": "credits_attempted",
    "credit amount": "credits_attempted", "billing": "credits_attempted", "due": "credits_attempted",
    "earned": "credits_recovered", "credits earned": "credits_recovered", "collected": "credits_recovered",
    "collection": "credits_recovered", "paid": "credits_recovered", "paid amount": "credits_recovered",
    "received": "credits_recovered", "recovery": "credits_recovered", "recovered amount": "credits_recovered",
    "enrolled": "date", "enrolled date": "date", "month": "date", "report date": "date",
    "period": "date", "start date": "date", "due date": "date", "invoice date": "date",
    "last active": "last_activity", "updated": "last_activity", "last updated": "last_activity",
}
OVERDUE_ORDER = ["1 OD", "2 OD", "3 OD", "4 OD", "5 OD", "6 OD", "7 OD", "8+ OD"]
RISK_ORDER = ["Low", "Watch", "High Risk", "Critical"]


def clean(df: pd.DataFrame) -> pd.DataFrame:
    df = df.rename(columns=lambda c: ALIASES.get(str(c).strip().lower(), str(c).strip().lower()))
    for col in ("date", "last_activity"):
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors="coerce")
    if "subject" not in df.columns:
        df["subject"] = "General"
    if "credits_attempted" not in df.columns:
        df["credits_attempted"] = 0
    if "credits_recovered" not in df.columns:
        df["credits_recovered"] = 0
    if "status" in df.columns:
        df["status"] = df["status"].astype(str).str.lower().str.strip().map(STATUS_MAP)
    for col in ("credits_attempted", "credits_recovered"):
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
    df = df[(df["credits_attempted"] > 0) | (df["credits_recovered"] > 0)]
    return df.reset_index(drop=True)


def add_derived(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()

    # OD = number of overdue installments = outstanding credits (attempted - recovered)
    df["od"] = (df["credits_attempted"] - df["credits_recovered"]).round().clip(lower=0).astype(int)

    def bucket(od):
        if od <= 0:
            return "0"
        if od <= 7:
            return f"{od} OD"
        return "8+ OD"

    df["overdue_bucket"] = df["od"].apply(bucket)

    # Risk Level from OD: 0-1 Low, 2-3 Watch, 4 High Risk, 5+ Critical
    def risk(row):
        od = row["od"]
        if od <= 1:
            return "Low"
        if od <= 3:
            return "Watch"
        if od == 4:
            return "High Risk"
        return "Critical"

    df["risk_level"] = df.apply(risk, axis=1)
    return df


def sample_data() -> pd.DataFrame:
    random.seed(42)
    subjects = ["Mathematics", "English", "Science", "Social Studies", "World Language", "Health & PE", "Elective"]
    today = date.today()
    rows = []
    for subj in subjects:
        for grade in [9, 10, 11, 12]:
            for _ in range(3):
                days_ago = random.randint(5, 280)
                attempted = round(random.uniform(10, 50) * 2) / 2
                rate = random.uniform(0.2, 0.9)
                recovered = round(attempted * rate * 2) / 2
                status = ("Recovered" if rate >= 0.85 else "In Progress" if rate >= 0.5
                          else "At Risk" if rate >= 0.3 else "Not Started")
                d = today - timedelta(days=days_ago)
                last = d + timedelta(days=random.randint(0, min(days_ago, 120)))
                rows.append([subj, grade, attempted, recovered, status, d, last])
    return clean(pd.DataFrame(rows, columns=["subject", "grade", "credits_attempted", "credits_recovered",
                                             "status", "date", "last_activity"]))


st.sidebar.title("Credit Recovery")
uploaded = st.sidebar.file_uploader("Upload your Excel / CSV file", type=["xlsx", "xls", "csv"])
detected_cols = []
if uploaded is not None:
    try:
        raw = pd.read_excel(uploaded) if uploaded.name.lower().endswith((".xlsx", ".xls")) else pd.read_csv(uploaded)
        detected_cols = [str(c) for c in raw.columns]
        df = add_derived(clean(raw))
        st.sidebar.success(f"{len(df)} rows loaded")
    except Exception as e:
        st.error(f"Could not read the file: {e}")
        st.stop()
else:
    df = add_derived(sample_data())
    st.sidebar.info("Showing sample data — upload your Excel file to replace it.")

if len(df) == 0:
    st.error("No valid rows found — your file needs credits_attempted / credits_recovered columns.")
    if detected_cols:
        st.info(f"Columns found in your file: {detected_cols}")
    st.stop()

has_status = "status" in df.columns and df["status"].notna().any()

st.title("Credit Recovery Dashboard")

# ── Filters (শুধু Status / Overdue / Risk Level) ────────────────────────────
statuses, overdue, risks = [], [], []
specs = []
if has_status:
    specs.append("status")
specs.append("overdue")
specs.append("risk")

if specs:
    with st.container(border=True):
        col_objs = st.columns(len(specs))
        for col, spec in zip(col_objs, specs):
            with col:
                if spec == "status":
                    statuses = st.multiselect("Status", list(STATUS_COLORS))
                elif spec == "overdue":
                    overdue = st.multiselect("Overdue", OVERDUE_ORDER)
                elif spec == "risk":
                    risks = st.multiselect("Risk Level", RISK_ORDER)


def apply_filters(data):
    v = data
    if statuses:
        v = v[v["status"].isin(statuses)]
    if overdue:
        v = v[v["overdue_bucket"].isin(overdue)]
    if risks:
        v = v[v["risk_level"].isin(risks)]
    return v


view = apply_filters(df)

att = view["credits_attempted"].sum()
rec = view["credits_recovered"].sum()
out = max(0, att - rec)
rate = rec / att if att else 0


def kpi_card(label, value, color):
    return (f'<div style="flex:1;min-width:150px;background:{color};color:#fff;border-radius:8px;'
            f'padding:14px 10px;text-align:center;">'
            f'<div style="font-size:13px;font-weight:600;opacity:.9;">{label}</div>'
            f'<div style="font-size:28px;font-weight:700;line-height:1.2;">{value}</div></div>')


cards = "".join([
    kpi_card("Total Entries", f"{len(view)}", "#ed7d31"),
    kpi_card("Total Credits Attempted", f"{att:.1f}", "#4472c4"),
    kpi_card("Recovery Rate", f"{rate:.0%}", "#2c3e50"),
    kpi_card("Total Credits Recovered", f"{rec:.1f}", "#17a398"),
    kpi_card("Total Credits Outstanding", f"{out:.1f}", "#843c39"),
])
st.markdown(f'<div style="display:flex;gap:12px;flex-wrap:wrap;margin-bottom:12px;">{cards}</div>',
            unsafe_allow_html=True)

if len(view) == 0:
    st.info("No rows match the current filters.")
    st.stop()


def style(fig, h=300):
    fig.update_layout(height=h, template="plotly_white", margin=dict(t=10, b=30, l=10, r=10))
    return fig


chart_specs = ["grouped", "pie"]
if df["grade"].notna().any():
    chart_specs.append("grade")
chart_specs.append("overdue")
chart_specs.append("risk")

cols = st.columns(len(chart_specs))
for col, spec in zip(cols, chart_specs):
    with col:
        if spec == "grouped":
            st.subheader("Outstanding vs Recovered by Subject")
            g = (view.groupby("subject")
                 .agg(attempted=("credits_attempted", "sum"), recovered=("credits_recovered", "sum"))
                 .reset_index())
            g["outstanding"] = (g["attempted"] - g["recovered"]).clip(lower=0)
            g = g.sort_values("attempted", ascending=False)
            fig = px.bar(g, x=["outstanding", "recovered"], y="subject", orientation="h", barmode="group",
                         color_discrete_map={"outstanding": DARK, "recovered": YELLOW},
                         labels={"value": "credits", "variable": ""})
            st.plotly_chart(style(fig), use_container_width=True)
        elif spec == "pie":
            st.subheader("Credits Recovered by Subject")
            try:
                g = view.groupby("subject")["credits_recovered"].sum().reset_index()
                g["credits_recovered"] = pd.to_numeric(g["credits_recovered"], errors="coerce").fillna(0)
                g = g[g["credits_recovered"] > 0].copy()
                if len(g) > 0 and g["credits_recovered"].sum() > 0:
                    fig = px.pie(g, names="subject", values="credits_recovered", textinfo="percent")
                    st.plotly_chart(style(fig), use_container_width=True)
                else:
                    st.info("No recovered credits to show.")
            except Exception as e:
                st.warning(f"Could not render pie chart: {e}")
        elif spec == "grade":
            st.subheader("Credits Recovered by Grade")
            v = view.copy()
            v["grade_label"] = "Grade " + pd.to_numeric(v["grade"], errors="coerce").astype("Int64").astype(str)
            g = v.groupby("grade_label")["credits_recovered"].sum().sort_values().reset_index()
            fig = px.bar(g, x="credits_recovered", y="grade_label", orientation="h",
                         color_discrete_sequence=[DARK], text="credits_recovered")
            fig.update_layout(showlegend=False)
            st.plotly_chart(style(fig), use_container_width=True)
        elif spec == "overdue":
            st.subheader("Number of Overdue Parties")
            try:
                g = view[view["overdue_bucket"] != "0"]["overdue_bucket"].value_counts().reset_index()
                g.columns = ["bucket", "count"]
                g["bucket"] = pd.Categorical(g["bucket"], categories=OVERDUE_ORDER, ordered=True)
                g = g.dropna(subset=["bucket"]).sort_values("bucket")
                if len(g) > 0:
                    fig = px.pie(g, names="bucket", values="count", hole=0.6, textinfo="percent",
                                 color="bucket",
                                 color_discrete_map={"1 OD": TEAL, "2 OD": "#2ecc71", "3 OD": YELLOW, "4 OD": "#e67e22",
                                                     "5 OD": RED, "6 OD": "#c0392b", "7 OD": "#8e44ad", "8+ OD": DARK})
                    fig.add_annotation(text=str(int(g["count"].sum())), x=0.5, y=0.5, xref="paper", yref="paper",
                                       showarrow=False, font_size=18)
                    st.plotly_chart(style(fig), use_container_width=True)
                else:
                    st.info("No overdue parties.")
            except Exception as e:
                st.warning(f"Could not render overdue chart: {e}")
        elif spec == "risk":
            st.subheader("Entries by Risk Level")
            g = view["risk_level"].value_counts().reset_index()
            g.columns = ["level", "count"]
            g["level"] = pd.Categorical(g["level"], categories=RISK_ORDER, ordered=True)
            g = g.sort_values("level")
            fig = px.bar(g, x="level", y="count", color_discrete_sequence=[DARK], text="count")
            fig.update_layout(showlegend=False)
            st.plotly_chart(style(fig), use_container_width=True)

st.subheader("Recovery % by Subject")
g = (view.groupby("subject")
     .agg(attempted=("credits_attempted", "sum"), recovered=("credits_recovered", "sum"))
     .reset_index())
g["Recovery %"] = (g["recovered"] / g["attempted"] * 100).round(2)
total_att, total_rec = g["attempted"].sum(), g["recovered"].sum()
total_row = pd.DataFrame([{"subject": "Total", "attempted": total_att, "recovered": total_rec,
                           "Recovery %": round(total_rec / total_att * 100, 2) if total_att else 0}])
g = pd.concat([g, total_row], ignore_index=True)
st.dataframe(g[["subject", "attempted", "recovered", "Recovery %"]], use_container_width=True, hide_index=True)
