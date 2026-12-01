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
ALIASES = {
    "course": "subject", "class": "subject", "department": "subject", "category": "subject",
    "level": "grade", "year": "grade",
    "credits": "credits_attempted", "total credits": "credits_attempted", "total": "credits_attempted",
    "earned": "credits_recovered", "credits earned": "credits_recovered", "collected": "credits_recovered",
    "enrolled": "date", "enrolled date": "date", "month": "date", "report date": "date",
    "period": "date", "start date": "date",
    "last active": "last_activity", "updated": "last_activity", "last updated": "last_activity",
}
AGING_ORDER = ["Current", "1–30", "31–60", "61–90", "90+"]
RISK_ORDER = ["Low", "Medium", "Critical", "High"]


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
    now = pd.Timestamp.today()
    if "date" in df.columns:
        ref = df["last_activity"].fillna(df["date"]) if "last_activity" in df.columns else df["date"]
        df["idle_days"] = (now - ref).dt.days.fillna(0).clip(lower=0)
    else:
        df["idle_days"] = 0

    def bucket(d):
        if d <= 0:
            return "Current"
        if d <= 30:
            return "1–30"
        if d <= 60:
            return "31–60"
        if d <= 90:
            return "61–90"
        return "90+"

    df["aging_bucket"] = df["idle_days"].apply(bucket)

    def risk(row):
        if row.get("status") == "Recovered":
            return "Low"
        d = row["idle_days"]
        if d > 60:
            return "High"
        if row.get("status") == "At Risk" or d > 30:
            return "Critical"
        if row.get("status") == "In Progress" or d > 14:
            return "Medium"
        return "Low"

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
if uploaded is not None:
    try:
        raw = pd.read_excel(uploaded) if uploaded.name.lower().endswith((".xlsx", ".xls")) else pd.read_csv(uploaded)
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
    st.stop()

has_dates = "date" in df.columns and df["date"].notna().any()
has_status = "status" in df.columns and df["status"].notna().any()

st.title("Credit Recovery Dashboard")

today = date.today()
lo = df["date"].min().date() if has_dates else today - timedelta(days=365)

kpi_slot = st.empty()

specs = []
if has_dates:
    specs.append("date")
specs.append("subject")
if df["grade"].notna().any():
    specs.append("grade")
if has_status:
    specs.append("status")
if has_dates:
    specs.append("aging")
if has_status or has_dates:
    specs.append("risk")

with st.container(border=True):
    col_objs = st.columns(len(specs))
    widgets = {}
    for col, spec in zip(col_objs, specs):
        with col:
            if spec == "date":
                widgets["window"] = st.date_input("Date window",
                                                  value=(today - timedelta(days=90), today),
                                                  min_value=lo, max_value=today)
            elif spec == "subject":
                widgets["subjects"] = st.multiselect("Subject", sorted(df["subject"].dropna().unique()))
            elif spec == "grade":
                widgets["grades"] = st.multiselect("Grade", sorted(df["grade"].dropna().unique()))
            elif spec == "status":
                widgets["statuses"] = st.multiselect("Status", list(STATUS_COLORS))
            elif spec == "aging":
                widgets["aging"] = st.multiselect("Aging Bucket", AGING_ORDER)
            elif spec == "risk":
                widgets["risks"] = st.multiselect("Risk Level", RISK_ORDER)

window = widgets.get("window")
subjects = widgets.get("subjects", [])
grades = widgets.get("grades", [])
statuses = widgets.get("statuses", [])
aging = widgets.get("aging", [])
risks = widgets.get("risks", [])


def apply_filters(data):
    v = data
    if window:
        start, end = (window[0], window[1]) if len(window) == 2 else (window[0], window[0])
        v = v[(v["date"] >= pd.Timestamp(start)) & (v["date"] < pd.Timestamp(end) + pd.Timedelta(days=1))]
    if subjects:
        v = v[v["subject"].isin(subjects)]
    if grades:
        v = v[v["grade"].isin(grades)]
    if statuses:
        v = v[v["status"].isin(statuses)]
    if aging:
        v = v[v["aging_bucket"].isin(aging)]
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
with kpi_slot.container():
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
if has_dates:
    chart_specs.append("aging")
if has_status or has_dates:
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
            g = view.groupby("subject")["credits_recovered"].sum().reset_index()
            fig = px.pie(g, names="subject", values="credits_recovered", textinfo="percent")
            st.plotly_chart(style(fig), use_container_width=True)
        elif spec == "grade":
            st.subheader("Credits Recovered by Grade")
            v = view.copy()
            v["grade_label"] = "Grade " + pd.to_numeric(v["grade"], errors="coerce").astype("Int64").astype(str)
            g = v.groupby("grade_label")["credits_recovered"].sum().sort_values().reset_index()
            fig = px.bar(g, x="credits_recovered", y="grade_label", orientation="h",
                         color_discrete_sequence=[DARK], text="credits_recovered")
            fig.update_layout(showlegend=False)
            st.plotly_chart(style(fig), use_container_width=True)
        elif spec == "aging":
            st.subheader("Credits by Aging Bucket")
            g = view.groupby("aging_bucket")["credits_attempted"].sum().reset_index()
            g.columns = ["bucket", "credits"]
            g["bucket"] = pd.Categorical(g["bucket"], categories=AGING_ORDER, ordered=True)
            g = g.sort_values("bucket")
            fig = px.pie(g, names="bucket", values="credits", hole=0.6, textinfo="percent",
                         color="bucket",
                         color_discrete_map={"Current": TEAL, "1–30": YELLOW, "31–60": "#e67e22",
                                             "61–90": RED, "90+": "#c00000"})
            fig.add_annotation(text=f"{g['credits'].sum():.0f}", x=0.5, y=0.5, xref="paper", yref="paper",
                               showarrow=False, font_size=18)
            st.plotly_chart(style(fig), use_container_width=True)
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
