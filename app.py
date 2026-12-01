import random
from datetime import date, timedelta

import pandas as pd
import plotly.express as px
import streamlit as st

st.set_page_config(page_title="Credit Recovery Dashboard", layout="wide")

# ── Colors (match the reference dashboard) ────────────────────────────────
TEAL, RED, YELLOW, DARK, GRAY = "#17a398", "#e74c3c", "#f1c40f", "#2c3e50", "#95a5a6"
STATUS_COLORS = {"Recovered": TEAL, "In Progress": RED, "At Risk": YELLOW, "Not Started": GRAY}
STATUS_MAP = {
    "recovered": "Recovered", "completed": "Recovered", "passed": "Recovered", "done": "Recovered",
    "in progress": "In Progress", "active": "In Progress", "ongoing": "In Progress",
    "at risk": "At Risk", "atrisk": "At Risk", "failing": "At Risk",
    "not started": "Not Started", "pending": "Not Started", "new": "Not Started",
}
ALIASES = {
    "name": "student", "student name": "student",
    "course": "subject", "class": "subject",
    "credits": "credits_attempted", "credits earned": "credits_recovered",
    "enrollment date": "enrolled", "start date": "enrolled",
    "completion date": "completion_date", "completed date": "completion_date",
    "last active": "last_activity",
}

# ── KPI cards styled like the reference (teal header + dark value) ────────
st.markdown("""
<style>
[data-testid="stMetric"] { background:#2c3e50; border-radius:10px; padding:0 0 12px 0; border:1px solid #2c3e50; }
[data-testid="stMetricLabel"] { background:#17a398; color:#fff !important; padding:10px; width:100%; text-align:center; border-radius:10px 10px 0 0; font-weight:600; }
[data-testid="stMetricValue"] { color:#fff !important; text-align:center; padding-top:12px; }
[data-testid="stMetricDelta"] { justify-content:center; }
.block-container { padding-top:2rem; }
</style>
""", unsafe_allow_html=True)


# ── Data ────────────────────────────────────────────────────────────────────
def clean(df: pd.DataFrame) -> pd.DataFrame:
    df = df.rename(columns=lambda c: ALIASES.get(str(c).strip().lower(), str(c).strip().lower()))
    for col in ("enrolled", "completion_date", "last_activity"):
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors="coerce")
    if "enrolled" not in df.columns:
        df["enrolled"] = pd.Timestamp.today()
    if "subject" not in df.columns:
        df["subject"] = "General"
    if "credits_attempted" not in df.columns:
        df["credits_attempted"] = 0.5
    if "status" not in df.columns:
        df["status"] = "In Progress"
    if "grade" not in df.columns:
        df["grade"] = pd.NA
    df["status"] = df["status"].astype(str).str.lower().str.strip().map(STATUS_MAP).fillna("In Progress")
    if "credits_recovered" not in df.columns:
        df["credits_recovered"] = df["credits_attempted"].where(df["status"] == "Recovered", 0)
    for col in ("credits_attempted", "credits_recovered"):
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
    return df


def sample_data() -> pd.DataFrame:
    random.seed(42)
    first = ["Ava", "Liam", "Maya", "Noah", "Zoe", "Ethan", "Ivy", "Lucas", "Nina", "Owen", "Ruby", "Caleb",
             "Elena", "Marcus", "Priya", "Jonah", "Tessa", "Diego", "Amara", "Felix", "Lena", "Omar",
             "Sage", "Victor", "Nadia", "Miles", "Rosa", "Ezra", "Chloe", "Andre", "Iris", "Theo",
             "Leila", "Grant", "Skye", "Ruben"]
    last = ["Ellis", "Vargas", "Chen", "Okafor", "Bennett", "Ramirez", "Kowalski", "Hayes", "Nakamura",
            "Boyd", "Ferreira", "Lund", "Achebe", "Marsh", "Delgado", "Novak", "Reyes", "Strand",
            "Whitfield", "Osei", "Kaur", "Bellamy", "Tran", "Calloway", "Ibarra", "Moss", "Petrov",
            "Quinn", "Salas", "Toland", "Ueda", "Vance", "Winters", "Xiong", "Yoder", "Zamora"]
    subjects = ["Mathematics", "English", "Science", "Social Studies", "World Language", "Health & PE", "Elective"]
    weights = [0.24, 0.22, 0.16, 0.14, 0.08, 0.08, 0.08]
    today = date.today()
    rows = []
    for _ in range(150):
        subj = random.choices(subjects, weights)[0]
        grade = random.choices([9, 10, 11, 12], [0.2, 0.28, 0.3, 0.22])[0]
        enrolled = today - timedelta(days=random.randint(3, 290))
        attempted = random.choice([0.5, 0.5, 1.0])
        r = random.random()
        if r < 0.42:
            status = "Recovered"
            completed = enrolled + timedelta(days=random.randint(20, 110))
            recovered, last_act = attempted, completed
        elif r < 0.72:
            status = "In Progress"
            completed = None
            recovered = attempted * 0.5 if random.random() < 0.6 else 0
            last_act = today - timedelta(days=random.randint(0, 18))
        elif r < 0.9:
            status = "At Risk"
            completed = None
            recovered = attempted * 0.5 if random.random() < 0.3 else 0
            last_act = today - timedelta(days=random.randint(5, 60))
        else:
            status = "Not Started"
            completed = None
            recovered, last_act = 0, today - timedelta(days=random.randint(10, 70))
        rows.append([f"{random.choice(first)} {random.choice(last)}", subj, grade, attempted,
                     recovered, status, enrolled, completed, last_act])
    return clean(pd.DataFrame(rows, columns=["student", "subject", "grade", "credits_attempted",
                                             "credits_recovered", "status", "enrolled",
                                             "completion_date", "last_activity"]))


st.sidebar.title("Credit Recovery")
uploaded = st.sidebar.file_uploader("Upload your students CSV", type=["csv"])
if uploaded is not None:
    df = clean(pd.read_csv(uploaded))
    st.sidebar.success(f"{len(df)} records loaded")
else:
    df = sample_data()
    st.sidebar.info("Showing sample data — upload your CSV to replace it.")

if "student" not in df.columns:
    st.error('CSV needs a "student" (or "name") column.')
    st.stop()

st.title("Credit Recovery Dashboard")

# ── Filters (slicer-style) ──────────────────────────────────────────────────
today = date.today()
lo = df["enrolled"].min().date() if df["enrolled"].notna().any() else today - timedelta(days=365)

kpi_slot = st.empty()  # KPIs render above the filters, like the reference

with st.container(border=True):
    c1, c2, c3, c4 = st.columns([1.5, 1.2, 1.2, 1])
    with c1:
        window = st.date_input("Enrollment window",
                               value=(today - timedelta(days=90), today),
                               min_value=lo, max_value=today)
    with c2:
        subjects = st.multiselect("Subject", sorted(df["subject"].dropna().unique()))
    with c3:
        statuses = st.multiselect("Status", list(STATUS_COLORS))
    with c4:
        grades = st.multiselect("Grade", sorted(df["grade"].dropna().unique()))

start, end = (window[0], window[1]) if len(window) == 2 else (window[0], window[0])
days = (end - start).days + 1


def apply_filters(data, a, b):
    v = data[(data["enrolled"] >= pd.Timestamp(a)) & (data["enrolled"] < pd.Timestamp(b) + pd.Timedelta(days=1))]
    if subjects:
        v = v[v["subject"].isin(subjects)]
    if statuses:
        v = v[v["status"].isin(statuses)]
    if grades:
        v = v[v["grade"].isin(grades)]
    return v


view = apply_filters(df, start, end)
prev = apply_filters(df, start - timedelta(days=days), start - timedelta(days=1))

# ── KPI cards ───────────────────────────────────────────────────────────────
def pct_change(c, p):
    return None if p == 0 else f"{(c - p) / p * 100:+.1f}%"


att, att_p = view["credits_attempted"].sum(), prev["credits_attempted"].sum()
rec, rec_p = view["credits_recovered"].sum(), prev["credits_recovered"].sum()
risk = view.loc[view["status"] == "At Risk", "credits_attempted"].sum()
risk_p = prev.loc[prev["status"] == "At Risk", "credits_attempted"].sum()
risk_pct = risk / att if att else 0
risk_pct_p = risk_p / att_p if att_p else 0

with kpi_slot.container():
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Total Credits Attempted", f"{att:.1f}", pct_change(att, att_p))
    k2.metric("Credits Recovered", f"{rec:.1f}", pct_change(rec, rec_p))
    k3.metric("Credits At Risk", f"{risk:.1f}", pct_change(risk, risk_p), delta_color="inverse")
    k4.metric("% At Risk", f"{risk_pct:.0%}", f"{(risk_pct - risk_pct_p) * 100:+.1f} pp", delta_color="inverse")

if len(view) == 0:
    st.info("No enrollments in this window — widen the date range or reset the filters.")
    st.stop()

# ── Charts ──────────────────────────────────────────────────────────────────
def style(fig, h=330):
    fig.update_layout(height=h, template="plotly_white", margin=dict(t=10, b=30, l=10, r=10))
    return fig


# Row 1 — monthly grouped bars + status donut
left, right = st.columns([2, 1])
with left:
    st.subheader("Credits by Month")
    m = view.copy()
    m["month"] = m["enrolled"].dt.to_period("M").dt.to_timestamp()
    monthly = m.groupby("month").agg(attempted=("credits_attempted", "sum"),
                                     recovered=("credits_recovered", "sum")).reset_index()
    risk_m = (m[m["status"] == "At Risk"].groupby("month")["credits_attempted"].sum()
              .reset_index().rename(columns={"credits_attempted": "at_risk"}))
    monthly = monthly.merge(risk_m, on="month", how="left").fillna({"at_risk": 0})
    monthly["month"] = monthly["month"].dt.strftime("%b %Y")
    fig = px.bar(monthly, x="month", y=["attempted", "recovered", "at_risk"], barmode="group",
                 color_discrete_map={"attempted": TEAL, "recovered": RED, "at_risk": YELLOW},
                 labels={"value": "credits", "variable": ""})
    fig.update_layout(legend=dict(orientation="h", y=-0.15))
    st.plotly_chart(style(fig, 340), use_container_width=True)

with right:
    st.subheader("Student Status Tracker")
    counts = view["status"].value_counts().reset_index()
    counts.columns = ["status", "count"]
    fig = px.pie(counts, names="status", values="count", hole=0.6, textinfo="percent",
                 color="status", color_discrete_map=STATUS_COLORS)
    fig.update_layout(showlegend=True, legend=dict(orientation="h", y=-0.12))
    st.plotly_chart(style(fig, 340), use_container_width=True)


# Row 2 — top-5 donuts + aging buckets
def top_donut(data, value_col):
    g = data.groupby("subject")[value_col].sum().sort_values(ascending=False)
    top = g.head(5).copy()
    if len(g) > 5:
        top["Others"] = g.iloc[5:].sum()
    fig = px.pie(top.reset_index(), names="subject", values=value_col, hole=0.6, textinfo="percent")
    fig.update_layout(showlegend=True, legend=dict(orientation="h", y=-0.12))
    return style(fig, 320)


c1, c2, c3 = st.columns(3)
with c1:
    st.subheader("Top 5 Subjects by Credits Attempted")
    st.plotly_chart(top_donut(view, "credits_attempted"), use_container_width=True)
with c2:
    st.subheader("Top 5 Subjects by Credits Recovered")
    st.plotly_chart(top_donut(view, "credits_recovered"), use_container_width=True)
with c3:
    st.subheader("Aging Buckets by At-Risk Credits")
    open_rows = view[view["status"] != "Recovered"].copy()
    ref = open_rows["last_activity"].fillna(open_rows["enrolled"])
    open_rows["days_idle"] = (pd.Timestamp.today() - ref).dt.days

    def bucket(d):
        if d <= 30:
            return "0–30 days"
        if d <= 60:
            return "31–60 days"
        if d <= 90:
            return "61–90 days"
        return "Above 90 days"

    open_rows["bucket"] = open_rows["days_idle"].apply(bucket)
    order = ["Above 90 days", "61–90 days", "31–60 days", "0–30 days"]
    aging = (open_rows.groupby("bucket")["credits_attempted"].sum()
             .reindex(order).fillna(0).reset_index())
    aging.columns = ["bucket", "credits"]
    fig = px.bar(aging, x="credits", y="bucket", orientation="h",
                 color_discrete_sequence=[YELLOW], text="credits")
    fig.update_layout(showlegend=False)
    st.plotly_chart(style(fig, 320), use_container_width=True)


# Row 3 — top-5 bars + at-risk by grade donut
def top_bar(data, value_col, color):
    g = data.groupby("subject")[value_col].sum().sort_values().tail(5).reset_index()
    fig = px.bar(g, x=value_col, y="subject", orientation="h",
                 color_discrete_sequence=[color], text=value_col)
    fig.update_layout(showlegend=False)
    return style(fig, 300)


b1, b2, b3 = st.columns(3)
with b1:
    st.subheader("Top 5 Subjects by Attempted Credits")
    st.plotly_chart(top_bar(view, "credits_attempted", RED), use_container_width=True)
with b2:
    st.subheader("Top 5 Subjects by At-Risk Credits")
    st.plotly_chart(top_bar(view[view["status"] == "At Risk"], "credits_attempted", TEAL), use_container_width=True)
with b3:
    st.subheader("At-Risk Credits by Grade")
    risk = view[view["status"] == "At Risk"].copy()
    if len(risk):
        risk["grade_label"] = "Grade " + risk["grade"].astype("Int64").astype(str)
        g = risk.groupby("grade_label")["credits_attempted"].sum().reset_index()
        fig = px.pie(g, names="grade_label", values="credits_attempted", hole=0.6, textinfo="percent",
                     color_discrete_sequence=[TEAL, RED, YELLOW, DARK, GRAY])
        fig.update_layout(showlegend=True, legend=dict(orientation="h", y=-0.12))
        st.plotly_chart(style(fig, 300), use_container_width=True)
    else:
        st.info("No at-risk students in this window.")

# ── Roster ──────────────────────────────────────────────────────────────────
st.subheader("Student Roster")
st.dataframe(view.sort_values("credits_recovered", ascending=False),
             use_container_width=True, hide_index=True, height=340)
st.download_button("Download filtered CSV", view.to_csv(index=False),
                   "credit-recovery-filtered.csv", "text/csv")
