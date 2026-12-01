"""Collection Dashboard (single file).

How to use:
  1. Open this file, select all (Ctrl + A) and copy (Ctrl + C).
  2. On GitHub open your repo's app.py, click Edit, delete everything,
     paste this file, and press Commit changes.
  3. Streamlit redeploys automatically. No other file or settings change
     is needed (works with the existing requirements.txt).

The dashboard starts with demo data. Upload an .xlsx or .csv file and
every card and chart is calculated from your file automatically.
Only an Outstanding (or Total) column is required; everything else is
optional and is derived or grouped when missing.
"""

import os
from datetime import date, timedelta
from io import BytesIO

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go

import streamlit as st

AGING_ORDER = ["Current", "1-30", "31-60", "61-90", "90+"]
RISK_ORDER = ["Low", "Medium", "Critical", "High"]

ALIASES = {
    "date": ["record date", "invoice date", "transaction date", "collection date",
             "payment date", "recovery date", "emi date", "due date", "date"],
    "customer_id": ["customer id", "customer_id", "account id", "regd. no", "sl no", "sl"],
    "customer": ["customer name", "client name", "client"],
    "area": ["area", "branch name", "branch", "region"],
    "vehicle": ["vehicle model", "vehicle_model", "vehicle name", "model", "vehicle"],
    "collector": ["collector name", "collector", "collection person", "sales person",
                  "agent name", "agent"],
    "dpd": ["days past due", "dpd", "overdue days", "days overdue", "ageing days", "aging days"],
    "aging": ["aging bucket", "ageing bucket", "aging_bucket", "ageing_bucket", "bucket"],
    "risk": ["risk level", "risk_level", "risk category", "risk segment", "risk"],
    "collection": ["sum of collection", "total collection amount", "last month collection",
                   "collection amount", "collection", "recovered amount", "paid amount"],
    "outstanding": ["total outstanding", "accounts receivable", "balance receivable",
                    "outstanding amount", "outstanding balance", "net balance",
                    "total outstanding amount", "outstanding", "balance", "receivable"],
    "total": ["total sale", "total sales", "invoice amount", "total amount",
              "loan amount", "bill amount"],
    "overdue": ["overdue amount", "over due amount", "overdue receivables",
                "total overdue amount", "total installment due amount",
                "arrears amount", "overdue", "arrears"],
}

TEMPLATE_CSV = """Customer ID,Area,Vehicle Model,Collector,DPD,Collection Amount,Outstanding Amount,Record Date
C-001,Dhaka,Honda Vezel,Hasan,12,33000,67000,2025-01-06
C-002,Savar,Toyota Premio,Imran,45,28000,72000,2025-02-11
C-003,Gazipur,Toyota Aqua,Nayeem,0,50000,0,2025-03-05
C-004,Narayanganj,Mitsubishi Outlander,Karim,95,15000,85000,2025-04-19
C-005,Tangail,Nissan X-Trail,Rahim,63,22000,58000,2025-05-27
C-006,Dhaka,Honda Vezel,Sabbir,28,31000,49000,2025-06-14
C-007,Savar,Toyota Premio,Nayeem,0,45000,5000,2025-07-02
C-008,Gazipur,Toyota Aqua,Hasan,120,8000,92000,2025-08-21
"""


# ---------------------------------------------------------------- helpers

def _norm(value):
    return " ".join(str(value or "").lower().replace("_", " ").split())


def _is_missing(value):
    if value is None:
        return True
    try:
        if pd.isna(value):
            return True
    except (TypeError, ValueError):
        pass
    return str(value).strip().lower() in ("", "nil", "n/a", "na", "-")


def detect_columns(columns):
    """Map our field names to the actual spreadsheet column names."""
    names = [_norm(c) for c in columns]
    used = set()
    excluded = {
        "outstanding": ("date", "days", "risk", "percent"),
        "collection": ("date", "days", "person", "collector", "agent", "name", "percent"),
        "total": ("date", "days"),
    }
    mapping = {}
    for field, alias_list in ALIASES.items():
        found = None
        for alias in alias_list:
            for pos, name in enumerate(names):
                if pos not in used and name == alias:
                    found = pos
                    break
            if found is not None:
                break
        if found is None:
            for alias in [a for a in alias_list if len(a) >= 6]:
                for pos, name in enumerate(names):
                    if pos in used:
                        continue
                    if any(w in name.split() for w in excluded.get(field, ())):
                        continue
                    if alias in name:
                        found = pos
                        break
                if found is not None:
                    break
        if found is not None:
            mapping[field] = columns[found]
            used.add(found)
    return mapping


def parse_amount(value):
    if _is_missing(value):
        return 0.0
    if isinstance(value, (int, float, np.integer, np.floating)):
        number = float(value)
        return round(number, 2) if number >= 0 else None
    text = str(value).strip()
    text = text.replace("INR", "").replace("BDT", "").replace("TK", "").replace("Tk", "")
    text = text.replace("USD", "").replace("EUR", "").replace("GBP", "").replace("RS", "")
    for ch in (",", " ", "\u20b9", "\u09f3", "$"):
        text = text.replace(ch, "")
    if text.startswith("(") and text.endswith(")"):
        text = "-" + text[1:-1]
    try:
        number = float(text)
    except ValueError:
        return None
    return round(number, 2) if number >= 0 else None


def bucket_from_dpd(dpd):
    if dpd <= 0:
        return "Current"
    if dpd <= 30:
        return "1-30"
    if dpd <= 60:
        return "31-60"
    if dpd <= 90:
        return "61-90"
    return "90+"


def risk_from_dpd(dpd):
    if dpd <= 0:
        return "Low"
    if dpd <= 30:
        return "Medium"
    if dpd <= 60:
        return "High"
    return "Critical"


def parse_aging_text(value):
    text = str(value or "").lower().strip()
    if not text or text in ("nan", "none", "n/a"):
        return None
    if "current" in text or text == "0":
        return "Current"
    if "90+" in text or "above 90" in text or "over 90" in text or ">90" in text or "90 plus" in text:
        return "90+"
    import re
    nums = [int(n) for n in re.findall(r"\d+", text)]
    if not nums:
        return None
    mx = max(nums)
    if mx >= 90:
        return "90+"
    if mx > 60:
        return "61-90"
    if mx > 30:
        return "31-60"
    return "1-30"


def parse_risk_text(value):
    text = str(value or "").lower()
    if "crit" in text:
        return "Critical"
    if "high" in text:
        return "High"
    if "med" in text:
        return "Medium"
    if "low" in text:
        return "Low"
    return None


def parse_dates(series):
    series = series.astype(str).str.strip()
    out = pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")
    formats = ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y", "%m/%d/%Y",
               "%d-%b-%Y", "%d %b %Y", "%b %d, %Y", "%Y/%m/%d")
    remaining = out.isna()
    for fmt in formats:
        if not remaining.any():
            break
        parsed = pd.to_datetime(series[remaining], format=fmt, errors="coerce")
        out.loc[remaining] = parsed
        remaining = out.isna()
    if remaining.any():
        out.loc[remaining] = pd.to_datetime(series[remaining], dayfirst=True, errors="coerce")
    return out.dt.date


def fmt_compact(value):
    try:
        value = float(value)
    except (TypeError, ValueError):
        return "0"
    if value >= 10_000_000:
        return f"{value / 10_000_000:.2f}M".replace(".00M", "M")
    if value >= 100_000:
        return f"{value / 100_000:.2f}L".replace(".00L", "L")
    if value >= 1000:
        return f"{value / 1000:.1f}k".replace(".0k", "k")
    return f"{value:,.0f}"


def fmt_full(value):
    try:
        return f"{float(value):,.2f}"
    except (TypeError, ValueError):
        return "0"


# ---------------------------------------------------------------- sample data

def generate_sample(n=150, seed=42):
    rng = np.random.default_rng(seed)
    areas = (["Dhaka"] * 34 + ["Savar"] * 24 + ["Gazipur"] * 18
             + ["Narayanganj"] * 13 + ["Tangail"] * 11)
    collectors = (["Hasan"] * 18 + ["Imran"] * 17 + ["Karim"] * 16
                  + ["Nayeem"] * 17 + ["Rahim"] * 16 + ["Sabbir"] * 16)
    vehicles = (["Honda Vezel"] * 22 + ["Toyota Premio"] * 21 + ["Toyota Aqua"] * 20
                + ["Mitsubishi Outlander"] * 19 + ["Nissan X-Trail"] * 18)
    skill = {"Hasan": 0.338, "Imran": 0.343, "Karim": 0.327,
             "Nayeem": 0.387, "Rahim": 0.343, "Sabbir": 0.360}
    buckets = (["Current"] * 20 + ["1-30"] * 18 + ["31-60"] * 17
               + ["61-90"] * 16 + ["90+"] * 29)
    risks = (["Low"] * 42 + ["Medium"] * 27 + ["High"] * 12 + ["Critical"] * 19)
    rows = []
    today = date.today()
    for i in range(n):
        area = areas[rng.integers(len(areas))]
        collector = collectors[rng.integers(len(collectors))]
        vehicle = vehicles[rng.integers(len(vehicles))]
        bucket = buckets[rng.integers(len(buckets))]
        risk = risks[rng.integers(len(risks))]
        if bucket == "Current":
            dpd = 0
        elif bucket == "1-30":
            dpd = int(rng.integers(1, 31))
        elif bucket == "31-60":
            dpd = int(rng.integers(31, 61))
        elif bucket == "61-90":
            dpd = int(rng.integers(61, 91))
        else:
            dpd = int(rng.integers(91, 211))
        total = round(float(70000 + rng.random() * 60000), 2)
        rate = float(np.clip(skill[collector] * (0.75 + rng.random() * 0.5), 0.05, 0.85))
        if bucket == "Current" and rng.random() < 0.4:
            collection = total
        else:
            collection = round(total * rate, 2)
        outstanding = round(max(0.0, total - collection), 2)
        overdue = 0.0 if bucket == "Current" else round(outstanding * (0.3 + rng.random() * 0.7), 2)
        rows.append({
            "customer_id": f"C-{i + 1:03d}", "area": area, "vehicle": vehicle,
            "collector": collector, "dpd": dpd, "aging": bucket, "risk": risk,
            "collection": collection, "outstanding": outstanding,
            "overdue": overdue, "total": total,
            "date": today - timedelta(days=int(rng.integers(0, 365))),
        })
    df = pd.DataFrame(rows).sort_values("date").reset_index(drop=True)
    return df


# ---------------------------------------------------------------- upload

def _read_workbook(uploaded, header_row):
    name = (uploaded.name or "").lower()
    uploaded.seek(0)
    if name.endswith(".csv"):
        return {"CSV": pd.read_csv(uploaded, header=header_row, dtype=str,
                                   keep_default_na=True, encoding="utf-8-sig")}
    sheets = pd.read_excel(uploaded, sheet_name=None, header=header_row,
                           dtype=str, engine="openpyxl")
    return {str(k): v for k, v in sheets.items() if v is not None}


def _score_mapping(mapping):
    score = len(mapping)
    if "outstanding" in mapping or "total" in mapping:
        score += 10
    if "collector" in mapping or "area" in mapping:
        score += 5
    if "date" in mapping:
        score += 3
    return score


def process_upload(uploaded):
    """Read an uploaded .xlsx/.csv file into a clean customer DataFrame.

    Returns (df, warnings, summary). Raises ValueError with a friendly
    message when the file cannot be used.
    """
    name = (getattr(uploaded, "name", "") or "").lower()
    if not (name.endswith(".xlsx") or name.endswith(".csv")):
        raise ValueError("Please use a .xlsx or .csv file. Save older .xls files as .xlsx first.")
    if getattr(uploaded, "size", 0) > 20 * 1024 * 1024:
        raise ValueError("The file is larger than 20 MB. Please upload a smaller file.")

    best = None
    for header_row in range(5):
        try:
            sheets = _read_workbook(uploaded, header_row)
        except Exception:
            continue
        for sheet_name, sheet in sheets.items():
            if sheet is None or sheet.empty:
                continue
            sheet = sheet.dropna(axis=0, how="all").dropna(axis=1, how="all")
            if sheet.empty:
                continue
            mapping = detect_columns(list(sheet.columns.astype(str)))
            score = _score_mapping(mapping)
            if best is None or score > best["score"]:
                best = {"sheet": sheet_name, "header_row": header_row,
                        "mapping": mapping, "score": score, "sheet_df": sheet}
    if best is None or ("outstanding" not in best["mapping"] and "total" not in best["mapping"]):
        raise ValueError("Could not find an Outstanding or Total column. "
                         "Download the template to see the expected headings.")
    sheet = best["sheet_df"]
    mapping = best["mapping"]
    rows = sheet[~sheet.apply(
        lambda r: all(_is_missing(v) for v in r), axis=1)].reset_index(drop=True)
    if len(rows) > 50000:
        raise ValueError("The file has more than 50,000 rows. Please split it into smaller files.")

    def col(field):
        return rows[mapping[field]] if field in mapping else None

    outstanding = col("outstanding").map(parse_amount) if "outstanding" in mapping else None
    total = col("total").map(parse_amount) if "total" in mapping else None
    collection = col("collection").map(parse_amount) if "collection" in mapping else None
    overdue_col = col("overdue").map(parse_amount) if "overdue" in mapping else None
    for series, label in ((outstanding, "outstanding"), (total, "total"),
                          (collection, "collection"), (overdue_col, "overdue")):
        if series is not None and series.isna().any():
            bad = rows.loc[series.isna()].index.tolist()[:5]
            raise ValueError(
                f"Some {label} amounts are not valid non-negative numbers "
                f"(rows {', '.join(str(i + 2) for i in bad)}). Please fix them and upload again.")

    outstanding = outstanding if outstanding is not None else pd.Series(np.nan, index=rows.index)
    total = total if total is not None else pd.Series(np.nan, index=rows.index)
    collection = collection if collection is not None else pd.Series(np.nan, index=rows.index)
    mask = outstanding.isna() & total.isna()
    if mask.any():
        bad = rows.loc[mask].index.tolist()[:5]
        raise ValueError(
            "Some rows have neither Outstanding nor Total amounts "
            f"(rows {', '.join(str(i + 2) for i in bad)}). Please fix them and upload again.")
    total = total.fillna(collection.fillna(0) + outstanding.fillna(0))
    outstanding = outstanding.fillna((total - collection.fillna(0)).clip(lower=0))
    collection = collection.fillna((total - outstanding).clip(lower=0))
    if overdue_col is None:
        overdue = pd.Series(0.0, index=rows.index)
        derive_overdue = True
    else:
        overdue = overdue_col.fillna(0.0)
        derive_overdue = False

    if "dpd" in mapping:
        dpd = pd.to_numeric(rows[mapping["dpd"]].astype(str).str.replace(",", "", regex=False).str.strip(),
                            errors="coerce")
        dpd_known = dpd.notna() & (dpd >= 0)
    else:
        dpd_known = pd.Series(False, index=rows.index)
    if "aging" in mapping:
        bucket_text = rows[mapping["aging"]].map(parse_aging_text)
    else:
        bucket_text = pd.Series(None, index=rows.index)
    aging = pd.Series("Current", index=rows.index)
    dpd_final = pd.Series(0, index=rows.index)
    rep = {"Current": 0, "1-30": 15, "31-60": 45, "61-90": 75, "90+": 120}
    for i in rows.index:
        if bool(dpd_known.loc[i]):
            dpd_final.loc[i] = int(dpd.loc[i])
            aging.loc[i] = bucket_from_dpd(int(dpd.loc[i]))
        elif bucket_text.loc[i]:
            aging.loc[i] = bucket_text.loc[i]
            dpd_final.loc[i] = rep[bucket_text.loc[i]]
    if "risk" in mapping:
        risk = rows[mapping["risk"]].map(parse_risk_text)
        risk = risk.fillna(pd.Series([risk_from_dpd(d) for d in dpd_final], index=rows.index))
    else:
        risk = pd.Series([risk_from_dpd(d) for d in dpd_final], index=rows.index)
    if derive_overdue:
        overdue = pd.Series([o if d > 0 else 0.0 for o, d in zip(outstanding, dpd_final)],
                            index=rows.index).round(2)
    else:
        overdue = pd.concat([overdue, outstanding], axis=1).min(axis=1).round(2)

    if "date" in mapping:
        dates = parse_dates(rows[mapping["date"]])
        bad_dates = dates.isna()
    else:
        dates = pd.Series([date.today()] * len(rows))
        bad_dates = pd.Series(False, index=rows.index)
    if "customer_id" in mapping:
        ids = rows[mapping["customer_id"]].astype(str).str.strip()
        ids = ids.where(~ids.isin(["", "nan", "None"]), None).astype(object)
    else:
        ids = pd.Series(None, index=rows.index, dtype=object)
    auto = ids.isna()
    ids.loc[auto] = [f"ROW-{i + 1}" for i in rows.index[auto]]

    keep = ~bad_dates
    dropped_dates = int(bad_dates.sum())

    def pick(field, fallback):
        if field in mapping:
            s = rows[mapping[field]].astype(str).str.strip()
            return s.where(~s.isin(["", "nan", "None"]), fallback)
        return pd.Series(fallback, index=rows.index)

    df = pd.DataFrame({
        "customer_id": ids[keep].values,
        "area": pick("area", "Unspecified")[keep].values,
        "vehicle": pick("vehicle", "Unspecified")[keep].values,
        "collector": pick("collector", "Unassigned")[keep].values,
        "dpd": dpd_final[keep].values,
        "aging": aging[keep].values,
        "risk": risk[keep].values,
        "collection": collection[keep].astype(float).values,
        "outstanding": outstanding[keep].astype(float).values,
        "overdue": overdue[keep].astype(float).values,
        "total": total[keep].astype(float).values,
        "date": pd.to_datetime(dates[keep]).dt.date.values,
    }).reset_index(drop=True)

    warnings = []
    if dropped_dates:
        warnings.append(f"Skipped {dropped_dates} row(s) with invalid dates.")
    if "date" not in mapping:
        warnings.append("No date column was found; all records use today. Add a date column to use the date filter.")
    if "collection" not in mapping:
        warnings.append("No collection column was found; collection is derived from total minus outstanding.")
    if "overdue" not in mapping:
        warnings.append("No overdue column was found; overdue is estimated from outstanding for DPD > 0.")
    if "dpd" not in mapping and "aging" not in mapping:
        warnings.append("No DPD or aging column was found; all records are Current.")
    if "risk" not in mapping:
        warnings.append("No risk column was found; risk is derived from DPD.")
    if int(auto.sum()):
        warnings.append(f"{int(auto.sum())} row(s) had no customer ID; temporary IDs were assigned.")
    if "area" not in mapping or "vehicle" not in mapping or "collector" not in mapping:
        warnings.append("Missing area, vehicle or collector values are grouped as Unspecified / Unassigned.")
    header_names = list(sheet.columns.astype(str))
    summary = " | ".join(
        f"{label}: {header_names[list(sheet.columns.astype(str)).index(mapping[field])] if field in mapping else 'not found'}"
        for label, field in [("Customer ID", "customer_id"), ("Area", "area"), ("Vehicle", "vehicle"),
                             ("Collector", "collector"), ("DPD", "dpd"), ("Aging", "aging"),
                             ("Risk", "risk"), ("Collection", "collection"),
                             ("Outstanding", "outstanding"), ("Total", "total"),
                             ("Overdue", "overdue"), ("Date", "date")])
    first_warning = f"Using {best['sheet']} for {len(df)} record(s)."
    return df, [first_warning] + warnings, summary


# ---------------------------------------------------------------- analysis

def apply_filters(df, area="All", vehicle="All", collector="All",
                  risk="All", dpd_lo=None, dpd_hi=None, start=None, end=None):
    """Filter by slicers. dpd_lo/dpd_hi keep only parties whose DPD days
    fall in that range (None means no bound)."""
    mask = pd.Series(True, index=df.index)
    if area != "All":
        mask &= df["area"] == area
    if vehicle != "All":
        mask &= df["vehicle"] == vehicle
    if collector != "All":
        mask &= df["collector"] == collector
    if risk != "All":
        mask &= df["risk"] == risk
    if dpd_lo is not None:
        mask &= df["dpd"] >= dpd_lo
    if dpd_hi is not None:
        mask &= df["dpd"] <= dpd_hi
    if start is not None:
        mask &= df["date"] >= start
    if end is not None:
        mask &= df["date"] <= end
    return df.loc[mask].reset_index(drop=True)


def compute_kpis(df):
    customers = int(df["customer_id"].nunique()) if len(df) else 0
    collection = round(float(df["collection"].sum()), 2) if len(df) else 0.0
    outstanding = round(float(df["outstanding"].sum()), 2) if len(df) else 0.0
    total = round(collection + outstanding, 2)
    dpd90 = int(df.loc[df["dpd"] >= 90, "customer_id"].nunique()) if len(df) else 0
    overdue_parties = int(df.loc[df["dpd"] > 0, "customer_id"].nunique()) if len(df) else 0
    pct = round(collection / total * 100, 2) if total else 0.0
    return {"customers": customers, "collection": collection,
            "outstanding": outstanding, "total": total,
            "dpd90": dpd90, "overdue_parties": overdue_parties, "pct": pct}


def pct_change(current, previous):
    if not previous:
        return None
    return round((current - previous) / previous * 100, 1)


def collector_table(df):
    if not len(df):
        return pd.DataFrame(columns=["Collector", "Customers", "Collection",
                                     "Outstanding", "Collection%"])
    g = df.groupby("collector", as_index=False).agg(
        Customers=("customer_id", "nunique"),
        Collection=("collection", "sum"),
        Outstanding=("outstanding", "sum"))
    g["Collection%"] = (g["Collection"] / (g["Collection"] + g["Outstanding"]).replace(0, np.nan) * 100).round(2)
    g["Collection%"] = g["Collection%"].fillna(0.0)
    total_row = pd.DataFrame([{
        "Collector": "Total",
        "Customers": int(df["customer_id"].nunique()),
        "Collection": round(float(df["collection"].sum()), 2),
        "Outstanding": round(float(df["outstanding"].sum()), 2),
        "Collection%": round(float(df["collection"].sum()) / max(1.0, float(df["collection"].sum() + df["outstanding"].sum())) * 100, 2),
    }])
    return pd.concat([g.sort_values("Collection", ascending=False), total_row], ignore_index=True)


# ---------------------------------------------------------------- figures

def fig_vehicle(df):
    g = df.groupby("vehicle", as_index=False).agg(
        Collection=("collection", "sum"), Outstanding=("outstanding", "sum"))
    g = g.sort_values(["Collection", "Outstanding"], ascending=False)
    melted = g.melt(id_vars="vehicle", value_vars=["Outstanding", "Collection"],
                    var_name="Type", value_name="Amount")
    fig = px.bar(melted, x="Amount", y="vehicle", color="Type", orientation="h",
                 barmode="group", color_discrete_map={"Outstanding": "#334155", "Collection": "#d9a441"},
                 labels={"vehicle": "", "Amount": ""},
                 title="Total Outstanding and Total Collection<br><sup>by Vehicle_Model</sup>")
    fig.update_layout(height=300, margin=dict(l=10, r=10, t=50, b=10),
                      legend=dict(orientation="h", y=-0.18), bargap=0.35)
    fig.update_xaxes(tickformat="~s")
    return fig


def fig_area(df):
    g = df.groupby("area", as_index=False).agg(Collection=("collection", "sum"))
    g = g.sort_values("Collection", ascending=False)
    fig = px.pie(g, names="area", values="Collection",
                 title="Total Collection<br><sup>by Area</sup>")
    fig.update_layout(height=300, margin=dict(l=10, r=10, t=50, b=10))
    fig.update_traces(textposition="inside", textinfo="percent")
    return fig


def fig_collector(df):
    g = df.groupby("collector", as_index=False).agg(Collection=("collection", "sum"))
    g = g.sort_values("Collection", ascending=False)
    fig = px.bar(g, x="Collection", y="collector", orientation="h",
                 color_discrete_sequence=["#334155"],
                 title="Sum of Collection<br><sup>by Collector</sup>",
                 labels={"collector": "", "Collection": ""}, text="Collection")
    fig.update_layout(height=300, margin=dict(l=10, r=60, t=50, b=10))
    fig.update_traces(texttemplate="%{text:.2s}", textposition="outside", cliponaxis=False)
    fig.update_xaxes(tickformat="~s")
    return fig


def fig_overdue_parties(df):
    dup = df.drop_duplicates("customer_id")
    overdue_n = int((dup["dpd"] > 0).sum())
    current_n = int((dup["dpd"] <= 0).sum())
    fig = go.Figure(go.Pie(
        labels=["Overdue party", "Current party"],
        values=[overdue_n, current_n],
        hole=0.62,
        marker=dict(colors=["#e86452", "#5b8ff9"],
                    line=dict(color="white", width=2))))
    fig.update_layout(height=300, margin=dict(l=10, r=10, t=50, b=10),
                      title="Number of overdue party<br><sup>by DPD status</sup>",
                      annotations=[dict(text=str(overdue_n), x=0.5, y=0.5,
                                        font_size=22, showarrow=False)])
    return fig


def fig_risk(df):
    counts = df.drop_duplicates("customer_id").groupby("risk").size()
    counts = counts.reindex(RISK_ORDER, fill_value=0).reset_index()
    counts.columns = ["Risk", "Customers"]
    fig = px.bar(counts, x="Risk", y="Customers", color="Risk",
                 color_discrete_map={"Low": "#5b8ff9", "Medium": "#f6bd16",
                                     "Critical": "#e86452", "High": "#945fb9"},
                 title="Count of Customer_ID<br><sup>by Risk_Level</sup>")
    fig.update_layout(height=300, margin=dict(l=10, r=10, t=50, b=10), showlegend=False)
    return fig


def fig_aging_amount(df):
    g = df.groupby("aging", as_index=False).agg(Overdue=("overdue", "sum"))
    order = {b: i for i, b in enumerate(AGING_ORDER)}
    g = g.sort_values("aging", key=lambda s: s.map(order))
    fig = px.bar(g, x="Overdue", y="aging", orientation="h",
                 color_discrete_sequence=["#f6bd16"],
                 title="Aging buckets by overdue amount",
                 labels={"aging": "", "Overdue": ""}, text="Overdue")
    fig.update_layout(height=280, margin=dict(l=10, r=70, t=50, b=10))
    fig.update_traces(texttemplate="%{text:.2s}", textposition="outside", cliponaxis=False)
    fig.update_xaxes(tickformat="~s")
    return fig


# ---------------------------------------------------------------- app

KPI_CARDS = [
    ("Total Customer", "customers", "orange", "linear-gradient(160deg,#e07a3f,#cf5f24)"),
    ("Total Collection", "collection", "blue", "linear-gradient(160deg,#3f7ef0,#245fd0)"),
    ("Collection%", "pct", "ink", "linear-gradient(160deg,#2b3a4d,#1c2735)"),
    ("Total Outstanding", "outstanding", "maroon", "linear-gradient(160deg,#6e3448,#522536)"),
    ("Overdue Parties", "overdue_parties", "red", "linear-gradient(160deg,#e06565,#cf4444)"),
]

CSS = """
<style>
.kpi { border-radius: 10px; padding: 12px 14px; color: #fff; box-shadow: 0 3px 12px rgba(0,0,0,.12); }
.kpi .kpi-label { font-size: 12px; font-weight: 700; text-align: center; opacity: .95; }
.kpi .kpi-value { font-size: 30px; font-weight: 700; text-align: center; margin: 2px 0 4px; }
.kpi .kpi-delta { font-size: 11px; text-align: center; opacity: .85; }
.block-container { padding-top: 1.2rem; }
</style>
"""


def kpi_card(label, value, delta, background):
    if delta is None:
        delta_html = "<div class='kpi-delta'>No previous period</div>"
    else:
        arrow = "▲" if delta >= 0 else "▼"
        delta_html = f"<div class='kpi-delta'>{arrow} {abs(delta):.1f}% vs. previous period</div>"
    return (f"<div class='kpi' style='background:{background};'>"
            f"<div class='kpi-label'>{label}</div>"
            f"<div class='kpi-value'>{value}</div>{delta_html}</div>")


def main():
    st.set_page_config(page_title="Collection Dashboard | UML LMS",
                       page_icon="📊", layout="wide")
    st.markdown(CSS, unsafe_allow_html=True)
    st.markdown("### Collection Dashboard")
    st.caption("Upload your customer file and track collection, outstanding and risk at a glance.")

    with st.expander("📁 Upload Excel / CSV file", expanded=False):
        uploaded = st.file_uploader("Choose an .xlsx or .csv file (max 20 MB)",
                                    type=["xlsx", "csv"])
        st.download_button("⬇ Download example template", TEMPLATE_CSV,
                           file_name="collection-data-template.csv", mime="text/csv")

    if uploaded is not None:
        try:
            df, warnings, summary = process_upload(uploaded)
            is_sample = False
        except ValueError as exc:
            st.error(str(exc))
            st.stop()
    else:
        df = generate_sample()
        warnings = []
        summary = ""
        is_sample = True
        st.caption("Showing demo data — upload your file above to use your own data.")

    for warning in warnings:
        st.warning(warning)
    if summary and not is_sample:
        with st.expander("Review detected columns"):
            st.write(summary)

    areas = ["All"] + sorted(df["area"].unique().tolist())
    vehicles = ["All"] + sorted(df["vehicle"].unique().tolist())
    collectors = ["All"] + sorted(df["collector"].unique().tolist())
    c1, c2, c3, c4 = st.columns(4)
    area = c1.selectbox("Area", areas)
    vehicle = c2.selectbox("Vehicle_Model", vehicles)
    collector = c3.selectbox("Collector", collectors)
    risk = c4.selectbox("Risk_Level", ["All"] + RISK_ORDER)
    slider_max = max(1, int(df["dpd"].max())) if len(df) else 60
    dpd_lo, dpd_hi = st.slider(
        "Overdue DPD range (days) — only parties in this range are counted",
        0, slider_max, (0, min(60, slider_max)),
        help="Parties whose overdue days fall outside this range are excluded from every card and chart.")

    min_date, max_date = df["date"].min(), df["date"].max()
    d1, d2, d3 = st.columns([1, 1, 2])
    start = d1.date_input("From", min_date, min_value=min_date, max_value=max_date)
    end = d2.date_input("To", max_date, min_value=min_date, max_value=max_date)
    if d3.button("🔄 Refresh All"):
        st.rerun()
    if start is None:
        start = min_date
    if end is None:
        end = max_date
    if start > end:
        start, end = end, start

    fdf = apply_filters(df, area, vehicle, collector, risk, dpd_lo, dpd_hi, start, end)
    if not len(fdf):
        st.warning("No records match your filters. Please widen the selection.")
        st.stop()
    span = max((end - start).days + 1, 1)
    prev_end = start - timedelta(days=1)
    prev_start = prev_end - timedelta(days=span - 1)
    pdf = apply_filters(df, area, vehicle, collector, risk, dpd_lo, dpd_hi, prev_start, prev_end)

    kpis = compute_kpis(fdf)
    prev = compute_kpis(pdf)
    has_prev = len(pdf) > 0
    cards = st.columns(5)
    values = {
        "customers": f"{kpis['customers']:,}",
        "collection": fmt_compact(kpis["collection"]),
        "pct": f"{kpis['pct']:.2f}%",
        "outstanding": fmt_compact(kpis["outstanding"]),
        "overdue_parties": f"{kpis['overdue_parties']:,}",
    }
    for col, (label, key, _tone, background) in zip(cards, KPI_CARDS):
        delta = pct_change(kpis[key], prev[key]) if has_prev else None
        col.markdown(kpi_card(label, values[key], delta, background), unsafe_allow_html=True)

    ch = st.columns([2, 1, 1, 1, 1])
    with ch[0]:
        st.plotly_chart(fig_vehicle(fdf), use_container_width=True)
    with ch[1]:
        st.plotly_chart(fig_area(fdf), use_container_width=True)
    with ch[2]:
        st.plotly_chart(fig_collector(fdf), use_container_width=True)
    with ch[3]:
        st.plotly_chart(fig_overdue_parties(fdf), use_container_width=True)
    with ch[4]:
        st.plotly_chart(fig_risk(fdf), use_container_width=True)
    st.plotly_chart(fig_aging_amount(fdf), use_container_width=True)

    st.subheader("Collector performance")
    st.dataframe(collector_table(fdf), use_container_width=True, hide_index=True)

    st.subheader("Customer ledger")
    query = st.text_input("Search ID, area, vehicle or collector", "")
    ledger = fdf.drop_duplicates("customer_id").copy()
    if query.strip():
        q = query.strip().lower()
        ledger = ledger[ledger.apply(
            lambda r: q in f"{r['customer_id']} {r['area']} {r['vehicle']} {r['collector']}".lower(), axis=1)]
    show = ledger[["customer_id", "area", "vehicle", "collector", "dpd",
                   "aging", "risk", "collection", "outstanding", "total"]].copy()
    show.columns = ["Customer", "Area", "Vehicle", "Collector", "DPD",
                    "Aging", "Risk", "Collection", "Outstanding", "Total"]
    st.dataframe(show.sort_values("Collection", ascending=False),
                 use_container_width=True, hide_index=True)
    st.download_button("⬇ Export ledger as CSV",
                       show.to_csv(index=False).encode("utf-8-sig"),
                       file_name="collection-customers.csv", mime="text/csv")
    st.caption("Each row is one customer record. Files are processed in memory only and are never stored.")


def pct_change(current, previous):
    if not previous:
        return None
    return round((current - previous) / previous * 100, 1)


if os.environ.get("DASHBOARD_TEST") != "1":
    main()
