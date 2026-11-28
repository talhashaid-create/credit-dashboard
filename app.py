import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime

from config import CUSTOM_CSS
from data_processor import read_excel_file, detect_best_sheet, map_columns, process_data
from analytics import calculate_kpis
from visualizations import format_currency, create_gauge_chart, create_donut_chart, create_bar_chart

# Page Config
st.set_page_config(page_title="Home Page - UML LMS", layout="wide", initial_sidebar_state="expanded")

# ----------------------------------------------------
# Custom CSS to match the exact screenshot look
# ----------------------------------------------------
CUSTOM_STYLE = """
<style>
/* Hide Streamlit default elements */
#MainMenu {visibility: hidden;}
header {visibility: hidden;}
footer {visibility: hidden;}
.stDeployButton {display:none;}

/* Set white background */
.stApp {
    background-color: #ffffff;
    font-family: Arial, Helvetica, sans-serif;
}

/* Grey Top Navigation Bar */
.custom-navbar {
    background-color: #9ca3af;
    padding: 10px 20px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    color: white;
    margin-top: -60px; /* Pull up to cover header gap */
    margin-bottom: 20px;
    width: 100%;
}

.custom-navbar .nav-left {
    display: flex;
    align-items: center;
    gap: 20px;
}
.custom-navbar .nav-brand {
    font-size: 18px;
    font-weight: 500;
}
.custom-navbar a {
    color: white;
    text-decoration: none;
    font-size: 15px;
}
.custom-navbar a:hover {
    text-decoration: underline;
}

/* Page Content Styling */
.page-title {
    font-size: 32px;
    font-weight: 600;
    color: #212529;
    margin-bottom: 5px;
}
.page-subtitle {
    font-size: 16px;
    color: #6c757d;
    margin-bottom: 20px;
}
hr {
    border: 0;
    border-top: 1px solid #dee2e6;
    margin-bottom: 30px;
}

/* Footer fixed at bottom */
.custom-footer {
    position: fixed;
    bottom: 0;
    left: 0;
    width: 100%;
    background-color: white;
    color: #333;
    text-align: left;
    padding: 10px 20px;
    font-size: 13px;
    border-top: 1px solid #dee2e6;
    z-index: 1000;
}
</style>
"""
st.markdown(CUSTOM_STYLE, unsafe_allow_html=True)

# ----------------------------------------------------
# Navigation Bar
# ----------------------------------------------------
navbar_html = """
<div class="custom-navbar">
    <div class="nav-left">
        <span class="nav-brand">UML LMS</span>
        <a href="?page=Home">Home</a>
        <a href="?page=EMI">EMI</a>
    </div>
    <div>
        <a href="#">Log in</a>
    </div>
</div>
"""
st.markdown(navbar_html, unsafe_allow_html=True)

# ----------------------------------------------------
# Page Content
# ----------------------------------------------------
st.markdown('<div class="page-title">UML L.M.S.</div>', unsafe_allow_html=True)
st.markdown('<div class="page-subtitle">Welcome UML L.M.S.</div>', unsafe_allow_html=True)
st.markdown('<hr>', unsafe_allow_html=True)

# ----------------------------------------------------
# Sidebar for Upload & Filters
# ----------------------------------------------------
with st.sidebar:
    st.markdown("### 📁 Upload Data")
    uploaded_file = st.file_uploader("Upload Excel", type=["xlsx", "xls"])
    
    if uploaded_file is not None:
        if "df" not in st.session_state or st.session_state.get("file_name") != uploaded_file.name:
            with st.spinner("Processing..."):
                sheets = read_excel_file(uploaded_file)
                sheet = detect_best_sheet(sheets) if len(sheets) > 1 else list(sheets.keys())[0]
                raw_df = sheets[sheet]
                mapping = map_columns(raw_df)
                st.session_state["df"] = process_data(raw_df, mapping)
                st.session_state["file_name"] = uploaded_file.name
                st.success("✅ Data Loaded Successfully!")

# ----------------------------------------------------
# Dashboard Content (Only shows if data is uploaded)
# ----------------------------------------------------
if "df" in st.session_state:
    df = st.session_state["df"]
    kpis = calculate_kpis(df)
    
    # KPIs row
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Cases", f"{len(df):,}")
    c2.metric("Total Outstanding", format_currency(kpis.get("total_outstanding", 0)))
    c3.metric("Recovered Amount", format_currency(kpis.get("total_collection", 0)))
    c4.metric("Overdue Amount", format_currency(kpis.get("total_overdue", 0)))
    
    st.markdown("<br>", unsafe_allow_html=True)
    
    # Charts
    col1, col2, col3 = st.columns(3)
    with col1:
        st.plotly_chart(create_gauge_chart(kpis.get("collection_efficiency", 0), "Recovery Efficiency"), use_container_width=True)
    with col2:
        if "vehicle_model" in df.columns:
            donut_data = df.groupby("vehicle_model")["outstanding_amount"].sum().reset_index()
            st.plotly_chart(create_donut_chart(donut_data, "vehicle_model", "outstanding_amount", "Outstanding by Model"), use_container_width=True)
    with col3:
        if "region" in df.columns:
            bar_data = df.groupby("region")["collection_amount"].sum().reset_index()
            st.plotly_chart(create_bar_chart(bar_data, "region", "collection_amount", "Recovery by Branch"), use_container_width=True)
else:
    st.info("👈 সাইডবার থেকে Excel ফাইল আপলোড করুন।")

# ----------------------------------------------------
# Footer
# ----------------------------------------------------
st.markdown('<div class="custom-footer">© 2026 - SML CRM</div>', unsafe_allow_html=True)
