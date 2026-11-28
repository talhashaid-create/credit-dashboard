import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime

from config import CUSTOM_CSS
from data_processor import read_excel_file, detect_best_sheet, map_columns, process_data
from analytics import calculate_kpis, get_customer_risk, get_overdue_analysis, get_collector_performance
from visualizations import format_currency, create_gauge_chart, create_donut_chart, create_bar_chart, create_area_chart

# Page Config
st.set_page_config(page_title="UML Loan Management System", page_icon="🏦", layout="wide", initial_sidebar_state="collapsed")

# Custom CSS for complete CRM look
CRM_CSS = """
<style>
/* Hide Streamlit default elements */
#MainMenu {visibility: hidden;}
header {visibility: hidden;}
footer {visibility: hidden;}
.stDeployButton {display:none;}
.block-container {padding-top: 0rem; padding-bottom: 0rem; max-width: 95%;}

/* Top Navigation Bar CSS */
.topnav {
  background-color: #9EA6B0;
  overflow: hidden;
  padding: 10px 20px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  font-family: Arial, sans-serif;
  color: white;
}
.topnav a {
  color: white;
  text-align: center;
  padding: 10px 16px;
  text-decoration: none;
  font-size: 15px;
  font-weight: 500;
  cursor: pointer;
}
.topnav a:hover { background-color: #7A828C; }
.topnav .right { display: flex; align-items: center; gap: 15px; font-size: 14px; }

/* Login Box CSS */
.login-box {
    background: white;
    padding: 40px;
    border-radius: 10px;
    box-shadow: 0 4px 15px rgba(0,0,0,0.1);
    text-align: center;
    margin-top: 100px;
}
</style>
"""
st.markdown(CRM_CSS, unsafe_allow_html=True)

# ----------------- Initial Session State Setup -----------------
if "logged_in" not in st.session_state: st.session_state.logged_in = False
if "page" not in st.session_state: st.session_state.page = "Home"
if "df" not in st.session_state: st.session_state.df = None

# ----------------- LOGIN SCREEN -----------------
if not st.session_state.logged_in:
    col1, col2, col3 = st.columns([1, 1, 1])
    with col2:
        st.markdown('<div class="login-box"><h2>🏦 UML L.M.S.</h2><p>Please log in to continue</p></div>', unsafe_allow_html=True)
        username = st.text_input("Username", value="rajshahi.ccmc")
        password = st.text_input("Password", type="password", value="12345")
        if st.button("Login", use_container_width=True, type="primary"):
            if username and password:
                st.session_state.logged_in = True
                st.rerun()
    st.stop()

# ----------------- TOP NAVIGATION BAR -----------------
nav_html = """
<div class="topnav">
  <div>
    <a style="font-size: 20px; font-weight: bold; pointer-events: none;">UML LMS</a>
    <a href="/?page=Home">Home</a>
    <a href="/?page=Loans">Loans</a>
    <a href="/?page=Branch">Branch-CCMC</a>
    <a href="/?page=Customers">Customers</a>
    <a href="/?page=EMI">EMI</a>
  </div>
  <div class="right">
    <span>Hello: rajshahi.ccmc!</span>
    <a href="/?logout=true">Log off</a>
  </div>
</div>
"""
st.markdown(nav_html, unsafe_allow_html=True)

# Handle navigation from URL parameters
query_params = st.query_params
if "logout" in query_params:
    st.session_state.logged_in = False
    st.query_params.clear()
    st.rerun()
if "page" in query_params:
    st.session_state.page = query_params["page"]

# Streamlit Buttons for navigation (Fallback if URL routing doesn't work)
st.markdown("<br>", unsafe_allow_html=True)
c1, c2, c3, c4, c5, c6 = st.columns(6)
if c1.button("🏠 Home", use_container_width=True): st.session_state.page = "Home"; st.rerun()
if c2.button("📁 Upload Loans", use_container_width=True): st.session_state.page = "Loans"; st.rerun()
if c3.button("🏢 Branch", use_container_width=True): st.session_state.page = "Branch"; st.rerun()
if c4.button("👥 Customers", use_container_width=True): st.session_state.page = "Customers"; st.rerun()
if c5.button("📅 EMI", use_container_width=True): st.session_state.page = "EMI"; st.rerun()
if c6.button("🔄 Refresh", use_container_width=True): st.rerun()

st.divider()

# ----------------- PAGE ROUTING -----------------

# 1. LOANS PAGE (File Upload)
if st.session_state.page == "Loans":
    st.header("📁 Upload Loan Data")
    st.info("Upload your Master Excel file here to update the system.")
    uploaded_file = st.file_uploader("Choose an Excel file", type=["xlsx", "xls"])
    
    if uploaded_file:
        with st.spinner("Processing..."):
            sheets = read_excel_file(uploaded_file)
            sheet = detect_best_sheet(sheets) if len(sheets) > 1 else list(sheets.keys())[0]
            raw_df = sheets[sheet]
            mapping = map_columns(raw_df)
            st.session_state.df = process_data(raw_df, mapping)
            st.success("✅ File Uploaded and Processed Successfully!")
            
            # Manual mapping fallback
            if "customer_name" not in mapping or "outstanding_amount" not in mapping:
                st.warning("⚠️ Some columns missing. Please select manually:")
                st.session_state.df = raw_df # Fallback

# 2. DASHBOARD (HOME PAGE)
elif st.session_state.page == "Home":
    st.markdown("<h1 style='color: #3E2723;'>UML L.M.S. Dashboard</h1>", unsafe_allow_html=True)
    st.markdown("<p style='color: #5A3A2A;'>Welcome to the Credit Recovery Overview</p>", unsafe_allow_html=True)
    
    if st.session_state.df is None:
        st.warning("⚠️ No data available. Please go to the 'Loans' tab to upload your Excel file.")
    else:
        df = st.session_state.df
        kpis = calculate_kpis(df)
        
        # KPI Row
        kc1, kc2, kc3, kc4, kc5 = st.columns(5)
        kc1.metric("Total Case", f"{len(df)}")
        kc2.metric("Total Outstanding", format_currency(kpis.get("total_outstanding", 0)))
        kc3.metric("Recovered Amount", format_currency(kpis.get("total_collection", 0)))
        kc4.metric("Over Due Amount", format_currency(kpis.get("total_overdue", 0)))
        kc5.metric("Efficiency", f"{kpis.get('collection_efficiency', 0):.1f}%")
        
        st.markdown("<br>", unsafe_allow_html=True)
        
        # Charts Row
        col1, col2, col3 = st.columns(3)
        with col1:
            st.plotly_chart(create_gauge_chart(kpis.get("collection_efficiency", 0), "Open Case %"), use_container_width=True)
        with col2:
            if "vehicle_model" in df.columns:
                donut_data = df.groupby("vehicle_model")["outstanding_amount"].sum().reset_index()
                st.plotly_chart(create_donut_chart(donut_data, "vehicle_model", "outstanding_amount", "Outstanding by Model"), use_container_width=True)
        with col3:
            if "region" in df.columns:
                bar_data = df.groupby("region")["collection_amount"].sum().reset_index()
                st.plotly_chart(create_bar_chart(bar_data, "region", "collection_amount", "Recovery by Branch"), use_container_width=True)

# 3. CUSTOMERS PAGE
elif st.session_state.page == "Customers":
    st.header("👥 Customer Analysis")
    if st.session_state.df is not None:
        df = st.session_state.df
        risk_df = get_customer_risk(df)
        st.dataframe(risk_df, use_container_width=True)
    else:
        st.info("Please upload data first.")

# 4. EMI PAGE
elif st.session_state.page == "EMI":
    st.header("📅 Overdue & EMI Analysis")
    if st.session_state.df is not None:
        df = st.session_state.df
        overdue_df = get_overdue_analysis(df)
        st.dataframe(overdue_df, use_container_width=True)
    else:
        st.info("Please upload data first.")

# 5. BRANCH PAGE
elif st.session_state.page == "Branch":
    st.header("🏢 Branch Performance")
    if st.session_state.df is not None:
        df = st.session_state.df
        col_df = get_collector_performance(df)
        st.dataframe(col_df, use_container_width=True)
    else:
        st.info("Please upload data first.")

# Footer
st.markdown("<div style='text-align: center; color: gray; margin-top: 50px;'>© 2026 - SML CRM | All Rights Reserved</div>", unsafe_allow_html=True)
