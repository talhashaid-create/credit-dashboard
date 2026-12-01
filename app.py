# streamlit_app.py
# React dashboard (dist/index.html) কে Streamlit-এর ভিতর দেখায়
import os

import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(page_title="Credit Recovery Dashboard", layout="wide")

# Streamlit-এর নিজের header/footer লুকিয়ে clean full-page look
st.markdown(
    """
    <style>
        .block-container { padding: 0rem; }
        header[data-testid="stHeader"] { display: none; }
        footer { display: none; }
        #MainMenu { visibility: hidden; }
    </style>
    """,
    unsafe_allow_html=True,
)

html_path = "dist/index.html"
if not os.path.exists(html_path):
    st.error("dist/index.html not found. Please upload the dist folder to the repository.")
    st.stop()

with open(html_path, "r", encoding="utf-8") as f:
    html_content = f.read()

components.html(html_content, height=1400, scrolling=True)
