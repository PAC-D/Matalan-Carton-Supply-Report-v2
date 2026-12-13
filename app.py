"""Matalan Carton Supply Report website entry point."""
import streamlit as st

from web_ui import APP_NAME, FAVICON, PACD_LOGO, app_chrome

st.set_page_config(
    page_title=APP_NAME,
    page_icon=FAVICON,
    layout="wide",
    initial_sidebar_state="expanded",
)
st.logo(PACD_LOGO, size="medium", icon_image=FAVICON)
embedded = str(st.query_params.get("embedded", "")).lower() in {"1", "true", "yes"}
app_chrome(embedded=embedded)

pages = {
    "Overview": [
        st.Page("pages/1_Dashboard.py", title="Dashboard",
                icon=":material/space_dashboard:", default=True),
    ],
    "Reports": [
        st.Page("pages/2_Reports.py", title="Build reports",
                icon=":material/description:", url_path="reports"),
        st.Page("pages/6_Cross_Reference.py", title="Cross reference",
                icon=":material/compare_arrows:", url_path="cross-reference"),
        st.Page("pages/7_Discrepancy_Report.py", title="Discrepancy Report",
                icon=":material/difference:", url_path="discrepancy-report"),
        st.Page("pages/8_Rebate_Report.py", title="Rebate Report",
                icon=":material/payments:", url_path="rebate-report"),
    ],
    "Manage": [
        st.Page("pages/3_Tracker.py", title="Tracker Data",
                icon=":material/edit_note:", url_path="tracker"),
        st.Page("pages/9_Ebiz_Data.py", title="eBiz Data",
                icon=":material/receipt_long:", url_path="ebiz-data"),
        st.Page("pages/10_TPS_Data.py", title="TPS Data",
                icon=":material/monitoring:", url_path="tps-data"),
        st.Page("pages/4_Rates.py", title="Rates",
                icon=":material/percent:", url_path="rates"),
        st.Page("pages/5_Import.py", title="Data Import",
                icon=":material/upload_file:", url_path="import"),
    ],
}

st.navigation(pages).run()
