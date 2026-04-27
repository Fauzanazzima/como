
import streamlit as st
import pandas as pd
from app import *
from uuid import uuid4

def page_daily_sos(legend: pd.DataFrame) -> None:
    st.markdown(
        """
        <div class='como-hero'>
            <div class='como-kicker'>DAILY OPS MODE</div>
            <h3 class='como-title'>Daily SOS Input</h3>
            <p class='como-subtitle'>Input harian dengan alur cepat untuk update status unit sebelum proses inspeksi lanjutan.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    history = load_master_data()
    unit_options = build_unit_options(history, legend)

    if not unit_options:
        st.warning("Legend data is empty. Add the data/legend.xlsx file.")
        return

    st.markdown("<div class='como-section-title'>DAILY SOS FORM</div>", unsafe_allow_html=True)

    with st.form("daily_sos_form", clear_on_submit=False):
        info_col_1, info_col_2, info_col_3 = st.columns(3)
        with info_col_1:
            st.metric("Unit Options", f"{len(unit_options):,}")
        with info_col_2:
            st.metric("Current Week", f"W{int(datetime.now().isocalendar().week)}")
        with info_col_3:
            st.metric("Date", date.today().strftime("%d %b %Y"))

        st.markdown("---")

        top_left, top_right = st.columns([1.1, 1.4])
        with top_left:
            input_date = st.date_input("Date", value=date.today(), key="daily_date")
        with top_right:
            selected_unit = st.selectbox(
                "Unit ID",
                [""] + unit_options,
                index=0,
                key="daily_unit",
                format_func=lambda x: "Select Unit ID..." if x == "" else x,
            )

        profile = resolve_unit_profile(selected_unit, legend, history) if selected_unit else {"TYPE_UNIT": "", "LOCATION": ""}
        type_unit = profile["TYPE_UNIT"] if profile["TYPE_UNIT"] else ""

        mid_left, mid_center, mid_right = st.columns([1.2, 1, 1])
        with mid_left:
            week_num = st.slider("Week", 1, 52, int(datetime.now().isocalendar().week), key="daily_week")
        with mid_center:
            pm_check = st.selectbox("PM Check", ["", "YES", "NO"], index=0, key="daily_pm_check")
        with mid_right:
            resample = st.selectbox("Resample", ["", "YES", "NO"], index=0, key="daily_resample")

        sample_value = st.text_input("Sample", key="daily_sample", placeholder="Nomor sample / catatan singkat")

        required_ok = bool(selected_unit)
        submitted = st.form_submit_button("Submit Daily SOS", use_container_width=True)

    if submitted and not required_ok:
        st.info("Select Unit ID to enable Submit.")

    if submitted and required_ok:
        row = {
            "ROW_ID": uuid4().hex,
            "DATE": input_date.strftime("%Y-%m-%d"),
            "WEEK": week_num,
            "UNIT_ID": selected_unit,
            "TYPE_UNIT": type_unit,
            "SAMPLE": sample_value,
            "PM_CHECK": pm_check,
            "RESAMPLE": resample,
            "SOURCE": "DAILY_SOS",
        }
        if append_row_to_csv("DAILY_SOS", row):
            st.markdown("<div class='success-pulse'>Daily SOS data saved successfully.</div>", unsafe_allow_html=True)
