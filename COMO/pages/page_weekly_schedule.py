
import streamlit as st
import pandas as pd
from app import *

def page_weekly_schedule(legend: pd.DataFrame) -> None:
    del legend
    st.markdown(
        """
        <div class='schedule-hero'>
            <div class='schedule-kicker'>PLANNING SYNC MODE</div>
            <h3 class='schedule-title'>Schedule Input via Excel</h3>
            <p class='schedule-subtitle'>Gunakan satu file Excel untuk copy-paste massal dari planning. Halaman ini hanya jadi control room dan preview data yang akan dipakai Como Log.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    action_left, action_right = st.columns([2.2, 1])
    with action_left:
        if st.button("Open Excel Schedule File", use_container_width=True, type="primary"):
            try:
                os.startfile(APP_DATABASE_PATH)  # type: ignore[attr-defined]
                st.success("File Excel schedule berhasil dibuka.")
            except Exception as e:
                st.error(f"Gagal membuka file Excel: {e}")
    with action_right:
        if st.button("Refresh Preview", use_container_width=True):
            st.rerun()

    st.markdown("### Format Kolom Wajib")
    column_specs = [
        ("TAHUN", "Tahun schedule"),
        ("WEEK", "Minggu schedule"),
        ("LOKASI", "Lokasi unit"),
        ("TYPE UNIT", "Tipe unit"),
        ("UNIT", "ID unit (dipakai sebagai UNIT_ID)"),
        ("DATE", "Tanggal schedule (otomatis)"),
        ("PM", "Tipe PM (dipakai Como Log)"),
        ("PMO", "Nilai PMO planning"),
    ]
    cards_html = "".join(
        [
            (
                "<div class='schedule-format-item'>"
                f"<div class='schedule-format-top'><span class='schedule-format-no'>{idx + 1}</span><div class='schedule-format-key'>{name}</div></div>"
                f"<div class='schedule-format-val'>{desc}</div>"
                "</div>"
            )
            for idx, (name, desc) in enumerate(column_specs)
        ]
    )
    st.markdown(f"<div class='schedule-format-grid'>{cards_html}</div>", unsafe_allow_html=True)

    st.markdown("### Preview Data Untuk Como Log")
    preview = read_weekly_schedule()
    if preview.empty:
        st.info("Belum ada data schedule valid. Paste data planning ke Excel lalu klik Refresh Preview.")
    else:
        total_rows = len(preview)
        unique_units = preview["UNIT"].astype(str).str.strip().replace("", pd.NA).dropna().nunique() if "UNIT" in preview.columns else 0
        unique_weeks = preview["WEEK"].dropna().nunique() if "WEEK" in preview.columns else 0

        stat_1, stat_2, stat_3 = st.columns(3)
        stat_1.metric("Total Rows", f"{total_rows:,}")
        stat_2.metric("Unique Unit", f"{unique_units:,}")
        stat_3.metric("Week Coverage", f"{unique_weeks:,}")

        shown = [
            c
            for c in [
                "TAHUN",
                "WEEK",
                "LOKASI",
                "TYPE UNIT",
                "UNIT",
                "DATE",
                "PM",
                "PMO",
                "USED_IN_COMO",
            ]
            if c in preview.columns
        ]
        preview_display = preview[shown].sort_values(by=["UNIT", "WEEK"], ascending=[True, True])
        st.dataframe(style_weekly_schedule_preview(preview_display), use_container_width=True, height=340, hide_index=True)
