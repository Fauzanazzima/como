
import streamlit as st
import pandas as pd
from app import *
from uuid import uuid4
from app import APP_DATABASE_PATH

def page_data_center(master_df: pd.DataFrame) -> None:
    st.markdown(
        """
        <div class='como-hero'>
            <div class='como-kicker'>DATA OPERATIONS HUB</div>
            <h3 class='como-title'>Data Center & Export</h3>
            <p class='como-subtitle'>Kelola, filter, koreksi, dan validasi data Daily SOS/Como Log dalam satu workspace modern.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    df = prepare_filter_columns(master_df)

    if df.empty:
        st.info("No user input data yet. Please enter data in Daily SOS or Como Log first.")
        return

    with st.sidebar:
        st.markdown("### Smart Download Filter")
        view_choice = st.radio(
            "Displayed Data Filter",
            options=["All", "Daily SOS", "Como Log"],
            index=0,
            horizontal=True,
        )
        source_map = {"Daily SOS": "DAILY_SOS", "Como Log": "COMO_LOG"}
        selected_sources = [source_map[view_choice]] if view_choice in source_map else []

        years = sorted([int(y) for y in df["YEAR"].dropna().unique().tolist()])
        selected_years = st.multiselect("Select Year", options=years, default=[])

        month_names = [calendar.month_abbr[i] for i in range(1, 13)]
        present_months = [m for m in month_names if m in df["MONTH"].dropna().unique().tolist()]
        selected_months = st.multiselect("Select Month", options=present_months, default=[])

        use_week_filter = st.checkbox("Enable Week Filter", value=False)
        selected_week = st.slider("Week Range", min_value=1, max_value=52, value=(1, 52), disabled=not use_week_filter)

    filtered = df.copy()
    if selected_sources and "SOURCE" in filtered.columns:
        filtered = filtered[filtered["SOURCE"].isin(selected_sources)]
    if selected_years:
        filtered = filtered[filtered["YEAR"].isin(selected_years)]
    if selected_months:
        filtered = filtered[filtered["MONTH"].isin(selected_months)]
    if use_week_filter:
        filtered = filtered[(filtered["WEEK"] >= selected_week[0]) & (filtered["WEEK"] <= selected_week[1])]

    st.markdown("<div class='como-section-title'>DATA SNAPSHOT</div>", unsafe_allow_html=True)
    c1, c2, c3 = st.columns(3)
    c1.metric("Total Data", f"{len(df):,}")
    c2.metric("Filtered Data", f"{len(filtered):,}")
    c3.metric("Coverage", f"{(len(filtered) / len(df) * 100):.1f}%" if len(df) > 0 else "0%")

    if view_choice == "Daily SOS":
        daily_df = load_persistent_table("DAILY_SOS")
        if daily_df.empty:
            st.info("Daily SOS data belum tersedia.")
            return

        daily_df = prepare_filter_columns(daily_df)
        if selected_years:
            daily_df = daily_df[daily_df["YEAR"].isin(selected_years)]
        if selected_months:
            daily_df = daily_df[daily_df["MONTH"].isin(selected_months)]
        if use_week_filter:
            daily_df = daily_df[(daily_df["WEEK"] >= selected_week[0]) & (daily_df["WEEK"] <= selected_week[1])]

        render_daily_status_panel(daily_df)
        return

    if view_choice == "Como Log":
        como_base_cols = [
            "DATE",
            "WEEK",
            "YEAR",
            "UNIT_ID",
            "TYPE_UNIT",
            "LOCATION",
            "HMU",
            "PMO",
            "PM",
            "FILTER_RATING",
            "PLUG_RATING",
            "ENG_SOS",
            "NOTE",
            "TEMPLATE_SHEET",
        ]

        helper_cols = {"MONTH", "MONTH_NUM", "SOURCE"}
        component_cols = [c for c in filtered.columns if c not in set(como_base_cols) | helper_cols]
        preferred_cols = como_base_cols + component_cols + ["SOURCE"]
    else:
        preferred_cols = ["DATE", "UNIT_ID", "TYPE_UNIT", "LOCATION", "ENG_SOS", "HMU", "PMO", "FILTER_RATING", "PLUG_RATING", "SOURCE"]

    display_cols = list(dict.fromkeys([c for c in preferred_cols if c in filtered.columns]))

    def _is_effectively_empty(series: pd.Series) -> bool:
        if series.empty:
            return True
        if pd.api.types.is_numeric_dtype(series):
            return series.isna().all()
        normalized = (
            series.astype(str)
            .str.strip()
            .str.lower()
            .replace({"": pd.NA, "none": pd.NA, "nan": pd.NA, "nat": pd.NA})
        )
        return normalized.isna().all()

    # Hide columns that are entirely empty in the currently selected view.
    if display_cols:
        essential_by_view = {
            "Daily SOS": {"DATE", "UNIT_ID", "SOURCE"},
            "Como Log": {"DATE", "UNIT_ID", "SOURCE"},
            "All": {"DATE", "UNIT_ID", "SOURCE"},
        }
        essential_cols = essential_by_view.get(view_choice, {"DATE", "UNIT_ID", "SOURCE"})
        non_empty_cols = []
        for col in display_cols:
            if col in essential_cols or not _is_effectively_empty(filtered[col]):
                non_empty_cols.append(col)
        if non_empty_cols:
            display_cols = non_empty_cols

    filtered_display = filtered[display_cols].copy() if display_cols else filtered.copy()
    filtered_display = filtered_display.drop(columns=["ROW_ID"], errors="ignore")

    editor_df = filtered_display.copy()
    editor_df = editor_df.loc[:, ~editor_df.columns.duplicated()].copy()
    if "ROW_ID" in filtered.columns:
        editor_df["ROW_ID"] = filtered["ROW_ID"].astype(str).values
    else:
        editor_df["ROW_ID"] = [uuid4().hex for _ in range(len(editor_df))]
    editor_df = editor_df.set_index("ROW_ID", drop=True)
    if "SOURCE" in filtered.columns:
        editor_df["SOURCE"] = filtered["SOURCE"].astype(str).values
    else:
        editor_df["SOURCE"] = ""

    editor_df["DELETE"] = False

    display_order = [c for c in display_cols if c in editor_df.columns]
    if "SOURCE" not in display_order:
        display_order.append("SOURCE")
    final_editor_cols = []
    for col in display_order + ["DELETE"]:
        if col in editor_df.columns and col not in final_editor_cols:
            final_editor_cols.append(col)
    editor_df = editor_df[final_editor_cols]

    column_config = {
        "DELETE": st.column_config.CheckboxColumn("Hapus"),
    }
    editor_key = "data_center_editor"
    edited_df = st.data_editor(
        editor_df,
        use_container_width=True,
        height=360,
        hide_index=True,
        column_config=column_config,
        disabled=[c for c in editor_df.columns if c in {"SOURCE"}],
        key=editor_key,
    )

    manual_save_changes = st.button("Simpan Perubahan Data Center", use_container_width=True)
    delete_changes = st.button("Hapus Data Terpilih", use_container_width=True)
    if not edited_df.empty:
        edited_work = edited_df.copy()
        edited_work["ROW_ID"] = edited_work.index.astype(str)
        if "DELETE" not in edited_work.columns:
            edited_work["DELETE"] = False

        if manual_save_changes:
            ok, msg = on_cell_edited(edited_work)
            if ok:
                st.success("Perubahan berhasil disimpan permanen ke database Excel.")
            else:
                st.warning(msg)

        if delete_changes:
            ok, msg = delete_selected(edited_work)
            if ok:
                if "data_center_cache" in st.session_state:
                    st.session_state.data_center_cache.clear()
                st.success("Baris terpilih berhasil dihapus dari database Excel.")
                st.rerun()
            else:
                st.warning(msg)

    st.markdown("<div class='como-section-title'>FILTER RESULT TABLE</div>", unsafe_allow_html=True)
    st.dataframe(filtered_display, use_container_width=True, height=360, hide_index=True)

    with st.expander("Open Sheet", expanded=False):
        st.caption(f"File database: {APP_DATABASE_PATH.name}")
        if st.button("Open File Excel", use_container_width=True):
            try:
                os.startfile(APP_DATABASE_PATH)  # type: ignore[attr-defined]
                st.success("File Excel berhasil dibuka.")
            except Exception as e:
                st.error(f"Gagal membuka file Excel: {e}")