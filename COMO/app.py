import streamlit as st
import pandas as pd
import calendar
import json
import os
import mimetypes
import base64
import re
import shutil
from datetime import date, datetime
from io import BytesIO
from pathlib import Path

DATA_DIR = Path("data")

def ensure_data_dir():
    """Ensure the data directory exists."""
    DATA_DIR.mkdir(parents=True, exist_ok=True)
STATUS_INPUT_COLUMN = "Status_Input"
STATUS_UPDATED_AT_COLUMN = "Status_Updated_At"
STATUS_UPDATED_BY_COLUMN = "Status_Updated_By"
STATUS_INPUT_DONE = "Selesai"
STATUS_INPUT_OPEN = "Open"
STATUS_INPUT_COLORS = {
    STATUS_INPUT_OPEN: "rgba(253, 224, 71, 0.28)",
    STATUS_INPUT_DONE: "rgba(34, 197, 94, 0.28)",
}
def inject_styles(accessibility_mode: bool = False) -> None:
    css_path = "vale_custom.css"
    try:
        with open(css_path, "r", encoding="utf-8") as f:
            css = f.read()
        st.markdown(f"<style>{css}</style>", unsafe_allow_html=True)
    except Exception as e:
        st.warning(f"Gagal load CSS: {e}")

    sanitized = {"accessible_mode": bool(current.get("accessible_mode", False))}
    try:
        UI_PREFS_PATH.write_text(json.dumps(sanitized, ensure_ascii=True, indent=2), encoding="utf-8")
    except Exception:
        # Keep UI responsive even when preference write fails.
        pass


def ensure_database_single_source() -> None:
    """Keep one active database file so app view and manual Excel edits stay in sync."""
    ensure_data_dir()
    app_exists = APP_DATABASE_PATH.exists()
    legacy_exists = LEGACY_DATABASE_PATH.exists()

    if not app_exists and legacy_exists:
        shutil.copy2(LEGACY_DATABASE_PATH, APP_DATABASE_PATH)
        return

    if app_exists and legacy_exists:
        try:
            app_stat = APP_DATABASE_PATH.stat()
            legacy_stat = LEGACY_DATABASE_PATH.stat()
            # If legacy is newer, promote it to the active file.
            if legacy_stat.st_mtime_ns > app_stat.st_mtime_ns:
                shutil.copy2(LEGACY_DATABASE_PATH, APP_DATABASE_PATH)
        except Exception:
            # Ignore compatibility sync issues and continue with active file.
            pass


def normalize_status_input(raw: object) -> str:
    text = str(raw).strip().lower()
    if text in {"selesai", "done", "closed", "complete", "completed", "1", "true", "yes", "y"}:
        return STATUS_INPUT_DONE
    return STATUS_INPUT_OPEN


def ensure_daily_status_fields(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    if STATUS_INPUT_COLUMN not in out.columns:
        out[STATUS_INPUT_COLUMN] = STATUS_INPUT_OPEN
    out[STATUS_INPUT_COLUMN] = out[STATUS_INPUT_COLUMN].apply(normalize_status_input)

    if STATUS_UPDATED_AT_COLUMN not in out.columns:
        out[STATUS_UPDATED_AT_COLUMN] = ""
    out[STATUS_UPDATED_AT_COLUMN] = out[STATUS_UPDATED_AT_COLUMN].fillna("").astype(str)

    if STATUS_UPDATED_BY_COLUMN not in out.columns:
        out[STATUS_UPDATED_BY_COLUMN] = ""
    out[STATUS_UPDATED_BY_COLUMN] = out[STATUS_UPDATED_BY_COLUMN].fillna("").astype(str)
    return out


def read_excel_sheet_if_exists(path: Path, sheet_name: str) -> pd.DataFrame:
    if not path.exists():
        return pd.DataFrame()

    try:
        workbook = pd.ExcelFile(path)
        if sheet_name not in workbook.sheet_names:
            return pd.DataFrame()
        return pd.read_excel(path, sheet_name=sheet_name)
    except Exception:
        return pd.DataFrame()


def _series_effectively_empty(series: pd.Series) -> bool:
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


def _cleanup_unused_columns(df: pd.DataFrame, sheet_name: str) -> pd.DataFrame:
    cleaned = df.copy()
    if cleaned.index.name == "ROW_ID":
        cleaned = cleaned.reset_index(drop=True)

    cleaned = cleaned.loc[:, ~cleaned.columns.duplicated()]
    cleaned = cleaned[[c for c in cleaned.columns if not str(c).startswith("Unnamed:")]]

    # ROW_ID is only required for editable data-center sheets.
    if sheet_name in {"DAILY_SOS", "COMO_LOG"}:
        if "ROW_ID" not in cleaned.columns:
            cleaned["ROW_ID"] = [uuid4().hex for _ in range(len(cleaned))]
        cleaned["ROW_ID"] = cleaned["ROW_ID"].astype(str).str.strip().replace("", pd.NA)
        missing_mask = cleaned["ROW_ID"].isna()
        if missing_mask.any():
            cleaned.loc[missing_mask, "ROW_ID"] = [uuid4().hex for _ in range(int(missing_mask.sum()))]
    else:
        cleaned = cleaned.drop(columns=["ROW_ID"], errors="ignore")

    if sheet_name == "DAILY_SOS":
        obsolete_check_cols = [c for c in cleaned.columns if str(c).strip().upper().startswith("CHECK")]
        if obsolete_check_cols:
            cleaned = cleaned.drop(columns=obsolete_check_cols, errors="ignore")
        cleaned = ensure_daily_status_fields(cleaned)

    return cleaned


def load_persistent_table(sheet_name: str) -> pd.DataFrame:
    ensure_data_dir()
    ensure_database_single_source()
    table = read_excel_sheet_if_exists(APP_DATABASE_PATH, sheet_name)

    if table.empty:
        fallback_csv = {
            "DAILY_SOS": DAILY_LOG_PATH,
            "COMO_LOG": COMO_LOG_PATH,
            "WEEKLY_SCHEDULE": WEEKLY_SCHEDULE_PATH,
        }.get(sheet_name)
        if fallback_csv and fallback_csv.exists():
            try:
                table = pd.read_csv(fallback_csv)
            except Exception:
                table = pd.DataFrame()

    if table.empty:
        return pd.DataFrame()

    table = _cleanup_unused_columns(table, sheet_name)
    if "ROW_ID" in table.columns:
        table = table.set_index("ROW_ID", drop=False)
    return table


def load_como_tables() -> pd.DataFrame:
    """Load COMO log records from per-unit sheets, with legacy COMO_LOG fallback."""
    frames: list[pd.DataFrame] = []

    for sheet_name in [*COMO_SHEETS, "COMO_LOG"]:
        table = load_persistent_table(sheet_name)
        if table.empty:
            continue

        out = table.copy()
        if out.index.name == "ROW_ID":
            out = out.reset_index(drop=True)

        if "TEMPLATE_SHEET" not in out.columns:
            out["TEMPLATE_SHEET"] = sheet_name if sheet_name in COMO_SHEETS else ""
        elif sheet_name in COMO_SHEETS:
            out["TEMPLATE_SHEET"] = (
                out["TEMPLATE_SHEET"]
                .astype(str)
                .str.strip()
                .replace("", sheet_name)
            )

        # Keep view filters stable even when records are split per-unit sheet.
        out["SOURCE"] = "COMO_LOG"
        frames.append(out)

    if not frames:
        return pd.DataFrame()

    merged = pd.concat(frames, ignore_index=True, sort=False)
    return filter_to_legend_units(merged)


def cleanup_database_unused_columns() -> None:
    """Drop obsolete columns from database sheets once per app session."""
    ensure_data_dir()
    sync_excel_database()

    for sheet_name, _ in get_database_sheet_options():
        table = read_excel_sheet_if_exists(APP_DATABASE_PATH, sheet_name)
        if table.empty:
            continue
        cleaned = _cleanup_unused_columns(table, sheet_name)
        if sheet_name in {"DAILY_SOS", "COMO_LOG", "WEEKLY_SCHEDULE", *COMO_SHEETS}:
            cleaned = filter_to_legend_units(cleaned)
        if not cleaned.equals(table):
            save_to_excel(sheet_name, cleaned)

    legacy_csv_map = {
        "DAILY_SOS": DAILY_LOG_PATH,
        "COMO_LOG": COMO_LOG_PATH,
        "WEEKLY_SCHEDULE": WEEKLY_SCHEDULE_PATH,
    }
    for sheet_name, csv_path in legacy_csv_map.items():
        if not csv_path.exists():
            continue

        try:
            table = pd.read_csv(csv_path)
        except Exception:
            continue

        if table.empty:
            continue

        cleaned = _cleanup_unused_columns(table, sheet_name)
        if sheet_name in {"DAILY_SOS", "COMO_LOG", "WEEKLY_SCHEDULE", *COMO_SHEETS}:
            cleaned = filter_to_legend_units(cleaned)

        if not cleaned.equals(table):
            cleaned.to_csv(csv_path, index=False)



def load_legend_data() -> pd.DataFrame:
    def _is_valid_unit_id(value: str) -> bool:
        if not value:
            return False
        if value in {"", "NONE", "NAN", "NAT", "NULL", "-"}:
            return False
        if len(value) < 3 or len(value) > 20:
            return False
        if not any(ch.isdigit() for ch in value):
            return False
        return bool(re.fullmatch(r"[A-Z]{1,4}[A-Z0-9/.-]*", value))

    def _normalize_legend_df(raw_legend: pd.DataFrame) -> pd.DataFrame:
        if raw_legend is None or raw_legend.empty:
            return pd.DataFrame(columns=["UNIT_ID", "TYPE_UNIT", "LOCATION"])

        normalized_map = {str(col).strip().upper(): col for col in raw_legend.columns}

        unit_col = None
        for candidate in ["UNIT_ID", "UNIT", "UNIT ID", "UNITID"]:
            if candidate in normalized_map:
                unit_col = normalized_map[candidate]
                break
        if unit_col is None:
            return pd.DataFrame(columns=["UNIT_ID", "TYPE_UNIT", "LOCATION"])

        type_col = None
        for candidate in ["TYPE_UNIT", "TYPE", "TYPE UNIT"]:
            if candidate in normalized_map:
                type_col = normalized_map[candidate]
                break

        location_col = None
        for candidate in ["LOCATION", "LOKASI"]:
            if candidate in normalized_map:
                location_col = normalized_map[candidate]
                break

        out = pd.DataFrame(index=raw_legend.index)
        out["UNIT_ID"] = (
            raw_legend[unit_col]
            .astype(str)
            .str.upper()
            .str.replace(r"\s+", "", regex=True)
        )
        out["TYPE_UNIT"] = (
            raw_legend[type_col].astype(str).str.strip().str.upper() if type_col is not None else ""
        )
        out["LOCATION"] = raw_legend[location_col].astype(str).str.strip() if location_col is not None else ""

        out = out[out["UNIT_ID"].apply(_is_valid_unit_id)]
        out = out.drop_duplicates(subset=["UNIT_ID"], keep="first").reset_index(drop=True)
        return out[["UNIT_ID", "TYPE_UNIT", "LOCATION"]]

    if COMO_TEMPLATE_PATH.exists():
        try:
            raw_legend = pd.read_excel(COMO_TEMPLATE_PATH, sheet_name="LEGEND", header=None)
            if not raw_legend.empty:
                extracted_records: list[dict] = []
                for row_idx in range(raw_legend.shape[0]):
                    for col_idx in range(raw_legend.shape[1] - 1):
                        left = "" if pd.isna(raw_legend.iat[row_idx, col_idx]) else str(raw_legend.iat[row_idx, col_idx]).strip().upper()
                        right = "" if pd.isna(raw_legend.iat[row_idx, col_idx + 1]) else str(raw_legend.iat[row_idx, col_idx + 1]).strip().upper()
                        if left != "UNIT" or right != "TYPE":
                            continue

                        for data_row in range(row_idx + 1, raw_legend.shape[0]):
                            unit_raw = "" if pd.isna(raw_legend.iat[data_row, col_idx]) else str(raw_legend.iat[data_row, col_idx])
                            type_raw = "" if pd.isna(raw_legend.iat[data_row, col_idx + 1]) else str(raw_legend.iat[data_row, col_idx + 1])
                            if str(unit_raw).strip() == "":
                                continue

                            extracted_records.append(
                                {
                                    "UNIT": unit_raw,
                                    "TYPE": type_raw,
                                }
                            )

                if extracted_records:
                    extracted_df = pd.DataFrame(extracted_records)
                    normalized_extracted = _normalize_legend_df(extracted_df)
                    if not normalized_extracted.empty:
                        return normalized_extracted
        except Exception:
            pass

    if LEGEND_PATH.exists():
        try:
            legend_df = _normalize_legend_df(pd.read_excel(LEGEND_PATH))
            if not legend_df.empty:
                return legend_df
        except Exception:
            pass

    history_df = load_history_from_excel()
    if not history_df.empty:
        cols = [c for c in ["UNIT_ID", "TYPE_UNIT", "LOCATION"] if c in history_df.columns]
        if cols:
            fallback = history_df[cols].copy()
            fallback = fallback.drop_duplicates().reset_index(drop=True)
            return fallback

    return pd.DataFrame(columns=["UNIT_ID", "TYPE_UNIT", "LOCATION"])


@st.cache_data(show_spinner=False)
def get_legend_unit_ids() -> tuple[str, ...]:
    legend = load_legend_data()
    if legend.empty or "UNIT_ID" not in legend.columns:
        return tuple()

    return tuple(to_sorted_unit_list(normalize_unit_candidates(legend["UNIT_ID"])))


def filter_to_legend_units(df: pd.DataFrame, unit_columns: list[str] | None = None) -> pd.DataFrame:
    if df is None:
        return pd.DataFrame()
    if df.empty:
        return df.copy()

    legend_units = set(get_legend_unit_ids())
    if not legend_units:
        return df.copy()

    candidates = unit_columns or ["UNIT_ID", "UNIT", "UNIT ID", "UNITID"]
    normalized_lookup = {str(col).strip().upper(): col for col in df.columns}
    source_col = None
    for name in candidates:
        key = str(name).strip().upper()
        if key in normalized_lookup:
            source_col = normalized_lookup[key]
            break

    if source_col is None:
        return df.copy()

    out = df.copy()
    normalized_units = normalize_unit_candidates(out[source_col].astype(str))
    keep_mask = normalized_units.isin(legend_units)
    out = out.loc[keep_mask].copy()
    if out.empty:
        return out

    normalized_units = normalized_units.loc[keep_mask]
    out[source_col] = normalized_units.values
    if source_col != "UNIT_ID" and "UNIT_ID" in out.columns:
        out["UNIT_ID"] = normalized_units.values

    return out.reset_index(drop=True)


def _standardize_history_columns(raw: pd.DataFrame) -> pd.DataFrame:
    if raw.empty:
        return pd.DataFrame()

    normalized_lookup = {str(col).strip().upper(): col for col in raw.columns}
    standardized = pd.DataFrame(index=raw.index)

    for target_col, aliases in TEMPLATE_COLUMN_MAP.items():
        source_col = None
        for alias in aliases:
            if alias in normalized_lookup:
                source_col = normalized_lookup[alias]
                break
        standardized[target_col] = raw[source_col] if source_col is not None else pd.NA

    if "DATE" in standardized.columns:
        standardized["DATE"] = pd.to_datetime(standardized["DATE"], errors="coerce")
    if "WEEK" in standardized.columns:
        standardized["WEEK"] = pd.to_numeric(standardized["WEEK"], errors="coerce").astype("Int64")

    if "YEAR" in standardized.columns:
        year_numeric = pd.to_numeric(standardized["YEAR"], errors="coerce")
        if "DATE" in standardized.columns:
            standardized["YEAR"] = year_numeric.fillna(standardized["DATE"].dt.year).astype("Int64")
        else:
            standardized["YEAR"] = year_numeric.astype("Int64")

    return standardized


def resolve_pm_type_options(selected_sheet: str, selected_type: str, templates: dict) -> list[str]:
    if not templates:
        return []

    target_sheet = str(selected_sheet).strip().upper()
    target_type = str(selected_type).strip().upper()
    merged: list[str] = []

    if target_sheet in templates:
        merged.extend(templates[target_sheet].get("pm_types", []))

    for _, meta in templates.items():
        type_set = {str(t).strip().upper() for t in meta.get("types", [])}
        if target_type in type_set:
            merged.extend(meta.get("pm_types", []))

    if not merged:
        return []

    return list(dict.fromkeys([str(v).strip() for v in merged if str(v).strip()]))


def _history_template_signature() -> str:
    if not COMO_TEMPLATE_PATH.exists():
        return "missing"
    stat = COMO_TEMPLATE_PATH.stat()
    return f"{stat.st_mtime_ns}:{stat.st_size}"


@st.cache_data(show_spinner=False)
def _load_history_from_excel_cached(_template_signature: str) -> pd.DataFrame:
    if not COMO_TEMPLATE_PATH.exists():
        return pd.DataFrame()

    workbook = pd.ExcelFile(COMO_TEMPLATE_PATH)
    sheets = [s for s in workbook.sheet_names if s in COMO_SHEETS or s == "RESAMPLE"]
    history_frames = []

    for sheet in sheets:
        raw = pd.read_excel(COMO_TEMPLATE_PATH, sheet_name=sheet)
        raw = raw.loc[:, [c for c in raw.columns if not str(c).startswith("Unnamed:")]]
        if raw.empty:
            continue

        standardized = _standardize_history_columns(raw)
        standardized["TEMPLATE_SHEET"] = sheet
        standardized["SOURCE"] = "HISTORY_EXCEL"
        history_frames.append(standardized)

    if not history_frames:
        return pd.DataFrame()

    merged = pd.concat(history_frames, ignore_index=True, sort=False)

    for col in ["UNIT_ID", "TYPE_UNIT", "LOCATION", "ENG_SOS", "FILTER_RATING", "PLUG_RATING"]:
        if col in merged.columns:
            merged[col] = merged[col].astype(str).str.strip()

    return merged


def load_history_from_excel() -> pd.DataFrame:
    """Load template history with cache invalidation when template file is updated."""
    return _load_history_from_excel_cached(_history_template_signature())


def _most_frequent_non_empty(series: pd.Series, default: str = "") -> str:
    if series is None:
        return default
    cleaned = series.dropna().astype(str).str.strip()
    cleaned = cleaned[cleaned != ""]
    if cleaned.empty:
        return default
    return cleaned.value_counts().index[0]


def normalize_unit_candidates(candidates: pd.Series) -> pd.Series:
    """Normalize unit candidates without dropping valid non-alphanumeric IDs."""
    if candidates is None or candidates.empty:
        return pd.Series(dtype=str)

    cleaned = candidates.astype(str).str.upper()
    # Collapse all whitespace (space/newline/tab) so IDs like "CA 0012" stay consistent.
    cleaned = cleaned.str.replace(r"\s+", "", regex=True)
    cleaned = cleaned[~cleaned.isin(["", "NONE", "NAN", "NAT", "NULL", "-"])]
    return cleaned


def to_sorted_unit_list(cleaned_units: pd.Series) -> list[str]:
    """Convert any unit series into a stable sorted string list."""
    if cleaned_units is None or cleaned_units.empty:
        return []

    values: list[str] = []
    for raw in cleaned_units.dropna().tolist():
        unit = str(raw).strip().upper()
        unit = "".join(unit.split())
        if unit in {"", "NONE", "NAN", "NAT", "NULL", "-"}:
            continue
        values.append(unit)

    return sorted(dict.fromkeys(values))


def load_master_data() -> pd.DataFrame:
    ensure_data_dir()
    history_df = load_history_from_excel()
    if not history_df.empty:
        df = history_df
    elif MASTER_PATH.exists():
        df = pd.read_excel(MASTER_PATH)
    else:
        df = pd.DataFrame()

    if "DATE" in df.columns:
        df["DATE"] = pd.to_datetime(df["DATE"], errors="coerce")

    for needed in ["ENG_SOS", "LOCATION", "UNIT_ID"]:
        if needed not in df.columns:
            df[needed] = None

    return filter_to_legend_units(df)


def resolve_unit_profile(unit_id: str, legend: pd.DataFrame, history: pd.DataFrame) -> dict:
    uid = str(unit_id).strip().upper()

    type_unit = ""
    location = ""

    if not history.empty and "UNIT_ID" in history.columns:
        h = history.copy()
        h_uid = h["UNIT_ID"].astype(str).str.strip().str.upper()
        h = h[h_uid == uid]
        if not h.empty:
            if "TYPE_UNIT" in h.columns:
                type_unit = _most_frequent_non_empty(h["TYPE_UNIT"], default=type_unit)
            if "LOCATION" in h.columns:
                location = _most_frequent_non_empty(h["LOCATION"], default=location)

    if (not type_unit or not location) and not legend.empty and "UNIT_ID" in legend.columns:
        l = legend.copy()
        l_uid = l["UNIT_ID"].astype(str).str.strip().str.upper()
        l = l[l_uid == uid]
        if not l.empty:
            if not type_unit and "TYPE_UNIT" in l.columns:
                type_unit = _most_frequent_non_empty(l["TYPE_UNIT"], default=type_unit)
            if not location and "LOCATION" in l.columns:
                location = _most_frequent_non_empty(l["LOCATION"], default=location)

    return {"TYPE_UNIT": type_unit, "LOCATION": location}


def load_legacy_unit_ids() -> list[str]:
    paths = [DAILY_LOG_PATH, COMO_LOG_PATH, WEEKLY_SCHEDULE_PATH]
    candidates = pd.Series(dtype=str)
    unit_col_candidates = ["UNIT_ID", "UNIT", "UNIT ID", "UNITID"]

    # Include current Excel database sheets so newly entered units are not missed.
    for sheet_name in ["DAILY_SOS", "COMO_LOG", "WEEKLY_SCHEDULE", *COMO_SHEETS]:
        try:
            table = load_persistent_table(sheet_name)
        except Exception:
            table = pd.DataFrame()

        if table.empty:
            continue

        normalized_map = {str(col).strip().upper(): col for col in table.columns}
        selected_col = None
        for name in unit_col_candidates:
            if name in normalized_map:
                selected_col = normalized_map[name]
                break

        if selected_col is None:
            continue

        candidates = pd.concat([candidates, table[selected_col].astype(str)], ignore_index=True)

    for path in paths:
        if not path.exists():
            continue
        try:
            df = pd.read_csv(path)
        except Exception:
            continue

        if df.empty:
            continue

        normalized_map = {str(col).strip().upper(): col for col in df.columns}
        selected_col = None
        for name in unit_col_candidates:
            if name in normalized_map:
                selected_col = normalized_map[name]
                break

        if selected_col is None:
            continue

        candidates = pd.concat([candidates, df[selected_col].astype(str)], ignore_index=True)

    if candidates.empty:
        return []

    cleaned = normalize_unit_candidates(candidates)
    return to_sorted_unit_list(cleaned)


def build_unit_options(history: pd.DataFrame, legend: pd.DataFrame) -> list[str]:
    # When LEGEND is available, keep UNIT_ID options strictly aligned with that sheet.
    if not legend.empty and "UNIT_ID" in legend.columns:
        legend_only = to_sorted_unit_list(normalize_unit_candidates(legend["UNIT_ID"]))
        if legend_only:
            return legend_only

    candidates = pd.Series(dtype=str)
    template_history = load_history_from_excel()
    if not template_history.empty and "UNIT_ID" in template_history.columns:
        candidates = pd.concat([candidates, template_history["UNIT_ID"].astype(str)], ignore_index=True)

    if not history.empty and "UNIT_ID" in history.columns:
        candidates = pd.concat([candidates, history["UNIT_ID"].astype(str)], ignore_index=True)
    if not legend.empty and "UNIT_ID" in legend.columns:
        candidates = pd.concat([candidates, legend["UNIT_ID"].astype(str)], ignore_index=True)
    legacy_ids = load_legacy_unit_ids()
    if legacy_ids:
        candidates = pd.concat([candidates, pd.Series(legacy_ids, dtype=str)], ignore_index=True)

    cleaned = normalize_unit_candidates(candidates)
    return to_sorted_unit_list(cleaned)


def pick_default_sheet(selected_type: str, templates: dict) -> str:
    if not templates:
        return "DOZER"

    selected_type_norm = str(selected_type).strip().upper()
    for sheet, meta in templates.items():
        type_set = {str(t).strip().upper() for t in meta.get("types", [])}
        if selected_type_norm in type_set:
            return sheet

    return list(templates.keys())[0]


def resolve_template_sheet_for_unit(unit_id: str, type_unit: str, templates: dict, history: pd.DataFrame) -> str:
    if not templates:
        return "MANUAL"

    allowed_sheets = list(templates.keys())
    uid = str(unit_id).strip().upper()

    if not history.empty and {"UNIT_ID", "TEMPLATE_SHEET"}.issubset(history.columns):
        h = history.copy()
        h_uid = h["UNIT_ID"].astype(str).str.strip().str.upper()
        h = h[h_uid == uid]
        if not h.empty:
            sheets = h["TEMPLATE_SHEET"].astype(str).str.strip().str.upper()
            sheets = sheets[sheets.isin(allowed_sheets)]
            non_resample = sheets[sheets != "RESAMPLE"]
            if not non_resample.empty:
                return non_resample.value_counts().index[0]
            if not sheets.empty:
                return sheets.value_counts().index[0]

    prefix = ""
    for ch in uid:
        if ch.isalpha():
            prefix += ch
        else:
            break

    prefix_map = {
        "HM": "HAULMASTER",
        "WL": "LOADER",
        "DZ": "DOZER",
        "GD": "GRADER",
        "HE": "EXCAVATOR",
        "DR": "EXCAVATOR",
        "TR": "TRUCK",
        "HT": "TRUCK",
        "CA": "COMPACTOR",
        "CU": "COMPACTOR",
    }
    mapped = prefix_map.get(prefix, "")
    if mapped in allowed_sheets:
        return mapped

    return pick_default_sheet(type_unit, templates)


def get_database_sheet_options() -> list[tuple[str, str]]:
    return [
        ("DAILY_SOS", "Daily SOS"),
        ("COMO_LOG", "Como Log (Legacy)"),
        ("WEEKLY_SCHEDULE", "Weekly Schedule"),
        ("DOZER", "Dozer"),
        ("LOADER", "Loader"),
        ("HAULMASTER", "Haulmaster"),
        ("GRADER", "Grader"),
        ("EXCAVATOR", "Excavator"),
        ("TRUCK", "Truck"),
        ("COMPACTOR", "Compactor"),
    ]


def refresh_public_database_copy() -> None:
    """Mirror active DB to legacy path for backward compatibility."""
    try:
        if APP_DATABASE_PATH.exists():
            shutil.copy2(APP_DATABASE_PATH, LEGACY_DATABASE_PATH)
    except PermissionError:
        # Ignore copy failure if the destination file is currently opened by Excel.
        pass
    except Exception:
        # Keep core save flow robust even if mirror copy fails.
        pass


def save_to_excel(sheet_name: str, df: pd.DataFrame) -> bool:
    """Save dataframe directly to Excel sheet.

    Returns True on success, False when workbook is locked or save fails.
    """
    ensure_data_dir()

    try:
        clean_df = _cleanup_unused_columns(df, sheet_name)
        if sheet_name in {"DAILY_SOS", "COMO_LOG", "WEEKLY_SCHEDULE", *COMO_SHEETS}:
            clean_df = filter_to_legend_units(clean_df)

        # Read existing workbook to preserve other sheets
        if APP_DATABASE_PATH.exists():
            with pd.ExcelWriter(APP_DATABASE_PATH, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                clean_df.to_excel(writer, index=False, sheet_name=sheet_name)
        else:
            # Create new workbook with all sheets
            with pd.ExcelWriter(APP_DATABASE_PATH, engine="openpyxl") as writer:
                clean_df.to_excel(writer, index=False, sheet_name=sheet_name)

        refresh_public_database_copy()

        st.cache_data.clear()
        st.session_state["db_last_sync_ok"] = True
        st.session_state["db_last_sync_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        st.session_state["db_last_sync_msg"] = f"Sheet {sheet_name} tersimpan permanen."
        return True
    except PermissionError:
        st.session_state["db_last_sync_ok"] = False
        st.session_state["db_last_sync_msg"] = "Gagal simpan: file Excel terkunci/terbuka."
        st.error(
            "Gagal simpan ke Excel karena file sedang terbuka/terkunci. "
            "Tutup file como_database.xlsx dulu, lalu coba simpan lagi."
        )
        return False
    except Exception as e:
        st.session_state["db_last_sync_ok"] = False
        st.session_state["db_last_sync_msg"] = f"Gagal simpan: {e}"
        st.error(f"Gagal simpan ke Excel: {e}")
        return False


def sync_excel_database() -> None:
    """Ensure all required sheets exist in Excel database."""
    ensure_data_dir()
    ensure_database_single_source()
    if not APP_DATABASE_PATH.exists():
        try:
            # Create empty database with required sheets
            with pd.ExcelWriter(APP_DATABASE_PATH, engine="openpyxl") as writer:
                for sheet_name, _ in get_database_sheet_options():
                    pd.DataFrame().to_excel(writer, index=False, sheet_name=sheet_name)
            refresh_public_database_copy()
            st.session_state["db_last_sync_ok"] = True
            st.session_state["db_last_sync_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            st.session_state["db_last_sync_msg"] = "Database Excel berhasil dibuat."
        except PermissionError:
            st.session_state["db_last_sync_ok"] = False
            st.session_state["db_last_sync_msg"] = "Database Excel terkunci."
            st.error(
                "Database Excel sedang terkunci. Tutup file como_database.xlsx dulu, "
                "lalu refresh aplikasi."
            )
            return
    # Do not clear cache on every rerun; this causes repetitive loading flicker.


def append_row_to_csv(sheet_name: str, row: dict) -> bool:
    """Append a row to Excel sheet."""
    ensure_data_dir()
    sync_excel_database()
    
    df = load_persistent_table(sheet_name)
    if df.empty:
        df = pd.DataFrame([row])
    else:
        # Keep existing ROW_ID column and drop index to avoid duplicate ROW_ID insertion.
        if df.index.name == "ROW_ID":
            df = df.reset_index(drop=True)
        df = pd.concat([df, pd.DataFrame([row])], ignore_index=True)
    
    return save_to_excel(sheet_name, df)


def serialize_components(components: list[str]) -> str:
    cleaned = [str(c).strip() for c in components if str(c).strip()]
    return " | ".join(cleaned)


def parse_components(raw_value: object) -> list[str]:
    if raw_value is None or pd.isna(raw_value):
        return []
    parts = [p.strip() for p in str(raw_value).split("|")]
    parts = [p for p in parts if p]
    return list(dict.fromkeys(parts))


def pick_column_by_alias(df: pd.DataFrame, aliases: list[str]) -> str | None:
    normalized = {str(col).strip().upper(): col for col in df.columns}
    for alias in aliases:
        key = str(alias).strip().upper()
        if key in normalized:
            return normalized[key]
    return None


def normalize_weekly_schedule_layout(schedule: pd.DataFrame) -> pd.DataFrame:
    """Normalize weekly schedule columns to planning format used by Excel copy-paste."""
    if schedule is None or schedule.empty:
        return pd.DataFrame()

    out = schedule.copy()

    # Canonicalize user-edited Excel headers (extra spaces / alias variants).
    alias_groups = {
        "TAHUN": ["TAHUN", "YEAR"],
        "WEEK": ["WEEK", "MINGGU"],
        "LOKASI": ["LOKASI", "LOCATION"],
        "TYPE UNIT": ["TYPE UNIT", "TYPE_UNIT", "TYPE"],
        "UNIT": ["UNIT", "UNIT ID", "UNIT_ID", "UNITID"],
        "DATE": ["DATE", "SCHEDULE_DATE", "TANGGAL SCHEDULE", "TANGGAL AUTOMATIC"],
        "PM": ["PM", "PM TYPE", "PM_TYPE", "TIPE PM", "TYPE PM"],
        "PMO": ["PMO"],
    }

    for target, aliases in alias_groups.items():
        source = pick_column_by_alias(out, aliases)
        if source is None:
            continue
        if target not in out.columns:
            out[target] = out[source]
            continue

        # Keep existing target values, but backfill blanks from alias source.
        target_blank = out[target].isna() | (out[target].astype(str).str.strip() == "")
        out.loc[target_blank, target] = out.loc[target_blank, source]

    rename_map = {
        "YEAR": "TAHUN",
        "LOKASI": "LOKASI",
        "LOCATION": "LOKASI",
        "TYPE_UNIT": "TYPE UNIT",
        "TYPE UNIT": "TYPE UNIT",
        "UNIT_ID": "UNIT",
        "UNIT ID": "UNIT",
        "UNITID": "UNIT",
        "PM_TYPE": "PM",
        "PM TYPE": "PM",
        "DATE": "DATE",
        "SCHEDULE_DATE": "DATE",
        "TANGGAL SCHEDULE": "DATE",
        "TANGGAL AUTOMATIC": "DATE",
    }

    actual_rename = {}
    for src, dst in rename_map.items():
        if src in out.columns and dst not in out.columns:
            actual_rename[src] = dst
    if actual_rename:
        out = out.rename(columns=actual_rename)

    required_cols = [
        "TAHUN",
        "WEEK",
        "LOKASI",
        "TYPE UNIT",
        "UNIT",
        "DATE",
        "PM",
        "PMO",
    ]
    meta_cols = ["USED_IN_COMO", "USED_AT", "USED_BY", "COMO_LOG_DATE", "SOURCE", "UPDATED_AT"]

    for col in required_cols:
        if col not in out.columns:
            out[col] = ""
    for col in meta_cols:
        if col not in out.columns:
            out[col] = ""

    out["UNIT"] = out["UNIT"].astype(str).str.upper().str.replace(r"\s+", "", regex=True)
    out = out[~out["UNIT"].isin(["", "NONE", "NAN", "NAT", "NULL", "-"])]

    out["WEEK"] = pd.to_numeric(out["WEEK"], errors="coerce").astype("Int64")
    out = out[out["WEEK"].notna()]

    out["USED_IN_COMO"] = (
        out["USED_IN_COMO"].astype(str).str.strip().str.upper().replace({"": "NO", "NAN": "NO", "NONE": "NO"})
    )

    # Provide internal alias columns for existing logic compatibility.
    out["UNIT_ID"] = out["UNIT"]
    out["PM_TYPE"] = out["PM"].astype(str).str.strip()
    out["TYPE_UNIT"] = out["TYPE UNIT"].astype(str).str.strip()
    out["LOCATION"] = out["LOKASI"].astype(str).str.strip()

    if "DATE" in out.columns:
        out["DATE"] = pd.to_datetime(out["DATE"], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")
    # Remove only legacy aliases that should collapse into DATE.
    out = out.drop(columns=["TANGGAL AUTOMATIC", "TANGGAL SCHEDULE", "SCHEDULE_DATE", "HMU", "TANGGAL EKSEKUSI"], errors="ignore")

    ordered_front = required_cols + meta_cols
    internal_alias = ["UNIT_ID", "PM_TYPE", "TYPE_UNIT", "LOCATION"]
    remainder = [c for c in out.columns if c not in ordered_front + internal_alias]
    return out[ordered_front + internal_alias + remainder]


def to_weekly_schedule_storage_df(schedule: pd.DataFrame) -> pd.DataFrame:
    """Drop internal alias columns before persisting WEEKLY_SCHEDULE sheet."""
    if schedule is None or schedule.empty:
        return pd.DataFrame()

    drop_cols = ["UNIT_ID", "PM_TYPE", "TYPE_UNIT", "LOCATION", "ROW_ID", "HMU", "TANGGAL EKSEKUSI"]
    out = schedule.drop(columns=drop_cols, errors="ignore").copy()

    required_cols = [
        "TAHUN",
        "WEEK",
        "LOKASI",
        "TYPE UNIT",
        "UNIT",
        "DATE",
        "PM",
        "PMO",
    ]
    meta_cols = ["USED_IN_COMO", "USED_AT", "USED_BY", "COMO_LOG_DATE", "SOURCE", "UPDATED_AT"]
    for col in required_cols + meta_cols:
        if col not in out.columns:
            out[col] = ""

    ordered_front = required_cols + meta_cols
    remainder = [c for c in out.columns if c not in ordered_front]
    return out[ordered_front + remainder]


def read_weekly_schedule() -> pd.DataFrame:
    ensure_data_dir()
    sync_excel_database()
    schedule = load_persistent_table("WEEKLY_SCHEDULE")
    if schedule.empty:
        return pd.DataFrame()

    normalized = normalize_weekly_schedule_layout(schedule)
    normalized = filter_to_legend_units(normalized, ["UNIT_ID", "UNIT"])
    # Do not persist on read: keep Excel formatting (column width/colors/styles) untouched.
    return normalized


def upsert_weekly_schedule(row: dict) -> bool:
    ensure_data_dir()
    sync_excel_database()
    schedule = read_weekly_schedule()

    row = row.copy()
    row.setdefault("USED_IN_COMO", "NO")
    row.setdefault("USED_AT", "")
    row.setdefault("USED_BY", "")
    row.setdefault("COMO_LOG_DATE", "")
    row.setdefault("DATE", date.today().strftime("%Y-%m-%d"))
    row.setdefault("TANGGAL EKSEKUSI", "")

    if schedule.empty:
        updated = pd.DataFrame([row])
    else:
        # ROW_ID is already present as a column for indexed tables.
        if schedule.index.name == "ROW_ID":
            schedule = schedule.reset_index(drop=True)
        
        uid = str(row.get("UNIT_ID", "")).strip().upper()
        week = int(row.get("WEEK", 0))
        unit_series = schedule.get("UNIT_ID", pd.Series(["" for _ in range(len(schedule))]))
        week_series = schedule.get("WEEK", pd.Series([pd.NA for _ in range(len(schedule))]))

        unit_mask = unit_series.astype(str).str.strip().str.upper() == uid
        week_mask = pd.to_numeric(week_series, errors="coerce").fillna(-1).astype(int) == week
        updated = pd.concat([schedule.loc[~(unit_mask & week_mask)], pd.DataFrame([row])], ignore_index=True)

    return save_to_excel("WEEKLY_SCHEDULE", to_weekly_schedule_storage_df(normalize_weekly_schedule_layout(updated)))


def get_weekly_schedule_match(schedule_df: pd.DataFrame, unit_id: str, week_num: int, pm_value: str = "") -> pd.Series | None:
    if schedule_df.empty or not unit_id:
        return None

    uid = str(unit_id).replace(" ", "").upper()
    tmp = schedule_df.copy()
    if "UNIT_ID" not in tmp.columns or "WEEK" not in tmp.columns:
        return None

    unit_mask = tmp["UNIT_ID"].astype(str).str.replace(r"\s+", "", regex=True).str.upper() == uid
    week_mask = pd.to_numeric(tmp["WEEK"], errors="coerce").fillna(-1).astype(int) == int(week_num)
    matched = tmp[unit_mask & week_mask]
    
    pm_norm = str(pm_value).replace(" ", "").upper()
    if pm_norm and "PM" in matched.columns:
        pm_mask = matched["PM"].astype(str).str.replace(r"\s+", "", regex=True).str.upper() == pm_norm
        matched = matched[pm_mask]
        
    if matched.empty:
        return None

    return matched.iloc[-1]


def resolve_weekly_schedule(schedule_df: pd.DataFrame, unit_id: str, week_num: int, pm_value: str = "") -> dict:
    latest = get_weekly_schedule_match(schedule_df, unit_id, week_num, pm_value)
    if latest is None:
        return {}

    def _pick(series: pd.Series, aliases: list[str], default: object = "") -> object:
        for alias in aliases:
            if alias in series.index:
                value = series.get(alias, default)
                if pd.notna(value) and str(value).strip() != "":
                    return value
        normalized_index = {normalize_col(str(col)): col for col in series.index}
        for alias in aliases:
            key = normalize_col(alias)
            if key in normalized_index:
                value = series.get(normalized_index[key], default)
                if pd.notna(value) and str(value).strip() != "":
                    return value
        return default

    return {
        "TAHUN": _pick(latest, ["TAHUN", "YEAR"], ""),
        "WEEK": _pick(latest, ["WEEK", "MINGGU"], ""),
        "DATE": str(_pick(latest, ["DATE", "TANGGAL SCHEDULE", "SCHEDULE_DATE", "TANGGAL AUTOMATIC"], "")).strip(),
        "PM": str(_pick(latest, ["PM", "PM TYPE", "PM_TYPE", "TIPE PM", "TYPE PM"], "")).strip(),
        "COMPONENTS": parse_components(_pick(latest, ["SCHEDULE_COMPONENTS", "COMPONENTS"], "")),
        "NOTE": str(_pick(latest, ["SCHEDULE_NOTE", "NOTE", "NOTES", "CATATAN"], "")).strip(),
        "TYPE_UNIT": str(_pick(latest, ["TYPE_UNIT", "TYPE UNIT", "TYPE"], "")).strip(),
        "LOCATION": str(_pick(latest, ["LOCATION", "LOKASI"], "")).strip(),
        "PMO": _pick(latest, ["PMO"], ""),
    }


def mark_weekly_schedule_used(unit_id: str, week_num: int, como_date: str) -> bool:
    ensure_data_dir()
    sync_excel_database()

    schedule = read_weekly_schedule()
    if schedule.empty or not unit_id:
        return False

    for col in ["USED_IN_COMO", "USED_AT", "USED_BY", "COMO_LOG_DATE"]:
        if col not in schedule.columns:
            schedule[col] = ""
        else:
            schedule[col] = schedule[col].fillna("").astype(str)

    uid = str(unit_id).strip().upper()
    if "UNIT_ID" not in schedule.columns or "WEEK" not in schedule.columns:
        return False

    unit_mask = schedule["UNIT_ID"].astype(str).str.strip().str.upper() == uid
    week_mask = pd.to_numeric(schedule["WEEK"], errors="coerce").fillna(-1).astype(int) == int(week_num)
    matched = schedule[unit_mask & week_mask].copy()
    if matched.empty:
        return False

    row_idx = matched.index[-1]
    schedule.loc[row_idx, "USED_IN_COMO"] = "YES"
    schedule.loc[row_idx, "USED_AT"] = str(como_date).strip()
    schedule.loc[row_idx, "USED_BY"] = str(st.session_state.get("app_user_name", "Admin")).strip()
    schedule.loc[row_idx, "COMO_LOG_DATE"] = str(como_date).strip()

    return save_to_excel("WEEKLY_SCHEDULE", to_weekly_schedule_storage_df(normalize_weekly_schedule_layout(schedule.reset_index(drop=True))))


def style_weekly_schedule_preview(df: pd.DataFrame):
    def highlight_row(row: pd.Series) -> list[str]:
        used = str(row.get("USED_IN_COMO", "NO")).strip().upper() == "YES"
        if used:
            return ["background-color: rgba(0, 166, 81, 0.26); color: #ffffff;"] * len(row)
        return [""] * len(row)

    return df.style.apply(highlight_row, axis=1)


def init_state() -> None:
    defaults = {
        "daily_rating": "A",
        "filter_rating": "A",
        "plug_rating": "A",
        "data_center_cache": {},  # Initialize cache for data center checkbox persistence
        "db_last_sync_ok": None,
        "db_last_sync_at": "-",
        "db_last_sync_msg": "Belum ada sinkronisasi.",
        "sidebar_selected": "Health Monitoring Dashboard",
        "app_user_name": "Admin Jhon Doe",
        "app_user_role": "Operasional",
        "app_version": "v1.2.5",
        "app_last_login": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }
    for key, val in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = val


def get_vale_logo_path() -> Path | None:
    for candidate in VALE_LOGO_CANDIDATES:
        if candidate.exists():
            return candidate
    return None


@st.cache_data(show_spinner=False)
def get_vale_logo_data_uri() -> str | None:
    """Load VALE logo as a data URI so position can be controlled via CSS."""
    logo_path = get_vale_logo_path()
    if not logo_path:
        return None

    try:
        mime_type, _ = mimetypes.guess_type(str(logo_path))
        if not mime_type:
            mime_type = "image/webp"
        data = base64.b64encode(logo_path.read_bytes()).decode("ascii")
        return f"data:{mime_type};base64,{data}"
    except Exception as e:
        st.warning(f"Error loading logo: {e}")
        return None


def inject_styles(accessibility_mode: bool = False) -> None:
    st.markdown(
        """
        <style>
            @import url('https://fonts.googleapis.com/css2?family=Barlow+Condensed:wght@500;600;700&family=Oxanium:wght@500;600;700;800&display=swap');

            :root {
                --vale-green: #3c8c72;
                --vale-teal: #5f7f95;
                --vale-deep: #1f2b36;
                --vale-surface: #d2dbe3;
                --vale-gold: #b66f34;
                --vale-text: #1f2a33;
                --vale-muted: #465866;
                --mine-steel-1: #d9e1e8;
                --mine-steel-2: #cbd5de;
                --mine-steel-3: #b9c6d1;
                --mine-copper-1: #b66f34;
                --mine-copper-2: #cb8447;
                --ui-radius-lg: 20px;
                --ui-radius-md: 14px;
                --ui-shadow-soft: 0 10px 26px rgba(35, 52, 66, 0.14);
                --ui-shadow-hover: 0 14px 30px rgba(35, 52, 66, 0.2);
            }

            html, body, [class*="css"] {
                font-family: 'Barlow Condensed', sans-serif;
                color: var(--vale-text);
                font-size: 1.03rem;
                line-height: 1.45;
            }

            header[data-testid="stHeader"] {
                background: transparent;
                height: 2.8rem;
            }

            [data-testid="collapsedControl"] {
                display: flex !important;
                visibility: visible !important;
            }

            [data-testid="stToolbar"] {
                display: block !important;
                visibility: visible !important;
            }

            [data-testid="stDecoration"],
            [data-testid="stStatusWidget"] {
                display: none;
            }

            [data-testid="stToolbar"] button,
            [data-testid="stToolbar"] [role="button"],
            button[kind="header"] {
                opacity: 1 !important;
                visibility: visible !important;
            }

            .block-container {
                padding-top: 0.6rem;
                padding-bottom: 1.8rem;
                max-width: 1460px;
            }

            .stApp {
                background:
                    radial-gradient(900px 360px at 8% -8%, rgba(182, 111, 52, 0.2), rgba(0, 0, 0, 0) 56%),
                    radial-gradient(680px 260px at 92% 8%, rgba(128, 154, 173, 0.24), rgba(0, 0, 0, 0) 62%),
                    linear-gradient(120deg, rgba(255, 255, 255, 0.08), rgba(255, 255, 255, 0) 35%),
                    linear-gradient(160deg, #dce4eb 0%, #d1dbe4 46%, #c6d2dc 100%);
            }

            .main-title {
                font-family: 'Oxanium', sans-serif;
                letter-spacing: 0.01em;
                color: #13212f;
                margin-bottom: 0.2rem;
                font-weight: 800;
                font-size: clamp(1.9rem, 3.7vw, 3rem);
                text-wrap: balance;
            }

            .subtitle {
                color: var(--vale-muted);
                margin-top: 0;
                font-size: 1.02rem;
            }

            .header-logo-wrap {
                margin-top: -35px;
                display: flex;
                justify-content: flex-end;
                align-items: flex-start;
            }

            .header-logo-wrap img {
                width: 180px;
                height: auto;
                display: block;
            }

            .hero-wrap {
                border: 1px solid rgba(114, 136, 152, 0.45);
                border-radius: 18px;
                padding: 0.8rem 1rem;
                background: linear-gradient(120deg, rgba(232, 215, 201, 0.75), rgba(191, 205, 217, 0.7));
                box-shadow: 0 8px 20px rgba(38, 55, 69, 0.2);
                margin-bottom: 0.8rem;
            }

            .brand-chip {
                display: inline-block;
                border: 1px solid rgba(182, 111, 52, 0.5);
                border-radius: 999px;
                padding: 0.22rem 0.75rem;
                color: #593719;
                background: rgba(203, 132, 71, 0.18);
                font-size: 0.78rem;
                font-weight: 700;
                letter-spacing: 0.06em;
                margin-bottom: 0.45rem;
            }

            .premium-card {
                background: linear-gradient(150deg, rgba(231, 237, 242, 0.94), rgba(217, 226, 234, 0.94));
                border: 1px solid rgba(116, 138, 155, 0.36);
                border-radius: var(--ui-radius-lg);
                padding: 1.05rem 1.05rem;
                box-shadow: var(--ui-shadow-soft);
                transition: transform 0.2s ease, box-shadow 0.2s ease, border-color 0.2s ease;
                animation: fadeInUp 180ms ease-out both;
            }

            .premium-card:hover {
                transform: translateY(-2px);
                box-shadow: var(--ui-shadow-hover);
                border-color: rgba(182, 111, 52, 0.46);
            }

            .equipment-hero {
                display: flex;
                justify-content: flex-end;
                align-items: flex-start;
            }

            .equipment-card {
                width: 245px;
                border-radius: 14px;
                border: 1px solid rgba(116, 138, 155, 0.36);
                background: rgba(238, 242, 246, 0.65);
                box-shadow: none;
                padding: 0;
                text-align: center;
            }

            .equipment-image {
                display: block;
                width: 100%;
                height: auto;
                max-width: 245px;
                object-fit: contain;
                margin: 0 auto;
            }

            .equipment-label {
                display: none;
            }

            .type-unit-chip {
                display: inline-flex;
                align-items: center;
                gap: 0.35rem;
                margin-top: 0.35rem;
                border-radius: 999px;
                border: 1px solid rgba(182, 111, 52, 0.52);
                background: rgba(203, 132, 71, 0.2);
                padding: 0.25rem 0.65rem;
                color: #503116;
                font-size: 0.78rem;
                font-weight: 700;
            }

            .type-unit-chip .chip-icon {
                font-size: 1rem;
                line-height: 1;
            }

            h2, h3 {
                font-family: 'Oxanium', sans-serif;
                letter-spacing: 0.01em;
                color: #1b2d3c;
            }

            .stCaption {
                color: #4b6273;
            }

            .stButton > button {
                border-radius: var(--ui-radius-md);
                border: 1px solid rgba(108, 130, 147, 0.46);
                background: linear-gradient(135deg, rgba(222, 230, 236, 0.95), rgba(206, 217, 226, 0.95));
                color: #1f2a33;
                transition: all 0.2s ease-in-out;
                font-weight: 700;
                min-height: 2.65rem;
                letter-spacing: 0.01em;
            }

            .stButton > button:hover {
                transform: translateY(-1px);
                border-color: rgba(182, 111, 52, 0.88);
                box-shadow: 0 6px 14px rgba(52, 68, 80, 0.2);
            }

            .stButton > button[kind="primary"] {
                background: linear-gradient(135deg, rgba(182, 111, 52, 0.95), rgba(203, 132, 71, 0.94));
                border-color: rgba(182, 111, 52, 0.9);
                color: #ffffff;
            }

            .stMetric {
                background: linear-gradient(130deg, rgba(233, 239, 244, 0.96), rgba(217, 226, 234, 0.96));
                border: 1px solid rgba(116, 138, 155, 0.38);
                border-radius: 16px;
                padding: 0.45rem 0.75rem;
                box-shadow: inset 0 1px 0 rgba(255, 255, 255, 0.35);
            }

            [data-testid="stMetricValue"] {
                font-family: 'Oxanium', sans-serif;
                color: #1b2a39;
            }

            [data-testid="stMetricLabel"] {
                color: #4e6475;
                text-transform: uppercase;
                letter-spacing: 0.05em;
                font-size: 0.78rem;
                font-weight: 700;
            }

            [data-testid="stDataFrame"] {
                border: 1px solid rgba(116, 138, 155, 0.4);
                border-radius: 16px;
                overflow: hidden;
                box-shadow: inset 0 1px 0 rgba(255, 255, 255, 0.35);
            }

            [data-testid="stDataFrame"] [role="columnheader"] {
                background: linear-gradient(180deg, rgba(213, 224, 233, 0.96), rgba(198, 212, 223, 0.96));
                color: #1c3142;
                font-weight: 700;
                border-bottom: 1px solid rgba(116, 138, 155, 0.45);
            }

            [data-testid="stDataFrame"] [role="row"] [role="gridcell"] {
                border-top: 1px solid rgba(116, 138, 155, 0.16);
                color: #223648;
            }

            [data-testid="stDataFrame"] [role="row"]:nth-child(even) [role="gridcell"] {
                background: rgba(234, 241, 247, 0.68);
            }

            [data-testid="stDataFrame"] [role="row"]:nth-child(odd) [role="gridcell"] {
                background: rgba(245, 249, 252, 0.68);
            }

            [data-testid="stDataFrame"] [role="row"]:hover [role="gridcell"] {
                background: rgba(224, 234, 243, 0.95) !important;
            }

            [data-baseweb="select"] > div {
                border-color: rgba(108, 130, 147, 0.58) !important;
                background: rgba(236, 241, 246, 0.92) !important;
                border-radius: 12px !important;
                color: #1f2a33 !important;
                font-size: 1rem !important;
            }

            [data-baseweb="select"] input,
            [data-baseweb="select"] span,
            [data-baseweb="select"] div {
                color: #1f2a33 !important;
            }

            .stTextInput > div > div > input,
            .stNumberInput input,
            .stDateInput input,
            textarea {
                border: 1px solid rgba(108, 130, 147, 0.58) !important;
                border-radius: 12px !important;
                background: linear-gradient(130deg, rgba(238, 243, 247, 0.95), rgba(225, 233, 240, 0.95)) !important;
                color: #1f2a33 !important;
                min-height: 2.55rem;
                font-size: 1rem !important;
            }

            .stTextInput > div > div > input:focus,
            .stNumberInput input:focus,
            textarea:focus {
                border-color: rgba(182, 111, 52, 0.9) !important;
                box-shadow: 0 0 0 1px rgba(182, 111, 52, 0.34) !important;
            }

            .stDownloadButton > button {
                border: 1px solid rgba(182, 111, 52, 0.56);
                background: linear-gradient(135deg, rgba(228, 234, 240, 0.95), rgba(212, 221, 229, 0.95));
                color: #1f2a33;
                font-weight: 700;
            }

            [data-baseweb="slider"] [role="slider"] {
                background-color: var(--vale-gold) !important;
            }

            [data-testid="stSidebar"] {
                background:
                    radial-gradient(420px 200px at 12% 0%, rgba(182, 111, 52, 0.18), rgba(0, 0, 0, 0) 58%),
                    linear-gradient(180deg, rgba(219, 227, 234, 0.98), rgba(205, 216, 226, 0.98));
                border-right: 1px solid rgba(116, 138, 155, 0.34);
            }

            [data-testid="stSidebar"] > div:first-child {
                padding-top: 1.15rem;
                padding-left: 1.12rem;
                padding-right: 1.12rem;
            }

            [data-testid="stSidebar"] .block-container {
                padding-top: 0.7rem;
                padding-bottom: 1.1rem;
            }

            [data-testid="stSidebar"] .brand-chip {
                margin-top: 0.3rem;
                margin-bottom: 0.95rem;
                width: fit-content;
            }

            [data-testid="stSidebar"] .st-emotion-cache-16txtl3,
            [data-testid="stSidebar"] .st-emotion-cache-1v0mbdj,
            [data-testid="stSidebar"] .st-emotion-cache-18ni7ap {
                border-radius: 18px;
            }

            [data-testid="stSidebar"] [data-testid="stVerticalBlock"] {
                gap: 0.6rem;
            }

            [data-testid="stSidebarNav"] {
                padding-top: 0.25rem;
            }

            [data-testid="stSidebar"] .stButton > button,
            [data-testid="stSidebar"] button {
                border-radius: 14px;
            }

            [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] h1,
            [data-testid="stSidebar"] [data-testid="stMarkdownContainer
            [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] h3 {
                color: #1b2a39;
            }

            [data-testid="stSidebar"] hr {
                border-color: rgba(116, 138, 155, 0.28) !important;
            }

            [data-testid="stSidebar"] .brand-chip {
                border-color: rgba(182, 111, 52, 0.48);
                background: rgba(203, 132, 71, 0.2);
                color: #573518;
                font-size: 0.76rem;
                box-shadow: 0 6px 18px rgba(0, 0, 0, 0.18);
            }

            [data-testid="stSidebar"] [data-testid="stOptionMenu"] {
                margin-top: 0.45rem;
                margin-bottom: 0.8rem;
            }

            [data-testid="stSidebar"] [data-testid="stOptionMenu"] ul {
                gap: 0.58rem;
            }

            [data-testid="stSidebar"] [data-testid="stOptionMenu"] li {
                position: relative;
            }

            [data-testid="stSidebar"] [data-testid="stOptionMenu"] li:nth-child(1)::before {
                content: "CORE OPERATIONS";
                display: block;
                font-size: 0.66rem;
                font-weight: 800;
                letter-spacing: 0.08em;
                color: #5a6f80;
                margin: 0 0 0.25rem 0.28rem;
            }

            [data-testid="stSidebar"] [data-testid="stOptionMenu"] li:nth-child(4)::before {
                content: "DATA MANAGEMENT";
                display: block;
                font-size: 0.66rem;
                font-weight: 800;
                letter-spacing: 0.08em;
                color: #5a6f80;
                margin: 0.32rem 0 0.25rem 0.28rem;
            }

            [data-testid="stSidebar"] [data-testid="stOptionMenu"] a {
                position: relative;
                overflow: hidden;
                transition: transform 0.16s ease, box-shadow 0.16s ease, border-color 0.16s ease;
                padding-left: 2.05rem !important;
                padding-top: 0.88rem !important;
                padding-bottom: 0.88rem !important;
                background: linear-gradient(135deg, rgba(236, 242, 247, 0.96), rgba(225, 233, 240, 0.95)) !important;
                border: 1px solid rgba(116, 138, 155, 0.34) !important;
                border-radius: 14px !important;
                box-shadow: 0 4px 10px rgba(55, 71, 84, 0.08);
            }

            [data-testid="stSidebar"] [data-testid="stOptionMenu"] a:hover {
                transform: translateX(2px);
                border-color: rgba(182, 111, 52, 0.62) !important;
                box-shadow: 0 6px 13px rgba(55, 71, 84, 0.14);
            }

            [data-testid="stSidebar"] [data-testid="stOptionMenu"] a .icon,
            [data-testid="stSidebar"] [data-testid="stOptionMenu"] a i,
            [data-testid="stSidebar"] [data-testid="stOptionMenu"] a svg {
                position: absolute;
                left: 0.45rem;
                top: 50%;
                transform: translateY(-50%);
                font-size: 1.08rem !important;
            }

            [data-testid="stSidebar"] [data-testid="stOptionMenu"] a.active,
            [data-testid="stSidebar"] [data-testid="stOptionMenu"] a[aria-current="page"] {
                background: linear-gradient(135deg, rgba(203, 132, 71, 0.28), rgba(171, 190, 205, 0.42)) !important;
                border-color: rgba(1

            .sidebar-profile-card {
                border: 1px solid rgba(116, 138, 155, 0.44);
                border-radius: 16px;
                padding: 0.8rem 0.82rem;
                margin-bottom: 0.76rem;
                background: linear-gradient(145deg, rgba(238, 243, 248, 0.95), rgba(223, 232, 240, 0.94));
                box-shadow: 0 6px 14px rgba(52, 68, 80, 0.12);
                display: flex;
                align-items: center;
                gap: 0.58rem;
            }

            .sidebar-avatar {
                width: 40px;
                height: 40px;
                border-radius: 999px;
                display: inline-flex;
                align-items: center;
                justify-content: center;
                background: linear-gradient(135deg, rgba(182, 111, 52, 0.95), rgba(203, 132, 71, 0.92));
                color: #ffffff;
                font-weight: 800;
                font-family: 'Oxanium', sans-serif;
                letter-spacing: 0.03em;
                border: 1px solid rgba(146, 84, 35, 0.65);
                flex: 0 0 auto;
            }

            .sidebar-user-name {
                margin: 0;
                font-family: 'Oxanium', sans-serif;
                font-size: 0.95rem;
                color: #1b2f40;
                font-weight: 800;
                line-height: 1.2;
            }

            .sidebar-user-role {
                margin: 0.14rem 0 0 0;
                font-size: 0.76rem;
                color: #4d6475;
                font-weight: 700;
                letter-spacing: 0.04em;
                text-transform: uppercase;
            }

            .sidebar-nav-header {
                border: 1px solid rgba(116, 138, 155, 0.42);
                border-radius: 14px;
                padding: 0.72rem 0.76rem;
                margin-bottom: 0.62rem;
                background: linear-gradient(145deg, rgba(238, 243, 248, 0.94), rgba(223, 232, 240, 0.92));
                box-shadow: 0 4px 10px rgba(52, 68, 80, 0.1);
            }

            .sidebar-nav-title {
                margin: 0;
                font-family: 'Oxanium', sans-serif;
                font-size: 0.98rem;
                font-weight: 800;
                color: #132c3f;
                letter-spacing: 0.01em;
            }

            .sidebar-brand-panel {
                border: 1px solid rgba(116, 138, 155, 0.42);
                border-radius: 16px;
                padding: 0.86rem 0.92rem;
                margin-bottom: 1.08rem;
                background: linear-gradient(145deg, rgba(235, 240, 245, 0.9), rgba(220, 229, 237, 0.88));
                box-shadow: 0 5px 12px rgba(53, 69, 81, 0.16);
                animation: fadeInUp 180ms ease-out both;
            }

            .sidebar-brand-title {
                margin: 0;
                font-family: 'Oxanium', sans-serif;
                font-size: 0.9rem;
                color: #1a2a39;
                letter-spacing: 0.02em;
            }

            .sidebar-brand-sub {
                margin: 0.26rem 0 0 0;
                color: #506576;
                font-size: 0.84rem;
            }

            .sidebar-sync-card {
                border: 1px solid rgba(116, 138, 155, 0.4);
                border-radius: 12px;
                padding: 0.68rem 0.72rem;
                margin-top: 0.35rem;
                background: linear-gradient(145deg, rgba(235, 240, 245, 0.94), rgba(220, 229, 237, 0.92));
                color: #223241;
                font-size: 0.84rem;
                line-height: 1.3;
                box-shadow: 0 4px 10px rgba(54, 70, 82, 0.1);
                animation: fadeInUp 180ms ease-out both;
            }

            .sidebar-sync-card.ok {
                border-color: rgba(34, 197, 94, 0.45);
                box-shadow: inset 0 0 0 1px rgba(34, 197, 94, 0.14);
            }

            .sidebar-sync-card.fail {
                border-color: rgba(239, 68, 68, 0.45);
                box-shadow: inset 0 0 0 1px rgba(239, 68, 68, 0.14);
            }

            .sidebar-sync-card.neutral {
                border-color: rgba(250, 204, 21, 0.4);
                box-shadow: inset 0 0 0 1px rgba(250, 204, 21, 0.12);
            }

            .sidebar-sync-title {
                font-family: 'Oxanium', sans-serif;
                font-size: 0.8rem;
                letter-spacing: 0.05em;
                text-transform: uppercase;
                color: #4b6273;
                margin-bottom: 0.2rem;
                display: flex;
                align-items: center;
                gap: 0.35rem;
            }

            .sidebar-sync-icon {
                width: 16px;
                height: 16px;
                border-radius: 999px;
                display: inline-flex;
                align-items: center;
                justify-content: center;
                background: rgba(71, 111, 148, 0.18);
                border: 1px solid rgba(71, 111, 148, 0.36);
                color: #33566f;
                font-size: 0.62rem;
                font-weight: 900;
            }

            .sidebar-sync-chip {
                display: inline-block;
                border-radius: 999px;
                padding: 0.08rem 0.42rem;
                font-size: 0.66rem;
                font-weight: 800;
                letter-spacing: 0.04em;
                margin-bottom: 0.14rem;
                text-transform: uppercase;
            }

            .sidebar-sync-chip.ok {
                background: rgba(34, 197, 94, 0.18);
                color: #1f7a47;
                border: 1px solid rgba(34, 197, 94, 0.38);
            }

            .sidebar-sync-chip.fail {
                background: rgba(239, 68, 68, 0.16);
                color: #9f2828;
                border: 1px solid rgba(239, 68, 68, 0.34);
            }

            .sidebar-sync-chip.neutral {
                background: rgba(250, 204, 21, 0.2);
                color: #876317;
                border: 1px solid rgba(250, 204, 21, 0.38);
            }

            .sidebar-sync-value {
                color: #1b2a39;
                font-weight: 700;
            }

            .sidebar-system-info {
                margin-top: 0.52rem;
                border-top: 1px dashed rgba(116, 138, 155, 0.35);
                padding-top: 0.46rem;
                font-size: 0.72rem;
                color: #5d7485;
                line-height: 1.35;
            }

            .success-pulse {
                border-radius: 12px;
                border: 1px solid rgba(182, 111, 52, 0.56);
                padding: 0.8rem;
                background: rgba(203, 132, 71, 0.2);
                animation: pulse 1.1s ease-in-out 2;
            }

            [data-testid="stForm"] {
                border: 1px solid rgba(116, 138, 155, 0.36);
                border-radius: 16px;
                background: linear-gradient(150deg, rgba(240, 245, 249, 0.86), rgba(228, 236, 243, 0.84));
                padding: 0.82rem 0.88rem 0.95rem;
                box-shadow: inset 0 1px 0 rgba(255, 255, 255, 0.62);
                margin-top: 0.35rem;
            }

            [data-testid="stForm"] [data-testid="stHorizontalBlock"] {
                gap: 0.75rem;
            }

            [data-testid="stForm"] hr {
                border-color: rgba(116, 138, 155, 0.28);
            }

            .schedule-shell {
                position: relative;
                overflow: hidden;
            }

            .schedule-shell::before {
                content: "";
                position: absolute;
                inset: 0;
                background:
                    radial-gradient(420px 160px at 0% 0%, rgba(140, 164, 181, 0.2), rgba(0, 0, 0, 0) 70%),
                    radial-gradient(380px 140px at 100% 100%, rgba(203, 132, 71, 0.15), rgba(0, 0, 0, 0) 70%);
                pointer-events: none;
            }

            .schedule-hero {
                border: 1px solid rgba(116, 138, 155, 0.44);
                border-radius: var(--ui-radius-lg);
                padding: 0.9rem 1rem;
                background: linear-gradient(125deg, rgba(234, 239, 244, 0.95), rgba(219, 227, 235, 0.93));
                box-shadow: 0 7px 18px rgba(48, 64, 76, 0.16);
                margin-bottom: 0.8rem;
                position: relative;
                overflow: hidden;
            }

            .schedule-hero::after {
                content: none;
            }

            .schedule-kicker {
                display: inline-block;
                border-radius: 999px;
                border: 1px solid rgba(182, 111, 52, 0.58);
                background: rgba(203, 132, 71, 0.2);
                color: #553315;
                font-size: 0.72rem;
                font-weight: 700;
                letter-spacing: 0.04em;
                padding: 0.2rem 0.62rem;
                margin-bottom: 0.45rem;
            }

            .schedule-title {
                margin: 0;
                font-family: 'Oxanium', sans-serif;
                font-size: clamp(1.1rem, 2.3vw, 1.65rem);
                color: #182838;
                letter-spacing: 0.01em;
            }

            .schedule-subtitle {
                margin: 0.28rem 0 0 0;
                color: #4f6678;
            }

            .schedule-format-grid {
                display: grid;
                grid-template-columns: repeat(4, minmax(0, 1fr));
                gap: 0.7rem;
                margin-top: 0.6rem;
                margin-bottom: 0.35rem;
            }

            .schedule-format-item {
                border: 1px solid rgba(116, 138, 155, 0.4);
                border-radius: 12px;
                padding: 0.62rem 0.75rem;
                background: linear-gradient(145deg, rgba(236, 241, 246, 0.94), rgba(220, 230, 237, 0.93));
                min-height: 96px;
                display: flex;
                flex-direction: column;
                justify-content: flex-start;
                gap: 0.2rem;
                animation: fadeInUp 180ms ease-out both;
            }

            .schedule-format-top {
                display: flex;
                align-items: center;
                gap: 0.42rem;
            }

            .schedule-format-no {
                width: 20px;
                height: 20px;
                border-radius: 999px;
                display: inline-flex;
                align-items: center;
                justify-content: center;
                background: rgba(203, 132, 71, 0.26);
                border: 1px solid rgba(182, 111, 52, 0.6);
                color: #553315;
                font-size: 0.68rem;
                font-weight: 700;
                line-height: 1;
            }

            .schedule-format-key {
                font-family: 'Oxanium', sans-serif;
                font-size: 0.8rem;
                color: #1f2f3f;
                margin-bottom: 0;
                letter-spacing: 0.015em;
            }

            .schedule-format-val {
                font-size: 0.84rem;
                color: #4d6475;
                line-height: 1.35;
            }

            .como-hero {
                border: 1px solid rgba(116, 138, 155, 0.42);
                border-radius: var(--ui-radius-lg);
                padding: 0.78rem 0.95rem;
                margin-bottom: 0.72rem;
                background: linear-gradient(120deg, rgba(234, 239, 244, 0.95), rgba(220, 229, 236, 0.93));
                box-shadow: 0 7px 18px rgba(49, 65, 77, 0.16);
                position: relative;
                overflow: hidden;
            }

            .como-hero::after {
                content: none;
            }

            .como-kicker {
                display: inline-block;
                padding: 0.2rem 0.62rem;
                border-radius: 999px;
                border: 1px solid rgba(182, 111, 52, 0.6);
                background: rgba(203, 132, 71, 0.22);
                color: #543314;
                font-size: 0.72rem;
                font-weight: 700;
                letter-spacing: 0.05em;
                margin-bottom: 0.36rem;
            }

            .como-title {
                margin: 0;
                font-family: 'Oxanium', sans-serif;
                color: #182838;
                font-size: clamp(1.1rem, 2vw, 1.55rem);
            }

            .como-subtitle {
                margin: 0.24rem 0 0 0;
                color: #4f6678;
                font-size: 0.92rem;
            }

            .como-section {
                border: 1px solid rgba(116, 138, 155, 0.38);
                border-radius: 16px;
                padding: 0.78rem;
                margin-top: 0.6rem;
                background: linear-gradient(145deg, rgba(236, 241, 246, 0.94), rgba(223, 231, 238, 0.93));
                box-shadow: inset 0 1px 0 rgba(255, 255, 255, 0.35);
                animation: fadeInUp 180ms ease-out both;
            }

            .como-section-title {
                font-family: 'Oxanium', sans-serif;
                font-size: 0.94rem;
                color: #213243;
                letter-spacing: 0.03em;
                margin-bottom: 0.45rem;
                display: flex;
                align-items: center;
                gap: 0.42rem;
            }

            .como-section-title::after {
                content: "";
                flex: 1;
                height: 1px;
                background: linear-gradient(90deg, rgba(116, 138, 155, 0.42), rgba(116, 138, 155, 0));
            }

            @media (max-width: 900px) {
                .schedule-hero {
                    padding: 0.8rem;
                }
                .schedule-format-grid {
                    grid-template-columns: repeat(2, minmax(0, 1fr));
                }
            }

            @media (max-width: 640px) {
                .schedule-format-grid {
                    grid-template-columns: 1fr;
                }
            }

            @keyframes fadeInUp {
                from {
                    opacity: 0;
                    transform: translateY(8px);
                }
                to {
                    opacity: 1;
                    transform: translateY(0);
                }
            }

            @keyframes pulse {
                0% { box-shadow: 0 0 0 0 rgba(29, 185, 84, 0.4); }
                70% { box-shadow: 0 0 0 14px rgba(29, 185, 84, 0); }
                100% { box-shadow: 0 0 0 0 rgba(29, 185, 84, 0); }
            }
        </style>
        """,
        unsafe_allow_html=True,
    )

    if accessibility_mode:
        st.markdown(
            """
            <style>
                html, body, [class*="css"] {
                    font-size: 1.2rem;
                    line-height: 1.62;
                    letter-spacing: 0.01em;
                }

                .stApp {
                    background: linear-gradient(160deg, #edf2f7 0%, #e2eaf1 52%, #d9e3ec 100%);
                }

                .main-title {
                    font-size: clamp(2.2rem, 4.5vw, 3.45rem);
                    color: #0f2234;
                }

                .subtitle,
                .stCaption,
                [data-testid="stMetricLabel"],
                .sidebar-brand-sub,
                .schedule-format-val,
                .como-subtitle {
                    color: #233748 !important;
                    font-size: 1.06rem !important;
                    font-weight: 700;
                }

                .stButton > button,
                .stDownloadButton > button {
                    min-height: 3.15rem;
                    font-size: 1.13rem;
                    border-width: 2px;
                    border-color: rgba(70, 91, 108, 0.78) !important;
                }

                .stTextInput > div > div > input,
                .stNumberInput input,
                .stDateInput input,
                [data-baseweb="select"] > div,
                textarea {
                    min-height: 3.05rem;
                    font-size: 1.12rem !important;
                    border-width: 2px !important;
                    border-color: rgba(70, 91, 108, 0.8) !important;
                    background: #f4f7fa !important;
                }

                [data-baseweb="select"] > div {
                    background: #f4f7fa !important;
                }

                .premium-card,
                .schedule-hero,
                .como-hero,
                .como-section,
                .schedule-format-item,
                .sidebar-brand-panel,
                .sidebar-sync-card {
                    border-color: rgba(59, 78, 95, 0.66) !important;
                    background: #f2f6fa !important;
                    box-shadow: 0 8px 18px rgba(46, 63, 76, 0.16) !important;
                }

                [data-testid="stMetricValue"] {
                    font-size: 1.9rem;
                    color: #0f2335;
                }

                [data-testid="stDataFrame"] {
                    border-color: rgba(59, 78, 95, 0.68) !important;
                }

                [data-testid="stDataFrame"] div[role="columnheader"],
                [data-testid="stDataFrame"] div[role="gridcell"] {
                    font-size: 1.06rem !important;
                }

                [data-testid="stSidebar"] {
                    background: linear-gradient(180deg, #e8eef4 0%, #dbe5ee 100%) !important;
                    border-right: 2px solid rgba(70, 91, 108, 0.4) !important;
                }

                [data-testid="stSidebar"] [data-testid="stOptionMenu"] a {
                    min-height: 3.05rem !important;
                    font-size: 1.08rem !important;
                    font-weight: 700 !important;
                    border-width: 1.8px !important;
                }

                .sidebar-sync-title,
                .schedule-format-key,
                .como-section-title,
                .sidebar-brand-title {
                    font-size: 1rem !important;
                    color: #173043 !important;
                }
            </style>
            """,
            unsafe_allow_html=True,
        )


def inject_page_variant_styles(selected_page: str) -> None:
    """Apply subtle page-specific accents so each page feels distinct."""
    page_key = str(selected_page).strip().lower()
    accent_map = {
        "health monitoring dashboard": ("#b66f34", "rgba(182, 111, 52, 0.14)"),
        "daily sos input": ("#4f8a6b", "rgba(79, 138, 107, 0.14)"),
        "schedule per week": ("#8f6a3f", "rgba(143, 106, 63, 0.14)"),
        "como log & component rating": ("#a05a2a", "rgba(160, 90, 42, 0.14)"),
        "data center & export": ("#476f94", "rgba(71, 111, 148, 0.14)"),
    }
    accent, accent_soft = accent_map.get(page_key, ("#b66f34", "rgba(182, 111, 52, 0.14)"))

    st.markdown(
        f"""
        <style>
            .premium-card {{
                border-top: 3px solid {accent};
            }}

            .como-kicker,
            .schedule-kicker,
            .type-unit-chip {{
                border-color: {accent} !important;
                background: {accent_soft} !important;
            }}

            .como-hero::after,
            .schedule-hero::after {{
                content: none !important;
            }}

            .como-hero,
            .schedule-hero {{
                border-top: 2px solid {accent};
            }}
        </style>
        """,
        unsafe_allow_html=True,
    )


def get_sidebar_badges() -> dict[str, int]:
    """Compute lightweight badge counters shown on sidebar navigation items."""
    badges = {
        "Health Monitoring Dashboard": 0,
        "Daily SOS Input": 0,
        "Schedule Per Week": 0,
        "Como Log & Component Rating": 0,
        "Data Center & Export": 0,
    }

    try:
        daily = load_persistent_table("DAILY_SOS")
        if not daily.empty:
            daily = ensure_daily_status_fields(daily)
            open_mask = daily[STATUS_INPUT_COLUMN].astype(str).str.strip().str.lower() == STATUS_INPUT_OPEN.lower()
            badges["Daily SOS Input"] = int(open_mask.sum())
    except Exception:
        pass

    try:
        schedule = read_weekly_schedule()
        if not schedule.empty and "USED_IN_COMO" in schedule.columns:
            pending = schedule["USED_IN_COMO"].astype(str).str.strip().str.upper() != "YES"
            badges["Schedule Per Week"] = int(pending.sum())
    except Exception:
        pass

    try:
        como = load_como_tables()
        if not como.empty and "ENG_SOS" in como.columns:
            critical = como["ENG_SOS"].astype(str).str.strip().str.upper() == "X"
            badges["Como Log & Component Rating"] = int(critical.sum())
            badges["Data Center & Export"] = int(len(como))
    except Exception:
        pass

    return badges


def inject_sidebar_badge_styles(badges: dict[str, int]) -> None:
    mapping = {
        1: "Health Monitoring Dashboard",
        2: "Daily SOS Input",
        3: "Schedule Per Week",
        4: "Como Log & Component Rating",
        5: "Data Center & Export",
    }

    badge_css_lines: list[str] = []
    for idx, menu_name in mapping.items():
        count = int(badges.get(menu_name, 0))
        if count <= 0:
            continue
        label = "99+" if count > 99 else str(count)
        badge_css_lines.append(
            f'''
            [data-testid="stSidebar"] [data-testid="stOptionMenu"] li:nth-child({idx})::after {{
                content: "{label}";
                position: absolute;
                right: 0.5rem;
                top: 50%;
                transform: translateY(-50%);
                min-width: 1.1rem;
                height: 1.1rem;
                border-radius: 999px;
                background: #c1462e;
                color: #ffffff;
                font-size: 0.66rem;
                line-height: 1.1rem;
                text-align: center;
                font-weight: 700;
                padding: 0 0.22rem;
                border: 1px solid rgba(255, 255, 255, 0.7);
                box-shadow: 0 2px 6px rgba(0, 0, 0, 0.18);
            }}
            '''
        )

    if badge_css_lines:
        st.markdown(
            f"""
            <style>
                {''.join(badge_css_lines)}
            </style>
            """,
            unsafe_allow_html=True,
        )


def rating_selector(label: str, state_key: str) -> str:
    st.caption(label)
    options = ["A", "B", "C", "X"]
    if state_key not in st.session_state:
        st.session_state[state_key] = "A"

    cols = st.columns(4)
    for idx, r in enumerate(options):
        with cols[idx]:
            if st.button(
                r,
                key=f"{state_key}_btn_{r}",
                use_container_width=True,
                type="primary" if st.session_state[state_key] == r else "secondary",
            ):
                st.session_state[state_key] = r

            st.markdown(
                f"<div style='text-align:center;color:{RATING_COLORS[r]};font-size:1.05rem;'>&#9632;</div>",
                unsafe_allow_html=True,
            )

    selected = st.session_state[state_key]

    return selected


def prepare_filter_columns(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    if "DATE" in out.columns:
        out["DATE"] = pd.to_datetime(out["DATE"], errors="coerce")
        out["YEAR"] = out["DATE"].dt.year
        out["MONTH_NUM"] = out["DATE"].dt.month
        out["MONTH"] = out["DATE"].dt.month_name().str.slice(0, 3)
        computed_week = out["DATE"].dt.isocalendar().week.astype("Int64")
        if "WEEK" in out.columns:
            out["WEEK"] = pd.to_numeric(out["WEEK"], errors="coerce").astype("Int64")
            out["WEEK"] = out["WEEK"].fillna(computed_week)
        else:
            out["WEEK"] = computed_week
    else:
        out["YEAR"] = pd.NA
        out["MONTH_NUM"] = pd.NA
        out["MONTH"] = pd.NA
        out["WEEK"] = pd.NA
    return out


def normalize_col(col: str) -> str:
    return str(col).replace("\n", " ").strip().upper()


def detect_equipment_category(type_unit: str, unit_id: str = "") -> tuple[str, str]:
    type_norm = str(type_unit).strip().upper()
    unit_norm = str(unit_id).strip().upper()

    # Priority 1: explicit TYPE_UNIT keywords from master/template data.
    if "HAULMASTER" in type_norm:
        return "haulmaster", "Haulmaster"
    if "LOADER" in type_norm:
        return "loader", "Loader"
    if "DOZER" in type_norm or "BULLDOZER" in type_norm:
        return "dozer", "Dozer"
    if "EXCAVATOR" in type_norm:
        return "excavator", "Excavator"
    if "GRADER" in type_norm:
        return "grader", "Grader"
    if "COMPACTOR" in type_norm or "COMPACT" in type_norm:
        return "compactor", "Compactor"
    if "TRUCK" in type_norm or "DUMP" in type_norm:
        return "truck", "Truck"

    # Priority 2: Unit ID prefix mapping (most reliable for this app).
    unit_clean = "".join(ch for ch in unit_norm if ch.isalnum())
    prefix_map = [
        ("HM", "haulmaster", "Haulmaster"),
        ("WL", "loader", "Loader"),
        ("DZ", "dozer", "Dozer"),
        ("GD", "grader", "Grader"),
        ("HE", "excavator", "Excavator"),
        ("DR", "excavator", "Excavator"),
        ("EX", "excavator", "Excavator"),
        ("TR", "truck", "Truck"),
        ("HT", "truck", "Truck"),
        ("DT", "truck", "Truck"),
        ("HD", "truck", "Truck"),
        ("CA", "compactor", "Compactor"),
        ("CU", "compactor", "Compactor"),
    ]
    for prefix, category, label in prefix_map:
        if unit_clean.startswith(prefix):
            return category, label

    if type_norm:
        return "generic", type_norm.title()
    return "generic", "Unit"


def resolve_type_unit_visual(type_unit: str, unit_id: str = "") -> tuple[str, str]:
    category, label = detect_equipment_category(type_unit, unit_id)

    def to_data_uri(path: Path) -> str | None:
        if not path.exists():
            return None
        try:
            mime_type, _ = mimetypes.guess_type(str(path))
            mime_type = mime_type or "image/png"
            encoded = base64.b64encode(path.read_bytes()).decode("ascii")
            return f"data:{mime_type};base64,{encoded}"
        except Exception:
            return None

    image_path = EQUIPMENT_IMAGE_BY_CATEGORY.get(category)
    if image_path:
        image_uri = to_data_uri(image_path)
        if image_uri:
            return image_uri, label

    return "", label


@st.cache_data(show_spinner=False)
def load_como_templates() -> dict:
    if not COMO_TEMPLATE_PATH.exists():
        return {}

    templates = {}
    workbook = pd.ExcelFile(COMO_TEMPLATE_PATH)
    available = [s for s in workbook.sheet_names if s in COMO_SHEETS]

    for sheet in available:
        df = pd.read_excel(COMO_TEMPLATE_PATH, sheet_name=sheet)
        clean_cols = [c for c in df.columns if not str(c).startswith("Unnamed:")]
        components = []
        for col in clean_cols:
            ncol = normalize_col(col)
            if ncol not in COMMON_COLUMNS:
                components.append(str(col).strip())

        type_values = []
        if "TYPE_UNIT" in df.columns:
            type_values = sorted(df["TYPE_UNIT"].dropna().astype(str).str.strip().unique().tolist())
        elif "TYPE UNIT" in df.columns:
            type_values = sorted(df["TYPE UNIT"].dropna().astype(str).str.strip().unique().tolist())

        pm_values = []
        pm_col = None
        pm_candidates = {"PM", "PM TYPE", "PM_TYPE", "TIPE PM", "TYPE PM"}
        for col in df.columns:
            if normalize_col(col) in pm_candidates:
                pm_col = col
                break
        if pm_col is not None:
            # Preserve the Excel order and original label text for PM options.
            pm_values_series = df[pm_col].dropna().astype(str).str.strip()
            pm_values = [v for v in pm_values_series.tolist() if v]
            ignored_pm_labels = {"MONTHLY", "MONTHLY SE"}
            pm_values = [v for v in pm_values if v.strip().upper() not in ignored_pm_labels]
            pm_values = list(dict.fromkeys(pm_values))

        templates[sheet] = {
            "components": components,
            "types": type_values,
            "pm_types": pm_values,
        }

    return templates


def pick_default_sheet(selected_type: str, templates: dict) -> str:
    if not templates:
        return "DOZER"

    selected_type_norm = str(selected_type).strip().upper()
    for sheet, meta in templates.items():
        type_set = {str(t).strip().upper() for t in meta.get("types", [])}
        if selected_type_norm in type_set:
            return sheet

    return list(templates.keys())[0]


def component_rating_input(components: list[str], key_prefix: str) -> dict:
    ratings = {}
    options = ["", "A", "B", "C", "X", "0"]

    if not components:
        return ratings

    header_cols = st.columns([4, 2])
    with header_cols[0]:
        st.caption("Component")
    with header_cols[1]:
        st.caption("Rating")

    for idx, component in enumerate(components):
        row_cols = st.columns([4, 2])
        with row_cols[0]:
            st.markdown(component)
        with row_cols[1]:
            ratings[component] = st.selectbox(
                "Rating",
                options=options,
                index=0,
                key=f"{key_prefix}_{idx}_{normalize_col(component).replace(' ', '_')}",
                label_visibility="collapsed",
            )
    return ratings


def infer_component_group_rating(component_ratings: dict, keyword: str, default: str = "A") -> str:
    """Infer one summary rating from component ratings that match a keyword."""
    severity = {"A": 1, "B": 2, "C": 3, "X": 4}
    matched = []
    for comp_name, comp_rating in component_ratings.items():
        if keyword in normalize_col(comp_name) and str(comp_rating).strip().upper() in severity:
            matched.append(str(comp_rating).strip().upper())

    if not matched:
        return default

    return max(matched, key=lambda r: severity.get(r, 0))


def pick_worst_rating(values: list[str], default: str = "A") -> str:
    severity = {"A": 1, "B": 2, "C": 3, "X": 4}
    normalized = [str(v).strip().upper() for v in values]
    valid = [v for v in normalized if v in severity]
    if not valid:
        return default
    return max(valid, key=lambda r: severity[r])


def component_triplet_rating_input(components: list[str], key_prefix: str) -> dict[str, dict[str, str]]:
    """Render Component + SOS/FILTER/MAGNETIC PLUG rating matrix."""
    ratings: dict[str, dict[str, str]] = {}
    options = ["", "A", "B", "C", "X", "0"]

    if not components:
        return ratings

    header = st.columns([3, 1.1, 1.2, 1.5])
    with header[0]:
        st.caption("Component")
    with header[1]:
        st.caption("SOS")
    with header[2]:
        st.caption("FILTER")
    with header[3]:
        st.caption("MAGNETIC PLUG")

    for idx, component in enumerate(components):
        row = st.columns([3, 1.1, 1.2, 1.5])
        with row[0]:
            st.markdown(component)
        with row[1]:
            sos_val = st.selectbox(
                "SOS",
                options=options,
                index=0,
                key=f"{key_prefix}_{idx}_sos_{normalize_col(component).replace(' ', '_')}",
                label_visibility="collapsed",
            )
        with row[2]:
            filter_val = st.selectbox(
                "FILTER",
                options=options,
                index=0,
                key=f"{key_prefix}_{idx}_filter_{normalize_col(component).replace(' ', '_')}",
                label_visibility="collapsed",
            )
        with row[3]:
            plug_val = st.selectbox(
                "MAGNETIC PLUG",
                options=options,
                index=0,
                key=f"{key_prefix}_{idx}_plug_{normalize_col(component).replace(' ', '_')}",
                label_visibility="collapsed",
            )

        ratings[component] = {
            "SOS": sos_val,
            "FILTER": filter_val,
            "MAGNETIC_PLUG": plug_val,
        }

    return ratings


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


def page_como_log(legend: pd.DataFrame) -> None:
    st.markdown(
        """
        <style>
            [data-testid="stTextInput"] input:disabled,
            [data-testid="stNumberInput"] input:disabled,
            textarea:disabled {
                background: linear-gradient(180deg, #b9f3c2 0%, #dff9e2 100%) !important;
                border: 2px solid #2f8f46 !important;
                box-shadow: inset 0 0 0 1px rgba(47, 143, 70, 0.28), 0 0 0 1px rgba(47, 143, 70, 0.15) !important;
                color: #145223 !important;
                -webkit-text-fill-color: #145223 !important;
                font-weight: 800 !important;
            }
            [data-testid="stTextInput"] input:disabled::placeholder,
            [data-testid="stNumberInput"] input:disabled::placeholder,
            textarea:disabled::placeholder {
                color: #145223 !important;
                opacity: 0.95 !important;
                font-weight: 800 !important;
            }
            [data-testid="stTextInput"] label,
            [data-testid="stNumberInput"] label,
            [data-testid="stDateInput"] label {
                font-weight: 600 !important;
                letter-spacing: 0.01em !important;
            }
        </style>
        """,
        unsafe_allow_html=True,
    )

    header_left, header_right = st.columns([5, 1.2])
    with header_left:
        st.markdown(
            """
            <div class='como-hero'>
                <div class='como-kicker'>COMO LOG WORKBENCH</div>
                <h3 class='como-title'>Como Log & Component Rating</h3>
                <p class='como-subtitle'>Masukkan hasil inspeksi berbasis schedule planning dengan matriks rating SOS, FILTER, dan MAGNETIC PLUG.</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with header_right:
        equipment_hero = st.empty()

    history = load_master_data()
    weekly_schedule = read_weekly_schedule()

    pending_schedule = weekly_schedule.copy()
    if "USED_IN_COMO" in pending_schedule.columns:
        used_norm = pending_schedule["USED_IN_COMO"].astype(str).str.strip().str.upper()
        pending_schedule = pending_schedule[used_norm != "YES"]

    if "UNIT" in pending_schedule.columns:
        scheduled_units = pending_schedule["UNIT"].astype(str)
    elif "UNIT_ID" in pending_schedule.columns:
        scheduled_units = pending_schedule["UNIT_ID"].astype(str)
    else:
        scheduled_units = pd.Series(dtype=str)

    scheduled_units = normalize_unit_candidates(scheduled_units)
    unit_options = to_sorted_unit_list(scheduled_units)

    if not unit_options:
        st.warning("Tidak ada unit dengan status NO di WEEKLY_SCHEDULE. Semua unit pada filter ini sudah dipakai di Como Log.")
        return

    if "LOCATION" in history.columns and not history.empty:
        locations = sorted(history["LOCATION"].dropna().astype(str).str.strip().unique().tolist())
    else:
        locations = sorted(legend["LOCATION"].dropna().astype(str).str.strip().unique().tolist())
    if not locations:
        locations = ["PETEA", "HDL", "LAILA", "UT", "UT SHOP"]

    templates = load_como_templates()

    input_date = st.session_state.get("como_date_form", date.today())
    if not isinstance(input_date, date):
        input_date = date.today()
    selected_unit = st.selectbox(
        "Unit ID",
        [""] + unit_options,
        index=0,
        key="como_unit",
        format_func=lambda x: "Select Unit ID..." if x == "" else x,
    )
    profile = resolve_unit_profile(selected_unit, legend, history) if selected_unit else {"TYPE_UNIT": "", "LOCATION": ""}
    type_unit = profile["TYPE_UNIT"] if profile["TYPE_UNIT"] else ""
    scheduled_type = resolve_weekly_schedule(weekly_schedule, selected_unit, int(st.session_state.get("como_week", datetime.now().isocalendar().week))).get("TYPE_UNIT", "") if selected_unit else ""
    if not type_unit and scheduled_type:
        type_unit = str(scheduled_type).strip()
    st.session_state["como_type"] = type_unit
    st.text_input("Type Unit (auto)", value=type_unit, disabled=True, key="como_type")
    _, icon_label = resolve_type_unit_visual(type_unit, selected_unit)
    if type_unit:
        st.markdown(
            f"<div class='type-unit-chip'>Detected: {icon_label}</div>",
            unsafe_allow_html=True,
        )
    week_num = st.slider("Week", 1, 52, int(datetime.now().isocalendar().week), key="como_week")

    schedule_candidates = weekly_schedule.copy()
    if selected_unit and "UNIT_ID" in schedule_candidates.columns:
        unit_mask = schedule_candidates["UNIT_ID"].astype(str).str.replace(r"\s+", "", regex=True).str.upper() == str(selected_unit).replace(" ", "").upper()
        week_mask = pd.to_numeric(schedule_candidates.get("WEEK", pd.Series(dtype="Int64")), errors="coerce").fillna(-1).astype(int) == int(week_num)
        schedule_candidates = schedule_candidates[unit_mask & week_mask]

    pm_schedule_options = []
    if not schedule_candidates.empty and "PM" in schedule_candidates.columns:
        pm_schedule_options = [v for v in schedule_candidates["PM"].dropna().astype(str).str.strip().tolist() if v]
        pm_schedule_options = list(dict.fromkeys(pm_schedule_options))

    selected_pm_filter = ""
    if pm_schedule_options:
        selected_pm_filter = st.selectbox(
            "Pilih Tipe PM (Schedule)",
            options=[""] + pm_schedule_options,
            index=1 if len(pm_schedule_options) == 1 and "" in [""] + pm_schedule_options else 0,
            key="como_pm_filter"
        )

    hero_type = st.session_state.get("como_type", "")
    hero_unit = selected_unit
    hero_image_uri, hero_label = resolve_type_unit_visual(hero_type, hero_unit)
    if hero_unit and hero_image_uri:
        equipment_hero.markdown(
            f"""
            <div class='equipment-hero'>
                <div class='equipment-card'>
                    <img class='equipment-image' src='{hero_image_uri}' alt='{hero_label} unit image' />
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    elif hero_unit:
        equipment_hero.markdown(
            f"""
            <div class='equipment-hero'>
                <div class='equipment-card'>
                    <div style='height:190px; display:flex; align-items:center; justify-content:center; color:#9cc4d7; font-size:0.78rem; font-weight:700; text-align:center;'>
                        Visual untuk kategori {hero_label} belum tersedia
                    </div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    else:
        equipment_hero.markdown(
            """
            <div class='equipment-hero'>
                <div class='equipment-card'>
                    <div style='height:190px; display:flex; align-items:center; justify-content:center; color:#7a6454; font-size:0.78rem; font-weight:700; text-align:center;'>
                        Pilih Unit untuk menampilkan visual
                    </div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    if templates and selected_unit:
        selected_sheet = resolve_template_sheet_for_unit(selected_unit, type_unit, templates, history)
    elif templates and not selected_unit:
        selected_sheet = ""
    else:
        st.warning("COMO Excel template not found. Using simple input mode.")
        selected_sheet = "MANUAL"

    selected_components = []
    schedule_match = resolve_weekly_schedule(weekly_schedule, selected_unit, week_num, selected_pm_filter) if selected_unit else {}
    auto_location = str(schedule_match.get("LOCATION", "")).strip() if schedule_match else ""
    auto_pmo_numeric = pd.to_numeric(pd.Series([schedule_match.get("PMO", "") if schedule_match else ""]), errors="coerce").iloc[0]
    auto_pm_value = str(schedule_match.get("PM", "")).strip() if schedule_match else ""
    if not auto_pm_value and selected_pm_filter:
        auto_pm_value = selected_pm_filter
    has_auto_pmo = bool(pd.notna(auto_pmo_numeric))

    if schedule_match:
        if not type_unit and schedule_match.get("TYPE_UNIT"):
            type_unit = str(schedule_match.get("TYPE_UNIT", "")).strip()
            st.session_state["como_type"] = type_unit
        auto_note = str(schedule_match.get("NOTE", "")).strip()
        if auto_note:
            st.session_state["como_note"] = auto_note

    schedule_basic_autofill_msg = ""
    if schedule_match:
        schedule_basic_autofill_msg = "Schedule found: PM, Location, dan PMO terisi otomatis dari data schedule."
    elif selected_unit:
        schedule_basic_autofill_msg = "Tidak ada row schedule yang cocok untuk unit + week ini."

    def _parse_positive_int(raw: object) -> int:
        text = str(raw).strip()
        if not text:
            return 0
        try:
            val = int(float(text))
        except Exception:
            return 0
        return val if val > 0 else 0

    if schedule_match:
        selected_components = schedule_match.get("COMPONENTS", []) or []
    if not selected_components and selected_sheet in templates:
        selected_components = templates.get(selected_sheet, {}).get("components", []) or []
    selected_components = [str(c).strip() for c in selected_components if str(c).strip()]
    selected_components = list(dict.fromkeys(selected_components))

    info_a, info_b, info_c = st.columns(3)
    info_a.metric("Selected Unit", selected_unit if selected_unit else "-")
    info_b.metric("Week", str(week_num))
    info_c.metric("Scheduled Components", f"{len(selected_components)}")

    st.markdown("---")
    st.markdown("<div class='como-section'><div class='como-section-title'>SCHEDULE-AWARE INPUT</div>", unsafe_allow_html=True)
    st.caption("Input template follows the COMO Excel file")
    if schedule_basic_autofill_msg:
        st.caption(schedule_basic_autofill_msg)

    with st.form("como_log_form", clear_on_submit=False):
        schedule_year_value = int(pd.to_numeric(pd.Series([schedule_match.get("TAHUN", input_date.year) if schedule_match else input_date.year]), errors="coerce").fillna(input_date.year).iloc[0])
        schedule_week_value = int(pd.to_numeric(pd.Series([schedule_match.get("WEEK", week_num) if schedule_match else week_num]), errors="coerce").fillna(week_num).iloc[0])
        schedule_date_text = str(schedule_match.get("DATE", "") if schedule_match else "").strip()
        if not schedule_date_text:
            schedule_date_text = input_date.strftime("%Y-%m-%d")

        st.markdown("**Urutan Kolom Input (Excel):**")
        o1, o2, o3 = st.columns(3)
        with o1:
            st.text_input("TAHUN", value=str(schedule_year_value), disabled=True, key="como_year_readonly")
        with o2:
            st.text_input("WEEK", value=str(schedule_week_value), disabled=True, key="como_week_readonly")
        with o3:
            st.text_input("UNIT ID", value=selected_unit, disabled=True, key="como_unit_readonly")

        o6, o7, o8, o9, o10 = st.columns(5)
        with o6:
            st.text_input("TANGGAL SCHEDULE", value=schedule_date_text, disabled=True, key="como_schedule_date")
        with o7:
            pm_type_input = st.text_input("PM", value=auto_pm_value, disabled=bool(auto_pm_value), key="como_pm_type_auto")
        with o8:
            if has_auto_pmo:
                pmo = int(float(auto_pmo_numeric))
            else:
                pmo = 0
            st.text_input("PMO", value=str(pmo) if pmo > 0 else "", disabled=True, key="como_pmo_auto")
        with o9:
            st.text_input("LOKASI", value=auto_location, disabled=True, key="como_location_auto")
        with o10:
            hmu_text = st.text_input("HMU", value=str(st.session_state.get("como_hmu", "")).strip(), key="como_hmu_text")
            hmu = _parse_positive_int(hmu_text)

        input_date = st.date_input("TANGGAL EKSEKUSI", value=input_date, key="como_date_form")

        note = st.text_area("Inspection Notes", placeholder="Optional", key="como_note")

        if selected_components:
            st.markdown("### Component Rating Matrix")
            component_triplet_ratings = component_triplet_rating_input(selected_components, "como_comp")
        else:
            component_triplet_ratings = {}
            st.warning("Component template untuk sheet unit ini belum tersedia.")

        pm_type = auto_pm_value if auto_pm_value else pm_type_input
        location = auto_location
        required_ok = bool(selected_unit) and bool(pm_type) and bool(location) and hmu > 0 and pmo > 0 and bool(selected_components)
        submitted = st.form_submit_button("Submit Como Log", use_container_width=True)

    st.markdown("</div>", unsafe_allow_html=True)

    sos_values = [v.get("SOS", "") for v in component_triplet_ratings.values()]
    filter_values = [v.get("FILTER", "") for v in component_triplet_ratings.values()]
    plug_values = [v.get("MAGNETIC_PLUG", "") for v in component_triplet_ratings.values()]

    eng_sos = pick_worst_rating(sos_values, default="A")
    filter_rating = pick_worst_rating(filter_values, default="A")
    plug_rating = pick_worst_rating(plug_values, default="A")

    if submitted and not required_ok:
        st.info("Select Unit ID saja, lalu pastikan schedule data tersedia agar PM, Location, dan PMO terisi otomatis.")

    if submitted and required_ok:
        target_sheet = str(selected_sheet).strip().upper()
        if target_sheet not in COMO_SHEETS:
            target_sheet = str(resolve_template_sheet_for_unit(selected_unit, type_unit, templates, history)).strip().upper()
        if target_sheet not in COMO_SHEETS:
            category, _ = detect_equipment_category(type_unit, selected_unit)
            target_sheet = {
                "dozer": "DOZER",
                "loader": "LOADER",
                "haulmaster": "HAULMASTER",
                "grader": "GRADER",
                "excavator": "EXCAVATOR",
                "truck": "TRUCK",
                "compactor": "COMPACTOR",
            }.get(str(category).strip().lower(), "")

        if target_sheet not in COMO_SHEETS:
            st.error("Kategori unit tidak bisa dipetakan ke sheet tujuan. Periksa UNIT/TYPE_UNIT terlebih dahulu.")
            return

        row = {
            "DATE": input_date.strftime("%Y-%m-%d"),
            "TANGGAL EKSEKUSI": input_date.strftime("%Y-%m-%d"),
            "WEEK": week_num,
            "YEAR": input_date.year,
            "UNIT_ID": selected_unit,
            "TYPE_UNIT": type_unit,
            "LOCATION": location,
            "FILTER_RATING": filter_rating,
            "PLUG_RATING": plug_rating,
            "ENG_SOS": eng_sos,
            "HMU": hmu,
            "PMO": pmo,
            "PM": pm_type,
            "NOTE": note,
            "TEMPLATE_SHEET": target_sheet,
            "SOURCE": "COMO_LOG",
        }
        for comp_name, rates in component_triplet_ratings.items():
            row[f"{comp_name} SOS"] = rates.get("SOS", "")
            row[f"{comp_name} FILTER"] = rates.get("FILTER", "")
            row[f"{comp_name} MAGNETIC PLUG"] = rates.get("MAGNETIC_PLUG", "")
        if append_row_to_csv(target_sheet, row):
            if schedule_match:
                mark_weekly_schedule_used(selected_unit, week_num, row["DATE"])
            st.markdown(
                f"<div class='success-pulse'>Como Log data saved successfully to sheet {target_sheet}.</div>",
                unsafe_allow_html=True,
            )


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


def to_excel_bytes(df: pd.DataFrame) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="FilteredData")
    output.seek(0)
    return output.read()


def load_data(sheet_name: str) -> pd.DataFrame:
    """Read data from the single Excel database file."""
    return load_persistent_table(sheet_name)


def sync_to_excel(sheet_name: str, df: pd.DataFrame) -> bool:
    """Central writer to persist DataFrame into Excel database."""
    return save_to_excel(sheet_name, df)


def _dataframe_fingerprint(df: pd.DataFrame) -> str:
    if df is None or df.empty:
        return "empty"
    safe = df.copy().fillna("").astype(str)
    hashed = pd.util.hash_pandas_object(safe, index=True)
    return str(int(hashed.astype("uint64").sum()))


def _match_target_row_id(table: pd.DataFrame, row: pd.Series) -> str | None:
    rid = str(row.get("ROW_ID", "")).strip()
    if rid and rid in table.index:
        return rid

    # Fallback primary key matching: UNIT_ID + DATE.
    unit = str(row.get("UNIT_ID", "")).strip().upper()
    if not unit or "UNIT_ID" not in table.columns:
        return None

    unit_mask = table["UNIT_ID"].astype(str).str.strip().str.upper() == unit
    if "DATE" in table.columns and "DATE" in row.index:
        row_dt = pd.to_datetime(row.get("DATE"), errors="coerce")
        if not pd.isna(row_dt):
            row_date = row_dt.strftime("%Y-%m-%d")
            tbl_date = pd.to_datetime(table["DATE"], errors="coerce").dt.strftime("%Y-%m-%d")
            date_mask = tbl_date == row_date
            matched = table[unit_mask & date_mask]
            if not matched.empty:
                return str(matched.index[-1])

    matched = table[unit_mask]
    if not matched.empty:
        return str(matched.index[-1])
    return None


def update_excel_from_table(current_table_data: pd.DataFrame, delete_only: bool = False) -> tuple[bool, str]:
    """Apply UI table changes back to Excel database (two-way synchronization)."""
    if current_table_data is None or current_table_data.empty:
        return True, "Tidak ada data untuk diproses."

    daily_source = load_data("DAILY_SOS")
    source_tables = {
        "DAILY_SOS": daily_source.copy(),
    }
    for sheet_name in [*COMO_SHEETS, "COMO_LOG"]:
        source_tables[sheet_name] = load_data(sheet_name).copy()

    for source_name in source_tables.keys():
        table = source_tables.get(source_name, pd.DataFrame())
        if table.empty:
            continue
        if "ROW_ID" not in table.columns:
            table = table.copy()
            table["ROW_ID"] = [uuid4().hex for _ in range(len(table))]
        source_tables[source_name] = table.set_index("ROW_ID", drop=False)

    edited_work = current_table_data.copy()
    if "ROW_ID" not in edited_work.columns:
        edited_work["ROW_ID"] = edited_work.index.astype(str)
    if "DELETE" not in edited_work.columns:
        edited_work["DELETE"] = False

    deleted_rows = edited_work[edited_work["DELETE"] == True]
    kept_rows = edited_work[edited_work["DELETE"] != True]

    if not delete_only:
        for _, row in kept_rows.iterrows():
            src = str(row.get("SOURCE", "")).strip().upper()
            if src == "COMO_LOG":
                row_sheet = str(row.get("TEMPLATE_SHEET", "")).strip().upper()
                if row_sheet in source_tables:
                    src = row_sheet
            if src not in source_tables:
                continue
            table = source_tables[src]

            target_rid = _match_target_row_id(table, row)
            if target_rid is None:
                target_rid = str(row.get("ROW_ID", "")).strip() or uuid4().hex
                if target_rid not in table.index:
                    table.loc[target_rid, "ROW_ID"] = target_rid

            editable_cols = [c for c in kept_rows.columns if c not in {"DELETE", "ROW_ID", "SOURCE"}]
            for col in editable_cols:
                if col not in table.columns:
                    table[col] = pd.NA

            for col in editable_cols:
                value = row[col]
                if col == "DATE":
                    dt = pd.to_datetime(value, errors="coerce")
                    value = "" if pd.isna(dt) else dt.strftime("%Y-%m-%d")
                else:
                    col_dtype = table[col].dtype
                    if pd.api.types.is_numeric_dtype(col_dtype):
                        if pd.isna(value) or str(value).strip() == "":
                            value = float("nan")
                        else:
                            parsed = pd.to_numeric(pd.Series([value]), errors="coerce").iloc[0]
                            value = float("nan") if pd.isna(parsed) else parsed
                    elif pd.api.types.is_bool_dtype(col_dtype):
                        value = False if pd.isna(value) or str(value).strip() == "" else bool(value)
                    elif pd.isna(value):
                        value = ""
                table.at[target_rid, col] = value

            source_tables[src] = table

    for _, row in deleted_rows.iterrows():
        src = str(row.get("SOURCE", "")).strip().upper()
        if src == "COMO_LOG":
            row_sheet = str(row.get("TEMPLATE_SHEET", "")).strip().upper()
            if row_sheet in source_tables:
                src = row_sheet
        rid = str(row.get("ROW_ID", "")).strip()
        if src in source_tables and rid in source_tables[src].index:
            source_tables[src] = source_tables[src].drop(index=rid)

    all_saved = True
    for sheet_name, table in source_tables.items():
        if not table.empty:
            ok = sync_to_excel(sheet_name, table.reset_index(drop=True))
            all_saved = all_saved and ok

    if all_saved:
        return True, "Sinkronisasi ke database Excel berhasil."
    return False, "Sinkronisasi gagal. Pastikan file Excel tidak terkunci."


def on_cell_edited(current_table_data: pd.DataFrame) -> tuple[bool, str]:
    """Event handler for cell edits/checklist changes from UI table."""
    return update_excel_from_table(current_table_data, delete_only=False)


def delete_selected(current_table_data: pd.DataFrame) -> tuple[bool, str]:
    """Delete rows marked by DELETE flag and sync the result to Excel."""
    return update_excel_from_table(current_table_data, delete_only=True)


def update_daily_status_input(row_id: str, updated_by: str, status_value: str = STATUS_INPUT_DONE) -> tuple[bool, str]:
    """Update one Daily SOS row with a persistent status flag and audit fields."""
    ensure_data_dir()
    sync_excel_database()

    daily = load_persistent_table("DAILY_SOS")
    if daily.empty:
        return False, "Daily SOS data belum tersedia."

    if "ROW_ID" not in daily.columns:
        return False, "ROW_ID tidak ditemukan di Daily SOS."

    rid = str(row_id).strip()
    if not rid:
        return False, "Row yang dipilih tidak valid."

    if rid not in daily.index:
        return False, "Row yang dipilih tidak ditemukan di database."

    daily.loc[rid, STATUS_INPUT_COLUMN] = normalize_status_input(status_value)
    daily.loc[rid, STATUS_UPDATED_AT_COLUMN] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    daily.loc[rid, STATUS_UPDATED_BY_COLUMN] = str(updated_by).strip() or "UNKNOWN"

    if save_to_excel("DAILY_SOS", daily.reset_index(drop=True)):
        st.cache_data.clear()
        st.session_state["db_last_sync_msg"] = f"{STATUS_INPUT_COLUMN} row {rid} tersimpan permanen."
        return True, f"{STATUS_INPUT_COLUMN} berhasil disimpan permanen."

    return False, f"Gagal menyimpan {STATUS_INPUT_COLUMN} ke Excel."


def render_daily_status_panel(daily_df: pd.DataFrame) -> None:
    st.subheader("Daily SOS Input")
    st.caption("Read-only data. Update status per row from the form below.")

    if daily_df.empty:
        st.info("Daily SOS data belum tersedia.")
        return

    daily_df = ensure_daily_status_fields(daily_df)

    preview_cols = [
        "DATE",
        "WEEK",
        "UNIT_ID",
        "TYPE_UNIT",
        "SAMPLE",
        "PM_CHECK",
        "RESAMPLE",
        STATUS_INPUT_COLUMN,
        STATUS_UPDATED_AT_COLUMN,
        STATUS_UPDATED_BY_COLUMN,
    ]
    preview_cols = [col for col in preview_cols if col in daily_df.columns]
    preview_df = daily_df[preview_cols].copy()

    def _row_style(row: pd.Series) -> list[str]:
        status_value = normalize_status_input(row.get(STATUS_INPUT_COLUMN, STATUS_INPUT_OPEN))
        fill = STATUS_INPUT_COLORS.get(status_value, "transparent")
        if fill == "transparent":
            return [""] * len(row)
        return [f"background-color: {fill};"] * len(row)

    st.dataframe(preview_df.style.apply(_row_style, axis=1), use_container_width=True, height=360, hide_index=True)

    st.markdown("### Update Status")
    row_map: dict[str, str] = {}
    row_labels: list[str] = []

    for idx, row in daily_df.iterrows():
        row_id = str(row.get("ROW_ID", idx)).strip()
        row_number = len(row_labels) + 1
        date_value = pd.to_datetime(row.get("DATE", pd.NaT), errors="coerce")
        date_text = date_value.strftime("%Y-%m-%d") if not pd.isna(date_value) else "-"
        label = f"{row_number:03d} | {date_text} | Week {row.get('WEEK', '-')} | {row.get('UNIT_ID', '-')} | {normalize_status_input(row.get(STATUS_INPUT_COLUMN, STATUS_INPUT_OPEN))}"
        row_labels.append(label)
        row_map[label] = row_id

    selected_row_label = st.selectbox("Pilih row", options=row_labels, index=0 if row_labels else 0)
    selected_row_id = row_map.get(selected_row_label, "")

    updated_by = st.text_input("Updated By", value=st.session_state.get("status_updated_by", ""), placeholder="Nama / initials")

    c1, c2 = st.columns(2)
    with c1:
        if st.button("Selesai", use_container_width=True):
            ok, msg = update_daily_status_input(selected_row_id, updated_by, STATUS_INPUT_DONE)
            if ok:
                st.session_state["status_updated_by"] = updated_by
                st.success(msg)
                st.rerun()
            else:
                st.warning(msg)
    with c2:
        if st.button("Buka Lagi", use_container_width=True):
            ok, msg = update_daily_status_input(selected_row_id, updated_by, STATUS_INPUT_OPEN)
            if ok:
                st.session_state["status_updated_by"] = updated_by
                st.success(msg)
                st.rerun()
            else:
                st.warning(msg)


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


def page_dashboard(master_df: pd.DataFrame) -> None:
    st.markdown(
        """
        <div class='como-hero'>
            <div class='como-kicker'>OPERATIONAL OVERVIEW</div>
            <h3 class='como-title'>Health Monitoring Dashboard</h3>
            <p class='como-subtitle'>Pantau progres schedule, kualitas hasil inspeksi, risiko kritikal, dan unit prioritas dalam satu panel.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    df = prepare_filter_columns(master_df)
    if df.empty:
        st.warning("No Como Log data from users is available for visualization.")
        return

    if "ENG_SOS" not in df.columns:
        st.warning("ENG_SOS column was not found in user Como Log data.")
        return

    df = df.copy()
    df["ENG_SOS"] = df["ENG_SOS"].astype(str).str.strip().str.upper()
    df["UNIT_ID"] = df.get("UNIT_ID", pd.Series(dtype=str)).astype(str).str.strip().str.upper()
    df["LOCATION"] = df.get("LOCATION", pd.Series(dtype=str)).astype(str).str.strip().str.upper()
    df["TYPE_UNIT"] = df.get("TYPE_UNIT", pd.Series(dtype=str)).astype(str).str.strip().str.upper()
    df = df[df["ENG_SOS"].isin(["A", "B", "C", "X"])]
    if df.empty:
        st.warning("Como Log data exists, but it does not contain valid ENG_SOS ratings (A/B/C/X).")
        return

    schedule = read_weekly_schedule()
    if not schedule.empty:
        schedule = schedule.copy()
        schedule["UNIT_ID"] = schedule.get("UNIT_ID", pd.Series(dtype=str)).astype(str).str.strip().str.upper()
        schedule["LOCATION"] = schedule.get("LOCATION", pd.Series(dtype=str)).astype(str).str.strip().str.upper()
        schedule["TYPE_UNIT"] = schedule.get("TYPE_UNIT", pd.Series(dtype=str)).astype(str).str.strip().str.upper()
        schedule["WEEK"] = pd.to_numeric(schedule.get("WEEK", pd.Series(dtype="Int64")), errors="coerce").astype("Int64")
        if "TAHUN" in schedule.columns:
            schedule["TAHUN"] = pd.to_numeric(schedule["TAHUN"], errors="coerce").astype("Int64")
        else:
            schedule["TAHUN"] = pd.NA

    st.markdown("<div class='como-section-title'>GLOBAL FILTER</div>", unsafe_allow_html=True)
    f1, f2, f3, f4, f5 = st.columns(5)

    years = sorted([int(y) for y in df["YEAR"].dropna().unique().tolist()]) if "YEAR" in df.columns else []
    weeks = sorted([int(w) for w in df["WEEK"].dropna().unique().tolist()]) if "WEEK" in df.columns else []
    locations = sorted([v for v in df["LOCATION"].dropna().astype(str).tolist() if v])
    type_units = sorted([v for v in df["TYPE_UNIT"].dropna().astype(str).tolist() if v])

    with f1:
        selected_years = st.multiselect("Year", options=years, default=[])
    with f2:
        selected_weeks = st.multiselect("Week", options=weeks, default=[])
    with f3:
        selected_locations = st.multiselect("Location", options=locations, default=[])
    with f4:
        selected_types = st.multiselect("Type Unit", options=type_units, default=[])
    with f5:
        selected_ratings = st.multiselect("ENG SOS", options=["A", "B", "C", "X"], default=[])

    dash_df = df.copy()
    if selected_years:
        dash_df = dash_df[dash_df["YEAR"].isin(selected_years)]
    if selected_weeks:
        dash_df = dash_df[dash_df["WEEK"].isin(selected_weeks)]
    if selected_locations:
        dash_df = dash_df[dash_df["LOCATION"].isin(selected_locations)]
    if selected_types:
        dash_df = dash_df[dash_df["TYPE_UNIT"].isin(selected_types)]
    if selected_ratings:
        dash_df = dash_df[dash_df["ENG_SOS"].isin(selected_ratings)]

    filtered_schedule = schedule.copy() if not schedule.empty else pd.DataFrame()
    if not filtered_schedule.empty:
        if selected_years:
            filtered_schedule = filtered_schedule[filtered_schedule["TAHUN"].isin(selected_years)]
        if selected_weeks:
            filtered_schedule = filtered_schedule[filtered_schedule["WEEK"].isin(selected_weeks)]
        if selected_locations:
            filtered_schedule = filtered_schedule[filtered_schedule["LOCATION"].isin(selected_locations)]
        if selected_types:
            filtered_schedule = filtered_schedule[filtered_schedule["TYPE_UNIT"].isin(selected_types)]

    planned_units = set(filtered_schedule["UNIT_ID"].dropna().astype(str).str.strip().str.upper().tolist()) if not filtered_schedule.empty else set()
    completed_units = set(dash_df["UNIT_ID"].dropna().astype(str).str.strip().str.upper().tolist())
    done_from_plan = planned_units & completed_units
    backlog_units = planned_units - completed_units

    planned_count = len(planned_units)
    completed_count = len(done_from_plan) if planned_count > 0 else len(completed_units)
    backlog_count = len(backlog_units)
    completion_rate = (completed_count / planned_count * 100) if planned_count > 0 else 0.0
    critical_count = int((dash_df["ENG_SOS"] == "X").sum()) if not dash_df.empty else 0

    st.markdown("<div class='como-section-title'>KPI SNAPSHOT</div>", unsafe_allow_html=True)
    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Planned Unit", f"{planned_count:,}")
    k2.metric("Completed Unit", f"{completed_count:,}")
    k3.metric("Backlog Unit", f"{backlog_count:,}")
    k4.metric("Completion", f"{completion_rate:.1f}%")
    k5.metric("Critical (X)", f"{critical_count:,}")

    week_completed = (
        dash_df.groupby("WEEK", as_index=False)["UNIT_ID"].nunique().rename(columns={"UNIT_ID": "COMPLETED"})
        if not dash_df.empty and "WEEK" in dash_df.columns
        else pd.DataFrame(columns=["WEEK", "COMPLETED"])
    )
    week_planned = (
        filtered_schedule.groupby("WEEK", as_index=False)["UNIT_ID"].nunique().rename(columns={"UNIT_ID": "PLANNED"})
        if not filtered_schedule.empty and "WEEK" in filtered_schedule.columns
        else pd.DataFrame(columns=["WEEK", "PLANNED"])
    )
    week_progress = pd.merge(week_planned, week_completed, on="WEEK", how="outer").fillna(0)
    if not week_progress.empty:
        week_progress["WEEK"] = pd.to_numeric(week_progress["WEEK"], errors="coerce").astype("Int64")
        week_progress = week_progress.sort_values("WEEK")
        week_progress["PLANNED"] = pd.to_numeric(week_progress["PLANNED"], errors="coerce").fillna(0).astype(int)
        week_progress["COMPLETED"] = pd.to_numeric(week_progress["COMPLETED"], errors="coerce").fillna(0).astype(int)

    rating_dist = dash_df["ENG_SOS"].value_counts().reindex(["A", "B", "C", "X"]).fillna(0).reset_index()
    rating_dist.columns = ["ENG_SOS", "COUNT"]

    bad_trend = (
        dash_df.assign(IS_BAD=lambda x: x["ENG_SOS"].isin(["C", "X"]))
        .groupby("WEEK", as_index=False)["IS_BAD"]
        .sum()
        .rename(columns={"IS_BAD": "BAD_COUNT"})
        if not dash_df.empty and "WEEK" in dash_df.columns
        else pd.DataFrame(columns=["WEEK", "BAD_COUNT"])
    )
    if not bad_trend.empty:
        bad_trend["WEEK"] = pd.to_numeric(bad_trend["WEEK"], errors="coerce").astype("Int64")
        bad_trend = bad_trend.sort_values("WEEK")

    heat = (
        dash_df.groupby(["LOCATION", "ENG_SOS"], dropna=False)
        .size()
        .reset_index(name="COUNT")
        .fillna("UNKNOWN")
    )

    progress_long = (
        week_progress.melt(id_vars="WEEK", value_vars=["PLANNED", "COMPLETED"], var_name="STATUS", value_name="COUNT")
        if not week_progress.empty
        else pd.DataFrame(columns=["WEEK", "STATUS", "COUNT"])
    )
    progress_fig = px.bar(
        progress_long,
        x="WEEK",
        y="COUNT",
        color="STATUS",
        barmode="group",
        title="Planned vs Completed by Week",
        color_discrete_map={"PLANNED": "#f4c542", "COMPLETED": "#00b2a9"},
    )
    progress_fig.update_layout(height=320, legend_title_text="")

    rating_fig = px.bar(
        rating_dist,
        x="ENG_SOS",
        y="COUNT",
        title="ENG SOS Distribution",
        color="ENG_SOS",
        color_discrete_map={"A": "#22c55e", "B": "#facc15", "C": "#f97316", "X": "#ef4444"},
    )
    rating_fig.update_layout(height=320, showlegend=False)

    trend_fig = px.line(
        bad_trend,
        x="WEEK",
        y="BAD_COUNT",
        markers=True,
        title="C/X Trend by Week",
        color_discrete_sequence=["#ef4444"],
    )
    trend_fig.update_layout(height=320, xaxis_title="Week", yaxis_title="Count")

    heat_fig = px.density_heatmap(
        heat,
        x="ENG_SOS",
        y="LOCATION",
        z="COUNT",
        color_continuous_scale="YlOrRd",
        title="Severity Heatmap by Location",
    )
    heat_fig.update_layout(height=360)

    p1, p2 = st.columns(2)
    with p1:
        st.plotly_chart(progress_fig, use_container_width=True)
    with p2:
        st.plotly_chart(rating_fig, use_container_width=True)

    p3, p4 = st.columns(2)
    with p3:
        st.plotly_chart(trend_fig, use_container_width=True)
    with p4:
        st.plotly_chart(heat_fig, use_container_width=True)

    st.markdown("<div class='como-section-title'>ACTION BOARD (BACKLOG)</div>", unsafe_allow_html=True)
    if filtered_schedule.empty or not backlog_units:
        st.success("Tidak ada backlog unit pada filter saat ini.")
    else:
        backlog_df = filtered_schedule[filtered_schedule["UNIT_ID"].isin(backlog_units)].copy()
        backlog_cols = [
            c
            for c in ["DATE", "TAHUN", "WEEK", "UNIT_ID", "TYPE_UNIT", "LOCATION", "PM", "PMO"]
            if c in backlog_df.columns
        ]
        backlog_df = backlog_df[backlog_cols].sort_values(by=[c for c in ["WEEK", "UNIT_ID"] if c in backlog_df.columns])
        st.dataframe(backlog_df, use_container_width=True, height=260, hide_index=True)


def build_master_from_sources() -> pd.DataFrame:
    master = load_master_data()
    daily = load_persistent_table("DAILY_SOS")
    como = load_como_tables()

    frames = [master]
    if not daily.empty:
        frames.append(daily)
    if not como.empty:
        frames.append(como)

    merged = pd.concat(frames, ignore_index=True, sort=False)
    if "DATE" in merged.columns:
        merged["DATE"] = pd.to_datetime(merged["DATE"], errors="coerce")
    return filter_to_legend_units(merged)


def build_user_output_data() -> pd.DataFrame:
    daily = load_persistent_table("DAILY_SOS")
    como = load_como_tables()

    frames = []
    if not daily.empty:
        frames.append(daily)
    if not como.empty:
        frames.append(como)

    if not frames:
        return pd.DataFrame()

    merged = pd.concat(frames, ignore_index=True, sort=False)
    if "DATE" in merged.columns:
        merged["DATE"] = pd.to_datetime(merged["DATE"], errors="coerce")
    return filter_to_legend_units(merged)


def build_user_como_data() -> pd.DataFrame:
    como = load_como_tables()
    if como.empty:
        return pd.DataFrame()

    # Normalize old/new schema so legacy data remains consistent in the dashboard.
    rename_map = {
        "ENG SOS": "ENG_SOS",
        "LOKASI": "LOCATION",
        "UNIT": "UNIT_ID",
        "TYPE UNIT": "TYPE_UNIT",
        "PM_TYPE": "PM",
        "TANGGAL EKSEKUSI": "DATE",
        "TAHUN": "YEAR",
        "KETERANGAN": "NOTE",
    }
    for old_col, new_col in rename_map.items():
        if old_col in como.columns and new_col not in como.columns:
            como = como.rename(columns={old_col: new_col})

    if "ENG_SOS" not in como.columns and "ENG SOS" in como.columns:
        como["ENG_SOS"] = como["ENG SOS"]

    if "SOURCE" not in como.columns:
        como["SOURCE"] = "COMO_LOG"

    if "DATE" in como.columns:
        como["DATE"] = pd.to_datetime(como["DATE"], errors="coerce")

    if "ENG_SOS" in como.columns:
        como["ENG_SOS"] = como["ENG_SOS"].astype(str).str.strip().str.upper()

    return filter_to_legend_units(como)


def main() -> None:
    st.set_page_config(
        page_title="VALE COMO Control Center",
        page_icon="\U0001F69A",
        layout="wide",
        initial_sidebar_state="expanded",
    )

    init_state()
    sync_excel_database()
    if not st.session_state.get("db_columns_cleaned_once", False):
        cleanup_database_unused_columns()
        st.session_state["db_columns_cleaned_once"] = True

    if "accessible_mode" not in st.session_state:
        prefs = load_ui_preferences()
        st.session_state["accessible_mode"] = bool(prefs.get("accessible_mode", False))

    prev_accessible_mode = bool(st.session_state.get("accessible_mode", False))

    current_accessible_mode = prev_accessible_mode

    inject_styles(accessibility_mode=current_accessible_mode)

    nav_styles = {
        "container": {
            "padding": "1rem",
            "background": "linear-gradient(165deg, rgba(237,242,247,0.94), rgba(223,231,238,0.92))",
            "border": "1px solid rgba(116,138,155,0.46)",
            "border-radius": "16px",
            "box-shadow": "0 8px 18px rgba(49, 65, 78, 0.16)",
        },
        "icon": {"color": "#b66f34", "font-size": "1.02rem"},
        "nav-link": {
            "font-size": "1rem",
            "text-align": "left",
            "margin": "10px 0",
            "border-radius": "13px",
            "--hover-color": "#dce6ee",
            "padding": "0.88rem 0.92rem",
            "font-weight": "600",
            "color": "#213142",
            "letter-spacing": "0.01em",
            "background": "linear-gradient(135deg, rgba(236,242,247,0.96), rgba(225,233,240,0.95))",
            "border": "1px solid rgba(116,138,155,0.34)",
        },
        "nav-link-selected": {
            "background": "linear-gradient(135deg, rgba(203,132,71,0.28), rgba(171,190,205,0.42))",
            "color": "#1c2d3d",
            "font-weight": "700",
            "border": "1px solid rgba(182,111,52,0.88)",
            "box-shadow": "0 8px 16px rgba(53, 69, 82, 0.16)",
        },
    }

    if current_accessible_mode:
        nav_styles["container"].update(
            {
                "padding": "1.08rem",
                "border": "2px solid rgba(70,91,108,0.58)",
                "box-shadow": "0 10px 20px rgba(44, 61, 75, 0.2)",
            }
        )
        nav_styles["icon"].update({"font-size": "1.1rem"})
        nav_styles["nav-link"].update(
            {
                "font-size": "1.08rem",
                "padding": "0.96rem 1rem",
                "margin": "11px 0",
                "font-weight": "700",
                "color": "#172b3d",
            }
        )
        nav_styles["nav-link-selected"].update(
            {
                "border-left": "0px solid transparent",
                "box-shadow": "none",
                "color": "#132639",
            }
        )

    logo_data_uri = get_vale_logo_data_uri()
    with st.container():
        h1, h2 = st.columns([6.6, 1.4])
        with h1:
            st.markdown("<h1 class='main-title'>VALE COMO Control Center</h1>", unsafe_allow_html=True)
            st.markdown(
                "<p class='subtitle'>Unified platform for Daily SOS, technical inspections, smart export, and health monitoring.</p>",
                unsafe_allow_html=True,
            )
        with h2:
            if logo_data_uri:
                st.markdown(
                    f"<div class='header-logo-wrap'><img src='{logo_data_uri}' alt='Vale Logo'/></div>",
                    unsafe_allow_html=True,
                )

    with st.sidebar:
        user_name = str(st.session_state.get("app_user_name", "Admin Jhon Doe")).strip() or "Admin Jhon Doe"
        user_role = str(st.session_state.get("app_user_role", "Operasional")).strip() or "Operasional"
        initials = "".join([p[:1].upper() for p in user_name.split()[:2] if p.strip()]) or "AD"
        sidebar_badges = get_sidebar_badges()

        st.markdown(
            f"""
            <div class='sidebar-profile-card'>
                <div class='sidebar-avatar'>{initials}</div>
                <div>
                    <p class='sidebar-user-name'>{user_name}</p>
                    <p class='sidebar-user-role'>{user_role}</p>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        st.markdown(
            """
            <div class='sidebar-nav-header'>
                <p class='sidebar-nav-title'>VALE COMO Navigation</p>
                <p class='sidebar-nav-sub'>Fast access ke monitoring, input, schedule, dan data operations.</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

        all_options = [
            "Health Monitoring Dashboard",
            "Daily SOS Input",
            "Schedule Per Week",
            "Como Log & Component Rating",
            "Data Center & Export",
        ]
        current_choice = str(st.session_state.get("sidebar_selected", all_options[0]))
        default_index = all_options.index(current_choice) if current_choice in all_options else 0

        selected = option_menu(
            menu_title=None,
            options=all_options,
            icons=["speedometer2", "clipboard2-pulse", "calendar2-week", "cone-striped", "database-gear"],
            menu_icon=None,
            default_index=default_index,
            key="main_nav",
            styles=nav_styles,
        )
        st.session_state["sidebar_selected"] = selected
        inject_sidebar_badge_styles(sidebar_badges)

        sync_ok = st.session_state.get("db_last_sync_ok")
        sync_at = st.session_state.get("db_last_sync_at", "-")
        sync_msg = st.session_state.get("db_last_sync_msg", "Belum ada sinkronisasi.")
        if sync_ok is True:
            st.markdown(
                f"""
                <div class='sidebar-sync-card ok'>
                    <div class='sidebar-sync-title'><span class='sidebar-sync-icon'>↻</span>Database Sync</div>
                    <div class='sidebar-sync-chip ok'>ONLINE</div>
                    <div class='sidebar-sync-value'>OK</div>
                    <div>Last Sync: {sync_at}</div>
                    <div>{sync_msg}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )
        elif sync_ok is False:
            st.markdown(
                f"""
                <div class='sidebar-sync-card fail'>
                    <div class='sidebar-sync-title'><span class='sidebar-sync-icon'>↻</span>Database Sync</div>
                    <div class='sidebar-sync-chip fail'>ERROR</div>
                    <div class='sidebar-sync-value'>Gagal</div>
                    <div>Last Sync: {sync_at}</div>
                    <div>{sync_msg}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )
        else:
            st.markdown(
                f"""
                <div class='sidebar-sync-card neutral'>
                    <div class='sidebar-sync-title'><span class='sidebar-sync-icon'>↻</span>Database Sync</div>
                    <div class='sidebar-sync-chip neutral'>IDLE</div>
                    <div class='sidebar-sync-value'>Belum ada</div>
                    <div>Last Sync: {sync_at}</div>
                    <div>{sync_msg}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

        st.markdown("<div style='height:0.45rem'></div>", unsafe_allow_html=True)
        st.session_state["accessible_mode"] = st.toggle(
            "Mode Aksesibilitas Tinggi",
            value=prev_accessible_mode,
            help="Perbesar teks, perjelas kontras, dan buat kontrol lebih nyaman untuk keterbacaan.",
        )

        if bool(st.session_state.get("accessible_mode", False)) != prev_accessible_mode:
            save_ui_preferences({"accessible_mode": bool(st.session_state.get("accessible_mode", False))})
            st.rerun()

        if st.session_state.get("accessible_mode", False):
            st.markdown(
                """
                <div class='brand-chip' style='margin-top:0.45rem;'>Aksesibilitas Tinggi Aktif</div>
                """,
                unsafe_allow_html=True,
            )

        st.markdown(
            f"""
            <div class='sidebar-system-info'>
                <div>Versi Aplikasi: {st.session_state.get('app_version', 'v1.2.5')}</div>
                <div>Last Login: {st.session_state.get('app_last_login', '-')}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    inject_page_variant_styles(selected)

    legend = load_legend_data()
    master_df = build_master_from_sources()
    user_output_df = build_user_output_data()
    user_como_df = build_user_como_data()

    if selected == "Daily SOS Input":
        page_daily_sos(legend)
    elif selected == "Schedule Per Week":
        page_weekly_schedule(legend)
    elif selected == "Como Log & Component Rating":
        page_como_log(legend)
    elif selected == "Data Center & Export":
        page_data_center(user_output_df)
    else:
        page_dashboard(user_como_df)


if __name__ == "__main__":
    main()