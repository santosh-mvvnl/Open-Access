r"""
Open Access Consumers & Billing Revenue Analysis Dashboard.
A high-performance, executive dashboard conforming strictly to Universal Agent Rules (global.md):
- Rule #1: Mandatory Confirmation Before Codebase Changes
- Rule #2: Automatic Git Add, Commit, and Push After Approved Changes
- Rule #3: Mandatory 6 Structured Response Sections
- Rule #4: Pure Authentic Portal Data (Strict Zero Synthetic Data Policy)
- Rule #5: Automatic Synchronization of Global Rules (.gemini/rules/global.md)
- Rule #6: Summary Hyperlinks and Strict 1:1 Data Parity (Programmatically Validated)
- Rule #7: Contextual Dropdown Filters with Checkboxes ABOVE Summaries (Exact Excel AutoFilter Semantics)
- Rule #8: Indian Number Formatting (1,00,000, 10,00,000, 1,00,00,000)
- Rule #9: Avoid Hard-Coding & Generalized Configurable Architecture (config.py)
- Rule #10: Validation, Testing, and Regression Prevention
- Rule #11: Mandatory Working Procedure & Scope/Priority
- Rule #12: High-Performance Omnidirectional Cascading Filters (Independent Exclusion Recalculation)
- Rule #13: Companion Standalone CMD Script (`open_access_analysis_standalone.py`) & Tiered Exports
- Rule #14: DuckDB as Mandatory Default Database & SQL Query Engine
"""

import os
import time
import math
from typing import Dict, List, Any, Optional

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go

from config import (
    DEFAULT_MASTER_DATA_DIR,
    DEFAULT_MAPPING_PATH,
    BROWSE_INITIAL_DIR,
    MAPPING_BROWSE_INITIAL_DIR,
    FILTER_DEFINITIONS,
    COLUMN_PRESETS,
    SUMMARY_VIEW_COLUMNS,
    SEARCH_FIELDS,
    DEFAULT_PAGE_SIZE_OPTIONS,
    ADMIN_LEVEL_LABELS,
    HIERARCHY_LEVEL_CHAINS,
    compute_duckdb_resource_limits,
    resolve_column,
)
from open_access_schema import (
    MONTH_NAMES,
    parse_folder_period,
    format_in,
    format_currency_dual,
)
from duckdb_oa_engine import (
    load_or_extract_oa_dataset,
    load_or_extract_full_master_summary,
    inspect_import_folder,
    inspect_mapping_file,
    compute_omnidirectional_options_duckdb,
    filter_dataframe_duckdb,
    calculate_kpi_summary,
    calculate_admin_hierarchy_summary,
    validate_count_parity,
    is_summary_dataframe,
    generate_excel_export,
    export_csv_duckdb,
)

# ----------------- PAGE CONFIGURATION -----------------
st.set_page_config(
    page_title="Open Access & Billing Revenue Analysis",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ----------------- REFINED EXECUTIVE STYLING -----------------
st.markdown("""
<style>
    .main .block-container {
        padding-top: 1.2rem;
        padding-bottom: 2rem;
        max-width: 98%;
    }
    .header-banner {
        background: linear-gradient(90deg, #0F172A 0%, #1E293B 100%);
        padding: 14px 22px;
        border-radius: 10px;
        border: 1px solid #334155;
        margin-bottom: 14px;
        display: flex;
        align-items: center;
        justify-content: space-between;
    }
    .header-title {
        font-size: 1.4rem;
        font-weight: 700;
        color: #F8FAFC;
        margin: 0;
        letter-spacing: -0.01em;
    }
    .header-sub {
        font-size: 0.8rem;
        color: #94A3B8;
        margin-top: 2px;
        margin-bottom: 0;
    }
    .filter-band-header {
        font-size: 0.8rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        color: #38BDF8;
        margin-top: 6px;
        margin-bottom: 4px;
    }
    .kpi-item {
        background: #0F172A;
        border: 1px solid #334155;
        border-radius: 10px;
        padding: 12px 14px;
        transition: all 0.2s ease;
        position: relative;
    }
    .kpi-item:hover {
        border-color: #38BDF8;
        box-shadow: 0 4px 12px rgba(56, 189, 248, 0.12);
    }
    .kpi-item.active-drill {
        border-color: #38BDF8;
        background: #132238;
        box-shadow: 0 0 0 2px #38BDF8;
    }
    .kpi-header-label {
        font-size: 0.74rem;
        font-weight: 600;
        text-transform: uppercase;
        color: #94A3B8;
        letter-spacing: 0.04em;
        margin-bottom: 3px;
    }
    .kpi-primary-val {
        font-size: 1.42rem;
        font-weight: 700;
        color: #38BDF8;
        line-height: 1.15;
    }
    .kpi-secondary-info {
        font-size: 0.74rem;
        color: #CBD5E1;
        margin-top: 3px;
    }
    button[data-testid="baseButton-secondary"] {
        border-radius: 6px;
        font-size: 0.78rem;
        padding: 2px 8px;
    }
</style>
""", unsafe_allow_html=True)

# ----------------- SESSION STATE MANAGEMENT -----------------
_DEFAULTS = {
    "folder_path": DEFAULT_MASTER_DATA_DIR,
    "mapping_path": DEFAULT_MAPPING_PATH,
    "drilldown_filter": "All",
    "data_scope_mode": "oa",
    "oa_df": None,
    "full_master_df": None,
    "last_loaded_oa_folder": "",
    "last_loaded_full_folder": "",
    "last_loaded_mapping": "",
    "last_loaded_period": "",
    "filter_states": {},
    "search_snapshots": {},
}
for _k, _v in _DEFAULTS.items():
    if _k not in st.session_state:
        st.session_state[_k] = _v


# ----------------- NATIVE FOLDER BROWSER -----------------
def _invalidate_loaded_data() -> None:
    st.session_state.oa_df = None
    st.session_state.full_master_df = None
    st.session_state.last_loaded_oa_folder = ""
    st.session_state.last_loaded_full_folder = ""
    reset_all_filters()


def open_native_folder_browser() -> None:
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        init_dir = st.session_state.folder_path if (st.session_state.folder_path and os.path.isdir(st.session_state.folder_path)) else BROWSE_INITIAL_DIR
        if init_dir and not os.path.isdir(init_dir):
            init_dir = os.path.expanduser("~")
        selected = filedialog.askdirectory(
            initialdir=init_dir,
            title="Select Master Data Month Folder",
        )
        root.destroy()
        if selected:
            new_path = os.path.normpath(selected)
            if new_path != st.session_state.folder_path:
                st.session_state.folder_path = new_path
                _invalidate_loaded_data()
            st.rerun()
    except Exception as e:
        st.warning(f"Could not open native folder browser: {e}")


def open_native_mapping_browser() -> None:
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        cur_parent = os.path.dirname(st.session_state.mapping_path) if st.session_state.mapping_path else ""
        init_dir = cur_parent if (cur_parent and os.path.isdir(cur_parent)) else MAPPING_BROWSE_INITIAL_DIR
        if init_dir and not os.path.isdir(init_dir):
            init_dir = os.path.expanduser("~")
        selected = filedialog.askopenfilename(
            initialdir=init_dir,
            title="Select UPPCL Division Code Mapping Workbook",
            filetypes=[("Excel Workbooks", "*.xlsx *.xls *.xlsm"), ("All Files", "*.*")],
        )
        root.destroy()
        if selected:
            new_map = os.path.normpath(selected)
            if new_map != st.session_state.mapping_path:
                st.session_state.mapping_path = new_map
                _invalidate_loaded_data()
            st.rerun()
    except Exception as e:
        st.warning(f"Could not open native file browser: {e}")


def reset_all_filters() -> None:
    st.session_state.filter_states = {}
    st.session_state.search_snapshots = {}
    st.session_state.drilldown_filter = "All"
    for k in list(st.session_state.keys()):
        if k.startswith("af_"):
            del st.session_state[k]


# ----------------- 1. HEADER & TOP CONTROL BAR -----------------
st.markdown("""
<div class="header-banner">
    <div>
        <div class="header-title">⚡ Open Access Consumers & Billing Revenue Analysis Dashboard</div>
        <div class="header-sub">Pure Authentic Portal Data • DuckDB Vectorized Engine • UPPCL Master Billing Register</div>
    </div>
</div>
""", unsafe_allow_html=True)

p_col1, p_col2, p_col3, p_col4, p_col5 = st.columns([3.5, 1.2, 2.2, 1.5, 1.5])

with p_col1:
    folder_input = st.text_input(
        "Master Data Folder Path:",
        value=st.session_state.folder_path,
        placeholder="Select or enter Master Data folder (e.g. D:\\Master Data\\102026)",
        label_visibility="collapsed",
    )
    if folder_input.strip() != st.session_state.folder_path:
        st.session_state.folder_path = folder_input.strip()
        _invalidate_loaded_data()

with p_col2:
    if st.button("📂 Browse Data", use_container_width=True, help="Select Master Data folder using Windows Folder Browser"):
        open_native_folder_browser()

# Rule #15: Explicit Division Mapping Workbook Selection (no silent auto-import)
m_col1, m_col2, m_col3 = st.columns([4.7, 1.5, 3.7])
with m_col1:
    mapping_input = st.text_input(
        "Division Mapping Workbook Path:",
        value=st.session_state.mapping_path,
        placeholder="Select Division Mapping workbook (.xlsx) — e.g. D:\\Division Name Mapping\\UPPCL Division Code Mapping.xlsx",
        label_visibility="collapsed",
    )
    if mapping_input.strip() != st.session_state.mapping_path:
        st.session_state.mapping_path = mapping_input.strip()
        _invalidate_loaded_data()

with m_col2:
    if st.button("📄 Browse Mapping", use_container_width=True, help="Select Division Mapping Excel file"):
        open_native_mapping_browser()

duckdb_limits = compute_duckdb_resource_limits()
with m_col3:
    st.markdown(f"""
    <div style="background: #0F172A; border: 1px solid #334155; border-radius: 8px; padding: 6px 10px; height: 38px; display: flex; align-items: center; justify-content: space-between; font-size: 0.74rem; color: #94A3B8;">
        <span>DuckDB Host Limits:</span>
        <span style="color: #38BDF8; font-weight: 600;">{duckdb_limits['memory_limit']} RAM • {duckdb_limits['threads']}T • Spill {duckdb_limits['max_temp_directory_size']}</span>
    </div>
    """, unsafe_allow_html=True)

has_selected_folder = bool(st.session_state.folder_path and st.session_state.folder_path.strip())
has_selected_mapping = bool(st.session_state.mapping_path and st.session_state.mapping_path.strip())
period_info = parse_folder_period(st.session_state.folder_path) if has_selected_folder else {
    "month": "01", "year": "2026", "month_name": "", "display": "Not Selected"
}

with p_col3:
    st.markdown(f"""
    <div style="background: #0F172A; border: 1px solid #334155; border-radius: 8px; padding: 6px 12px; height: 38px; display: flex; align-items: center; justify-content: space-between;">
        <span style="font-size: 0.82rem; color: #94A3B8;">Master Period:</span>
        <span style="font-size: 0.90rem; font-weight: 700; color: #38BDF8;">{period_info['display']}</span>
    </div>
    """, unsafe_allow_html=True)

with p_col4:
    btn_load = st.button("🚀 Load Data", type="primary", use_container_width=True)

with p_col5:
    btn_refresh = st.button("🔄 Refresh Cache", use_container_width=True, help="Re-scan archives and rebuild DuckDB Parquet cache")

# Dynamic labels for Data Scope Switcher (zero hardcoded counts — Rule #4 & #9)
oa_cached_n = len(st.session_state.oa_df) if st.session_state.oa_df is not None else None
full_cached_n = (
    int(st.session_state.full_master_df["total_consumers"].sum())
    if st.session_state.full_master_df is not None and "total_consumers" in st.session_state.full_master_df.columns
    else None
)
oa_opt_label = (
    f"⚡ Open Access Register ({format_in(oa_cached_n)} OA Consumers)"
    if oa_cached_n is not None
    else "⚡ Open Access Register (Consumer-Level, All Columns)"
)
full_opt_label = (
    f"🏛️ Full Statewide Summary ({format_in(full_cached_n)} Consumers)"
    if full_cached_n is not None
    else "🏛️ Full Statewide Summary (All Divisions, DuckDB)"
)

scope_c1, scope_c2 = st.columns([5.5, 4.5])
with scope_c1:
    scope_options = [oa_opt_label, full_opt_label]
    cur_idx = 0 if st.session_state.data_scope_mode == "oa" else 1
    selected_scope_label = st.radio(
        "📊 Master Data Scope Mode:",
        options=scope_options,
        index=cur_idx,
        horizontal=True,
        help="Switch between the consumer-level Open Access register and the statewide division-level DuckDB summary.",
    )
    new_scope_mode = "oa" if selected_scope_label == oa_opt_label else "full"
    if new_scope_mode != st.session_state.data_scope_mode:
        st.session_state.data_scope_mode = new_scope_mode
        reset_all_filters()
        st.rerun()

with scope_c2:
    if st.session_state.data_scope_mode == "oa":
        st.caption("⚡ **Open Access Register Mode:** All authentic consumer columns, 22 omnidirectional Excel AutoFilters, and strict 1:1 dossier parity.")
    else:
        st.caption("🏛️ **Full Statewide Summary Mode:** Division-level DuckDB aggregates across all DISCOMs (zero OOM risk). Consumer-level filters apply in OA mode.")

# Manual Period Override
with st.expander("🛠️ Master Period Manual Override (Optional)", expanded=False):
    ov_c1, ov_c2, ov_c3 = st.columns([2, 2, 4])
    with ov_c1:
        override_m = st.selectbox(
            "Master Month (Override):",
            options=[f"{i:02d}" for i in range(1, 13)],
            index=int(period_info["month"]) - 1,
            format_func=lambda m: f"{m} - {MONTH_NAMES.get(m, '')}",
        )
    with ov_c2:
        override_y = st.text_input("Master Year (Override):", value=period_info["year"])
    with ov_c3:
        st.caption("Master Month & Year govern BILLED_FLAG evaluation. Click Refresh Cache after overriding period to rebuild Parquet cache.")

effective_month = override_m
effective_year = override_y.strip()
effective_period_key = f"{effective_month}{effective_year}"

# Data Ingestion — never auto-load until the user explicitly selects a Master Data folder
is_oa_mode = (st.session_state.data_scope_mode == "oa")
active_cache_obj = st.session_state.oa_df if is_oa_mode else st.session_state.full_master_df
last_folder_key = "last_loaded_oa_folder" if is_oa_mode else "last_loaded_full_folder"

if not has_selected_folder or not has_selected_mapping:
    missing_items = []
    if not has_selected_folder:
        missing_items.append("**Master Data folder** (click **📂 Browse Data**)")
    if not has_selected_mapping:
        missing_items.append("**Division Mapping workbook (.xlsx)** (click **📄 Browse Mapping**)")
    if btn_load or btn_refresh:
        st.warning("⚠️ Please select: " + " and ".join(missing_items) + " before loading.")
    st.info(
        "📂 **Select Required Data Sources to Begin (Rule #15)**\n\n"
        "1. Select the monthly **Master Data folder** (click **📂 Browse Data** or enter path).\n"
        "2. Select the **Division Mapping Excel workbook** (click **📄 Browse Mapping** or enter path).\n"
        "3. Choose your **Master Data Scope Mode** above and click **🚀 Load Data**."
    )
    st.stop()

folder_audit = inspect_import_folder(st.session_state.folder_path)
mapping_audit = inspect_mapping_file(st.session_state.mapping_path)
if not folder_audit["ok"] or not mapping_audit["ok"]:
    if not folder_audit["ok"]:
        st.error(f"Master Data Folder Error: {folder_audit['error']}")
    if not mapping_audit["ok"]:
        st.error(f"Division Mapping Error: {mapping_audit['error']}")
    st.stop()

st.caption(
    f"🔎 **Verified Imports:** Folder `{folder_audit['path']}` "
    f"(**{format_in(folder_audit['file_count'])}** `.csv.gz` files, **{folder_audit['total_human']}**) • "
    f"Mapping `{mapping_audit['path']}` (**{mapping_audit['size_human']}**)"
)

folder_changed_after_load = (
    active_cache_obj is not None
    and (st.session_state[last_folder_key] != st.session_state.folder_path or st.session_state.last_loaded_mapping != st.session_state.mapping_path)
)
should_load = btn_load or btn_refresh or (
    active_cache_obj is None and st.session_state[last_folder_key] == st.session_state.folder_path and st.session_state[last_folder_key] != ""
)

# Also trigger load cleanly when user switches scope mode AFTER already loading this folder in the other mode
if (
    not should_load
    and active_cache_obj is None
    and (st.session_state.last_loaded_oa_folder == st.session_state.folder_path or st.session_state.last_loaded_full_folder == st.session_state.folder_path)
):
    should_load = True

if should_load:
    mode_label = "Open Access records" if is_oa_mode else "Full Statewide Division Summary"
    with st.spinner(f"Ingesting authentic {mode_label} for {MONTH_NAMES.get(effective_month, '')} {effective_year}..."):
        t0 = time.perf_counter()
        pbar = st.progress(0.0)
        st_text = st.empty()

        def progress_cb(frac: float, msg: str) -> None:
            pbar.progress(min(max(float(frac), 0.0), 1.0))
            st_text.text(msg)

        if is_oa_mode:
            df_raw = load_or_extract_oa_dataset(
                base_dir=st.session_state.folder_path,
                master_month=effective_month,
                master_year=effective_year,
                progress_callback=progress_cb,
                force_refresh=btn_refresh,
                mapping_path=st.session_state.mapping_path,
            )
            st.session_state.oa_df = df_raw
        else:
            df_raw = load_or_extract_full_master_summary(
                base_dir=st.session_state.folder_path,
                master_month=effective_month,
                master_year=effective_year,
                progress_callback=progress_cb,
                force_refresh=btn_refresh,
                mapping_path=st.session_state.mapping_path,
            )
            st.session_state.full_master_df = df_raw

        pbar.empty()
        st_text.empty()
        elapsed_load = time.perf_counter() - t0

        if df_raw is None or df_raw.empty:
            st.warning(f"No qualifying records found in `{st.session_state.folder_path}`.")
        else:
            st.session_state[last_folder_key] = st.session_state.folder_path
            st.session_state.last_loaded_mapping = st.session_state.mapping_path
            st.session_state.last_loaded_period = effective_period_key
            n_items = len(df_raw) if is_oa_mode else int(df_raw["total_consumers"].sum())
            unit_label = "OA records" if is_oa_mode else "consumers across UP"
            reset_all_filters()
            st.toast(f"Loaded {format_in(n_items)} {unit_label} in {elapsed_load:.2f}s!", icon="⚡")

df_full = st.session_state.oa_df if is_oa_mode else st.session_state.full_master_df

if df_full is None or df_full.empty:
    st.info(f"📁 Selected folder: `{st.session_state.folder_path}` — Click **🚀 Load Data** above to ingest and analyze authentic monthly master records.")
    st.stop()

is_summary_mode = is_summary_dataframe(df_full)
available_cols_all = list(df_full.columns)

# Warn honestly if cached summary has 0 billed despite >0 consumers (stale pre-fix cache)
if is_summary_mode and int(df_full["total_consumers"].sum()) > 0 and int(df_full["billed_consumers"].sum()) == 0:
    st.warning(
        "⚠️ Cached statewide summary shows `0` billed consumers — click **🔄 Refresh Cache** to rebuild "
        "using dynamic `DD-MMM-YYYY` / `YYYY-MM-DD` / `DD/MM/YYYY` `LAST_BILL_DATE` parsing."
    )


# ----------------- 2. EXCEL AUTOFILTER ENGINE (RULE #7 & #12) -----------------
def sync_autofilter_state(
    filter_key: str,
    available_options: List[str],
    default_selected: Optional[List[str]] = None,
) -> List[str]:
    """
    Synchronizes Streamlit widget states into persistent committed selections
    BEFORE computing omnidirectional cascading options (Rules #7 & #12).
    """
    state_store = st.session_state.filter_states
    snapshots = st.session_state.search_snapshots

    if filter_key not in state_store:
        if default_selected is not None:
            def_set = {str(x) for x in default_selected}
            state_store[filter_key] = {str(opt): (str(opt) in def_set) for opt in available_options}
        else:
            state_store[filter_key] = {str(opt): True for opt in available_options}

    choice_dict = state_store[filter_key]
    for opt in available_options:
        s_opt = str(opt)
        if s_opt not in choice_dict:
            if default_selected is not None:
                choice_dict[s_opt] = (s_opt in {str(x) for x in default_selected})
            else:
                choice_dict[s_opt] = True

    master_key = f"{filter_key}_chk_master_all"
    prev_master_key = f"{filter_key}_prev_master"
    search_query = st.session_state.get(f"{filter_key}_search_txt", "").strip()

    if search_query:
        q_lower = search_query.lower()
        matching_options = [opt for opt in available_options if q_lower in str(opt).lower()]
        search_dict_key = f"{filter_key}_search_items_{search_query}"
        if search_dict_key in st.session_state:
            search_choices = st.session_state[search_dict_key]
            search_master_key = f"{filter_key}_chk_search_master"
            prev_sm_key = f"{filter_key}_prev_search_master"
            if search_master_key in st.session_state:
                curr_sm = bool(st.session_state[search_master_key])
                prev_sm = bool(st.session_state.get(prev_sm_key, curr_sm))
                if curr_sm != prev_sm:
                    for opt in matching_options:
                        s_opt = str(opt)
                        search_choices[s_opt] = curr_sm
                        st.session_state[f"{filter_key}_sitem_{s_opt}"] = curr_sm
                    st.session_state[prev_sm_key] = curr_sm
                else:
                    for opt in matching_options:
                        s_opt = str(opt)
                        sitem_key = f"{filter_key}_sitem_{s_opt}"
                        if sitem_key in st.session_state:
                            search_choices[s_opt] = bool(st.session_state[sitem_key])
            add_to_filter = bool(st.session_state.get(f"{filter_key}_add_merge_chk", False))
            base_snap = snapshots.get(filter_key, dict(choice_dict))
            if add_to_filter:
                for opt in available_options:
                    s_opt = str(opt)
                    choice_dict[s_opt] = bool(base_snap.get(s_opt, False) or search_choices.get(s_opt, False))
            else:
                for opt in available_options:
                    s_opt = str(opt)
                    choice_dict[s_opt] = bool(search_choices.get(s_opt, False))
            for opt in available_options:
                s_opt = str(opt)
                st.session_state[f"{filter_key}_item_{s_opt}"] = choice_dict[s_opt]
    elif master_key in st.session_state:
        curr_master = bool(st.session_state[master_key])
        prev_master = bool(st.session_state.get(prev_master_key, curr_master))
        if curr_master != prev_master:
            for opt in available_options:
                s_opt = str(opt)
                choice_dict[s_opt] = curr_master
                st.session_state[f"{filter_key}_item_{s_opt}"] = curr_master
            st.session_state[prev_master_key] = curr_master
        else:
            for opt in available_options:
                s_opt = str(opt)
                item_key = f"{filter_key}_item_{s_opt}"
                if item_key in st.session_state:
                    choice_dict[s_opt] = bool(st.session_state[item_key])
                else:
                    st.session_state[item_key] = choice_dict.get(s_opt, True)
    else:
        for opt in available_options:
            s_opt = str(opt)
            item_key = f"{filter_key}_item_{s_opt}"
            if item_key in st.session_state:
                choice_dict[s_opt] = bool(st.session_state[item_key])
            else:
                st.session_state[item_key] = choice_dict.get(s_opt, True)

    return [str(opt) for opt in available_options if choice_dict.get(str(opt), True)]


def render_excel_autofilter_popover(
    label: str,
    available_options: List[str],
    filter_key: str,
    full_options: List[str],
    default_selected: Optional[List[str]] = None,
) -> List[str]:
    """
    Renders an Excel AutoFilter popover strictly honoring Rule #7:
    - Adjacent checkboxes, top search box, manual unchecked search selection,
      `Add current selection to filter` merge toggle, persistent committed base snapshot,
      pure master checkboxes (`(Select All)` / `(Select All Search Results)`), zero push buttons.
    """
    state_store = st.session_state.filter_states
    snapshots = st.session_state.search_snapshots
    choice_dict = state_store.setdefault(filter_key, {})

    for opt in available_options:
        s_opt = str(opt)
        if s_opt not in choice_dict:
            if default_selected is not None:
                choice_dict[s_opt] = (s_opt in {str(x) for x in default_selected})
            else:
                choice_dict[s_opt] = True

    active_checked = [str(opt) for opt in available_options if choice_dict.get(str(opt), True)]
    total_opts = len(available_options)
    n_sel = len(active_checked)
    is_narrowed_by_self = n_sel < total_opts or (
        len(full_options) > total_opts and n_sel == total_opts and any(
            not choice_dict.get(str(o), True) for o in full_options if str(o) not in set(available_options)
        )
    )

    if total_opts == 0:
        badge = "(0)"
    elif n_sel == total_opts and not is_narrowed_by_self:
        badge = "(All)"
    elif n_sel == 0:
        badge = "(None)"
    else:
        badge = f"({n_sel}/{total_opts})"

    popover_label = f"{label}: {badge}"
    master_key = f"{filter_key}_chk_master_all"
    prev_master_key = f"{filter_key}_prev_master"
    st.session_state[prev_master_key] = (n_sel == total_opts and total_opts > 0)

    with st.popover(popover_label, use_container_width=True):
        st.markdown(f"**Filter by {label}**")
        if total_opts > 0:
            search_query = st.text_input(
                "Search",
                key=f"{filter_key}_search_txt",
                placeholder="Search values...",
                label_visibility="collapsed",
            ).strip()

            prev_search = st.session_state.get(f"{filter_key}_prev_search", "")
            if not prev_search and search_query:
                snapshots[filter_key] = dict(choice_dict)
            elif prev_search and not search_query:
                snapshots.pop(filter_key, None)
            st.session_state[f"{filter_key}_prev_search"] = search_query

            if search_query:
                q_lower = search_query.lower()
                matching_options = [opt for opt in available_options if q_lower in str(opt).lower()]
                add_to_filter = st.checkbox(
                    "Add current selection to filter",
                    key=f"{filter_key}_add_merge_chk",
                    value=False,
                    help="Unchecked (Excel default): isolates strictly to searched items. Checked: merges with prior committed base.",
                )

                search_dict_key = f"{filter_key}_search_items_{search_query}"
                if search_dict_key not in st.session_state:
                    st.session_state[search_dict_key] = {str(opt): False for opt in matching_options}
                search_choices = st.session_state[search_dict_key]

                n_search_sel = sum(1 for opt in matching_options if search_choices.get(str(opt), False))
                is_all_search_checked = (n_search_sel == len(matching_options)) and len(matching_options) > 0
                chk_all_search = st.checkbox(
                    f"(Select All Search Results) [{len(matching_options)}]",
                    key=f"{filter_key}_chk_search_master",
                    value=is_all_search_checked,
                )
                st.session_state[f"{filter_key}_prev_search_master"] = chk_all_search

                st.markdown("<hr style='margin: 4px 0 6px 0; border: none; border-top: 1px solid #334155;'/>", unsafe_allow_html=True)
                with st.container(height=170):
                    for opt in matching_options:
                        s_opt = str(opt)
                        curr_v = bool(search_choices.get(s_opt, False))
                        search_choices[s_opt] = st.checkbox(s_opt, value=curr_v, key=f"{filter_key}_sitem_{s_opt}")

                base_snap = snapshots.get(filter_key, dict(choice_dict))
                if add_to_filter:
                    for opt in available_options:
                        s_opt = str(opt)
                        choice_dict[s_opt] = bool(base_snap.get(s_opt, False) or search_choices.get(s_opt, False))
                else:
                    for opt in available_options:
                        s_opt = str(opt)
                        choice_dict[s_opt] = bool(search_choices.get(s_opt, False))
            else:
                is_all_checked = (n_sel == total_opts)
                chk_select_all = st.checkbox(
                    f"(Select All) [{total_opts}]",
                    key=master_key,
                    value=is_all_checked,
                )
                st.session_state[prev_master_key] = chk_select_all

                st.markdown("<hr style='margin: 4px 0 6px 0; border: none; border-top: 1px solid #334155;'/>", unsafe_allow_html=True)
                with st.container(height=170):
                    for opt in available_options:
                        s_opt = str(opt)
                        curr_val = bool(choice_dict.get(s_opt, True))
                        choice_dict[s_opt] = st.checkbox(s_opt, value=curr_val, key=f"{filter_key}_item_{s_opt}")
        else:
            st.caption("No options available in current scope.")

    return [str(opt) for opt in available_options if choice_dict.get(str(opt), True)]


# ----------------- OMNIDIRECTIONAL CROSS-FILTER PASS (DUCKDB SQL, RULE #12) -----------------
t_filter_start = time.perf_counter()

# Resolve which configured filters exist in the active dataset
active_filter_specs: List[Dict[str, Any]] = []
filter_col_map: Dict[str, str] = {}
full_options_map: Dict[str, List[str]] = {}
pre_sync_selections: Dict[str, Optional[List[str]]] = {}

for spec in FILTER_DEFINITIONS:
    col = resolve_column(available_cols_all, spec["column"], spec.get("alt_columns"))
    if not col:
        continue
    spec_copy = dict(spec)
    spec_copy["resolved_column"] = col
    active_filter_specs.append(spec_copy)
    filter_col_map[spec["key"]] = col

    raw_vals = sorted({
        str(v).strip()
        for v in df_full[col].dropna().unique()
        if str(v).strip() != "" and str(v).strip().upper() != "NAN"
    })
    if spec.get("order"):
        ord_map = {val: i for i, val in enumerate(spec["order"])}
        raw_vals.sort(key=lambda x: (ord_map.get(x, 999), x))
    full_options_map[spec["key"]] = raw_vals

    # Apply user's prior widget state BEFORE DuckDB exclusion calculation
    sel_pre = sync_autofilter_state(
        spec["key"],
        raw_vals,
        default_selected=spec.get("default_selected"),
    )
    # Treat "all selected" as None (unconstrained) so exclusion queries stay lean & accurate
    pre_sync_selections[spec["key"]] = None if len(sel_pre) == len(raw_vals) else sel_pre

# DuckDB Independent Exclusion Recalculation: each filter sees values valid under ALL other active filters
omni_options_map = compute_omnidirectional_options_duckdb(
    df=df_full,
    filter_specs=active_filter_specs,
    active_selections=pre_sync_selections,
)

# Render filter bands cleanly using resolved omnidirectional options
final_selections: Dict[str, Optional[List[str]]] = {}
final_checked_map: Dict[str, List[str]] = {}
specs_by_key = {s["key"]: s for s in active_filter_specs}

band1_specs = [s for s in active_filter_specs if s["band"] == 1]
band2_specs = [s for s in active_filter_specs if s["band"] == 2]
band3_specs = [s for s in active_filter_specs if s["band"] == 3]

st.markdown("<div class='filter-band-header'>🏛️ Band 1: Administrative Hierarchy (Omnidirectional Filters 1 to 4)</div>", unsafe_allow_html=True)
if band1_specs:
    b1_cols = st.columns(len(band1_specs))
    for col_ui, spec in zip(b1_cols, band1_specs):
        k = spec["key"]
        opts = omni_options_map.get(k, [])
        with col_ui:
            sel = render_excel_autofilter_popover(spec["label"], opts, k, full_options_map[k], spec.get("default_selected"))
        final_checked_map[k] = sel
        final_selections[k] = None if len(sel) == len(opts) else sel

if band2_specs:
    st.markdown("<div class='filter-band-header'>⚡ Band 2: Operational, Billing & Technical Status (Omnidirectional Filters 5 to 11)</div>", unsafe_allow_html=True)
    b2_cols = st.columns(len(band2_specs))
    for col_ui, spec in zip(b2_cols, band2_specs):
        k = spec["key"]
        opts = omni_options_map.get(k, [])
        with col_ui:
            sel = render_excel_autofilter_popover(spec["label"], opts, k, full_options_map[k], spec.get("default_selected"))
        final_checked_map[k] = sel
        final_selections[k] = None if len(sel) == len(opts) else sel

if band3_specs:
    st.markdown("<div class='filter-band-header'>📟 Band 3: Metering, Reading & Connection Profile (Omnidirectional Filters 12 to 22)</div>", unsafe_allow_html=True)
    row1 = band3_specs[:6]
    row2 = band3_specs[6:]
    b3_r1_cols = st.columns(6)
    for col_ui, spec in zip(b3_r1_cols, row1):
        k = spec["key"]
        opts = omni_options_map.get(k, [])
        with col_ui:
            sel = render_excel_autofilter_popover(spec["label"], opts, k, full_options_map[k], spec.get("default_selected"))
        final_checked_map[k] = sel
        final_selections[k] = None if len(sel) == len(opts) else sel

    b3_r2_cols = st.columns(6)
    for col_ui, spec in zip(b3_r2_cols[:len(row2)], row2):
        k = spec["key"]
        opts = omni_options_map.get(k, [])
        with col_ui:
            sel = render_excel_autofilter_popover(spec["label"], opts, k, full_options_map[k], spec.get("default_selected"))
        final_checked_map[k] = sel
        final_selections[k] = None if len(sel) == len(opts) else sel

    with b3_r2_cols[5]:
        st.write("")
        if st.button(f"🔄 Reset All {len(active_filter_specs)} Filters", use_container_width=True, help="Reset all AutoFilters to default state"):
            reset_all_filters()
            st.rerun()
else:
    r_c1, r_c2 = st.columns([5, 1])
    with r_c1:
        st.info(
            "ℹ️ **Full Statewide Summary Mode:** Filters 5–22 (consumer-level attributes like OPR_FLAG, Tariff, Meter Make) "
            "are not present in the division-level summary table. Switch to **⚡ Open Access Register** mode above for full 22-filter consumer analysis."
        )
    with r_c2:
        if st.button("🔄 Reset Filters", use_container_width=True):
            reset_all_filters()
            st.rerun()

# Apply active filters via parameterized DuckDB SQL (Rule #14)
active_df = filter_dataframe_duckdb(df_full, final_selections, column_map=filter_col_map)

# Compute KPI Indicators via DuckDB SQL & validate 1:1 parity programmatically (Rule #6)
kpi = calculate_kpi_summary(active_df)
parity_check = validate_count_parity(kpi["total_consumers"], active_df, label="KPI vs Active Scope")
query_elapsed_s = time.perf_counter() - t_filter_start

# ----------------- 3. REAL-TIME TELEMETRY & STATUS BAR -----------------
st.markdown("<hr style='margin: 10px 0 14px 0; border: none; border-top: 1px solid #334155;'/>", unsafe_allow_html=True)

active_filter_restrictions: List[str] = []
for spec in active_filter_specs:
    k = spec["key"]
    sel = final_checked_map.get(k, [])
    avail_opts = omni_options_map.get(k, [])
    if len(sel) < len(avail_opts):
        short_lbl = spec["label"].split(". ", 1)[-1]
        if len(sel) == 0:
            active_filter_restrictions.append(f"{short_lbl} (None)")
        elif len(sel) <= 2:
            active_filter_restrictions.append(f"{short_lbl} ({', '.join(sel)})")
        else:
            active_filter_restrictions.append(f"{short_lbl} ({len(sel)}/{len(avail_opts)})")

n_in_scope = kpi["total_consumers"]
n_total_loaded = (
    int(df_full["total_consumers"].sum()) if is_summary_mode else calculate_kpi_summary(df_full)["total_consumers"]
)
scope_pct = (n_in_scope / n_total_loaded * 100.0) if n_total_loaded > 0 else 0.0

is_filtered = len(active_filter_restrictions) > 0
status_pill_color = "#F59E0B" if is_filtered else "#10B981"
status_pill_label = (
    f"🟡 FILTERING ACTIVE ({len(active_filter_restrictions)})"
    if is_filtered
    else f"🟢 ALL {len(active_filter_specs)} FILTERS FULL SCOPE"
)
filter_summary_str = " | ".join(active_filter_restrictions) if is_filtered else "No Active Restrictions — All Consumers in Scope"

mode_display_badge = (
    f"⚡ Open Access Register ({format_in(n_total_loaded)} OA Consumers)"
    if is_oa_mode
    else f"🏛️ Statewide Summary ({format_in(n_total_loaded)} Consumers)"
)

parity_badge = (
    "<span style='color: #10B981;'>✓ Rule #6 Parity OK</span>"
    if parity_check["ok"]
    else f"<span style='color: #EF4444;'>⚠ Parity Mismatch (Δ={parity_check['diff']})</span>"
)

def _crumb(key: str, plural: str) -> str:
    sel = final_checked_map.get(key, [])
    full_o = full_options_map.get(key, [])
    if not sel:
        return f"0 {plural}"
    if len(sel) == len(full_o):
        return f"All {plural} ({len(sel)})"
    return sel[0] if len(sel) == 1 else f"{len(sel)} {plural}"

d_txt = _crumb("af_discom", "DISCOMs")
z_txt = _crumb("af_zone", "Zones")
c_txt = _crumb("af_circle", "Circles")
div_txt = _crumb("af_division", "Divisions")

st.markdown(f"""
<div style="background: linear-gradient(90deg, #0F172A 0%, #1E293B 100%); border: 1px solid #334155; border-radius: 10px; padding: 10px 16px; margin: 0 0 14px 0; box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.2);">
    <div style="display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; margin-bottom: 6px; gap: 8px;">
        <div style="display: flex; align-items: center; gap: 10px; flex-wrap: wrap;">
            <span style="background: {status_pill_color}22; color: {status_pill_color}; border: 1px solid {status_pill_color}; font-size: 0.76rem; font-weight: 700; padding: 2px 8px; border-radius: 9999px;">
                {status_pill_label}
            </span>
            <span style="font-size: 0.84rem; color: #94A3B8;">Mode:</span>
            <span style="font-size: 0.84rem; font-weight: 600; color: #38BDF8;">{mode_display_badge}</span>
            <span style="color: #475569;">|</span>
            <span style="font-size: 0.84rem; color: #94A3B8;">Scope:</span>
            <span style="font-size: 0.86rem; font-weight: 700; color: #F8FAFC;">{format_in(n_in_scope)} / {format_in(n_total_loaded)}</span>
            <span style="font-size: 0.80rem; color: #38BDF8; font-weight: 600;">({format_in(scope_pct, 1)}%)</span>
        </div>
        <div style="display: flex; align-items: center; gap: 14px; flex-wrap: wrap; font-size: 0.80rem;">
            <span style="color: #94A3B8;">⚡ Billing: <b style="color: #10B981;">{format_in(kpi['billing_ratio'], 1)}%</b></span>
            <span style="color: #94A3B8;">💰 Assessment: <b style="color: #38BDF8;">₹ {format_in(kpi['current_assessment']/1e7, 2)} Cr</b></span>
            <span style="color: #94A3B8;">💳 Realization: <b style="color: #38BDF8;">₹ {format_in(kpi['payment_amount']/1e7, 2)} Cr</b></span>
            <span style="background: #334155; color: #CBD5E1; font-size: 0.72rem; padding: 1px 6px; border-radius: 4px;">⏱️ {query_elapsed_s:.3f}s (DuckDB)</span>
        </div>
    </div>
    <div style="display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; font-size: 0.78rem; color: #64748B; border-top: 1px solid #33415555; padding-top: 6px; margin-top: 4px;">
        <div><b>🏛️ Administrative Hierarchy:</b> <span style="color: #94A3B8;">{d_txt} ❯ {z_txt} ❯ {c_txt} ❯ {div_txt}</span></div>
        <div><b>🎯 Active Filters:</b> <span style="color: {'#FDE047' if is_filtered else '#94A3B8'};">{filter_summary_str}</span> • {parity_badge}</div>
    </div>
</div>
""", unsafe_allow_html=True)

if not parity_check["ok"]:
    st.error(
        f"Rule #6 Parity Alert: KPI count ({format_in(parity_check['summary_count'])}) "
        f"does not match active detail count ({format_in(parity_check['detail_count'])})."
    )

# ----------------- KPI CARDS (8 STANDARD INDICATORS, RULE #6 & #8) -----------------
kpi_r1_c1, kpi_r1_c2, kpi_r1_c3, kpi_r1_c4 = st.columns(4)
kpi_r2_c1, kpi_r2_c2, kpi_r2_c3, kpi_r2_c4 = st.columns(4)
curr_drill = st.session_state.drilldown_filter

with kpi_r1_c1:
    st.markdown(f"""
    <div class="kpi-item {'active-drill' if curr_drill == 'All' else ''}">
        <div class="kpi-header-label">1. Total Consumers (Distinct DISCOM + ACCT_ID)</div>
        <div class="kpi-primary-val">{format_in(kpi['total_consumers'])}</div>
        <div class="kpi-secondary-info">All qualifying consumers in active scope</div>
    </div>
    """, unsafe_allow_html=True)
    if st.button("🔗 Open & Link Total Consumers", key="kpi_btn_all", use_container_width=True):
        st.session_state.drilldown_filter = "All"
        st.rerun()

with kpi_r1_c2:
    st.markdown(f"""
    <div class="kpi-item {'active-drill' if curr_drill == 'Billed' else ''}">
        <div class="kpi-header-label">2. Billed Consumers</div>
        <div class="kpi-primary-val">{format_in(kpi['billed_consumers'])}</div>
        <div class="kpi-secondary-info">Billing Ratio: <b>{format_in(kpi['billing_ratio'], 1)}%</b></div>
    </div>
    """, unsafe_allow_html=True)
    if st.button("🔗 Open & Link Billed Cohort", key="kpi_btn_billed", use_container_width=True):
        st.session_state.drilldown_filter = "Billed"
        st.rerun()

with kpi_r1_c3:
    st.markdown(f"""
    <div class="kpi-item {'active-drill' if curr_drill == 'Unbilled' else ''}">
        <div class="kpi-header-label">3. Unbilled Consumers</div>
        <div class="kpi-primary-val">{format_in(kpi['unbilled_consumers'])}</div>
        <div class="kpi-secondary-info">Unbilled Ratio: <b>{format_in(max(0.0, 100.0 - kpi['billing_ratio']), 1)}%</b></div>
    </div>
    """, unsafe_allow_html=True)
    if st.button("🔗 Open & Link Unbilled Cohort", key="kpi_btn_unbilled", use_container_width=True):
        st.session_state.drilldown_filter = "Unbilled"
        st.rerun()

with kpi_r1_c4:
    st.markdown(f"""
    <div class="kpi-item">
        <div class="kpi-header-label">4. Sold Units (Consumption)</div>
        <div class="kpi-primary-val">{format_in(kpi['sold_units_mu'], 2)} <span style="font-size: 1rem; color: #94A3B8;">MU</span></div>
        <div class="kpi-secondary-info">{format_in(kpi['sold_units_kwh'], 0)} kWh</div>
    </div>
    """, unsafe_allow_html=True)
    st.caption("⚡ Aggregated Current Month Consumption")

with kpi_r2_c1:
    st.markdown(f"""
    <div class="kpi-item">
        <div class="kpi-header-label">5. Current Assessment (CA)</div>
        <div class="kpi-primary-val">{format_currency_dual(kpi['current_assessment'])}</div>
        <div class="kpi-secondary-info">Authentic Monthly Assessment</div>
    </div>
    """, unsafe_allow_html=True)
    st.caption("💰 Authentic Portal CA")

with kpi_r2_c2:
    st.markdown(f"""
    <div class="kpi-item">
        <div class="kpi-header-label">6. CA Excl. Subsidy (CA_EX_SUBS)</div>
        <div class="kpi-primary-val">{format_currency_dual(kpi['ca_ex_subs'])}</div>
        <div class="kpi-secondary-info">Excluding government subsidy</div>
    </div>
    """, unsafe_allow_html=True)
    st.caption("🏷️ Net CA Excl. Subsidy")

with kpi_r2_c3:
    st.markdown(f"""
    <div class="kpi-item {'active-drill' if curr_drill == 'Paid' else ''}">
        <div class="kpi-header-label">7. Total Payment Realization</div>
        <div class="kpi-primary-val">{format_currency_dual(kpi['payment_amount'])}</div>
        <div class="kpi-secondary-info">Paying Consumers: <b>{format_in(kpi['payment_count'])}</b></div>
    </div>
    """, unsafe_allow_html=True)
    if st.button("🔗 Open & Link Paying Consumers", key="kpi_btn_paid", use_container_width=True):
        st.session_state.drilldown_filter = "Paid"
        st.rerun()

with kpi_r2_c4:
    st.markdown(f"""
    <div class="kpi-item {'active-drill' if curr_drill == 'Outstanding' else ''}">
        <div class="kpi-header-label">8. Total Outstanding Balance</div>
        <div class="kpi-primary-val">{format_currency_dual(kpi['total_outstanding'])}</div>
        <div class="kpi-secondary-info">Cumulative arrears & current dues</div>
    </div>
    """, unsafe_allow_html=True)
    if st.button("🔗 Open & Link Dues Cohort", key="kpi_btn_outstanding", use_container_width=True):
        st.session_state.drilldown_filter = "Outstanding"
        st.rerun()

# ----------------- 3B. ADMINISTRATIVE HIERARCHY SUMMARY TABLE (RULE #6 & #8) -----------------
st.markdown("<hr style='margin: 12px 0 14px 0; border: none; border-top: 1px solid #334155;'/>", unsafe_allow_html=True)

sel_divs_cnt = len(final_checked_map.get("af_division", []))
sel_circles_cnt = len(final_checked_map.get("af_circle", []))
sel_zones_cnt = len(final_checked_map.get("af_zone", []))
sel_discoms_cnt = len(final_checked_map.get("af_discom", []))

if sel_divs_cnt == 1 or sel_circles_cnt == 1:
    default_admin_idx = 3
elif sel_zones_cnt == 1:
    default_admin_idx = 2
elif sel_discoms_cnt == 1:
    default_admin_idx = 1
else:
    default_admin_idx = 0

ah_col1, ah_col2 = st.columns([5, 2])
with ah_col1:
    selected_admin_display = st.radio(
        "📊 Summarize Active Scope Down to Administrative Level:",
        options=list(ADMIN_LEVEL_LABELS.keys()),
        index=default_admin_idx,
        horizontal=True,
        help="Aggregates all summary metrics down to the chosen administrative tier with upper-level lineage.",
    )
    include_subtotals = st.checkbox(
        "☑️ Include Hierarchical Subtotals at Circle, Zone & DISCOM Levels",
        value=True,
        help="Inserts subtotal rows for Circle, Zone, and DISCOM levels with a final Grand Total row.",
    )

admin_grp_col = ADMIN_LEVEL_LABELS[selected_admin_display]
admin_summary_df = calculate_admin_hierarchy_summary(active_df, group_col=admin_grp_col, include_subtotals=include_subtotals)

with ah_col2:
    if not admin_summary_df.empty:
        summary_excel_bytes = generate_excel_export(
            admin_summary_df,
            title=f"Admin_Summary_{admin_grp_col}",
            sheet_name=f"Summary_{admin_grp_col}",
            highlight_totals=True,
        )
        st.download_button(
            label=f"📥 Export {selected_admin_display} Summary (.xlsx)",
            data=summary_excel_bytes,
            file_name=f"Admin_Summary_{admin_grp_col}_{effective_month}_{effective_year}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

if not admin_summary_df.empty:
    display_admin_df = admin_summary_df.copy()
    display_admin_df["Total Consumers"] = display_admin_df["Total Consumers"].apply(lambda v: format_in(v))
    display_admin_df["Billed Consumers"] = display_admin_df["Billed Consumers"].apply(lambda v: format_in(v))
    display_admin_df["Unbilled Consumers"] = display_admin_df["Unbilled Consumers"].apply(lambda v: format_in(v))
    display_admin_df["Billing %"] = display_admin_df["Billing %"].apply(lambda v: f"{format_in(v, 1)}%")
    display_admin_df["Sold Units (MU)"] = display_admin_df["Sold Units (MU)"].apply(lambda v: format_in(v, 2))
    display_admin_df["Assessment (₹ Cr)"] = display_admin_df["Assessment (₹ Cr)"].apply(lambda v: f"₹ {format_in(v, 2)} Cr")
    display_admin_df["CA Excl. Subsidy (₹ Cr)"] = display_admin_df["CA Excl. Subsidy (₹ Cr)"].apply(lambda v: f"₹ {format_in(v, 2)} Cr")
    display_admin_df["Paying Consumers"] = display_admin_df["Paying Consumers"].apply(lambda v: format_in(v))
    display_admin_df["Realization (₹ Cr)"] = display_admin_df["Realization (₹ Cr)"].apply(lambda v: f"₹ {format_in(v, 2)} Cr")
    display_admin_df["Outstanding Dues (₹ Cr)"] = display_admin_df["Outstanding Dues (₹ Cr)"].apply(lambda v: f"₹ {format_in(v, 2)} Cr")

    if not include_subtotals:
        active_hierarchy_cols = [c for c in HIERARCHY_LEVEL_CHAINS.get(admin_grp_col, [admin_grp_col]) if c in admin_summary_df.columns]
        tot_row: Dict[str, Any] = {c: ("★ TOTAL / ACTIVE SCOPE" if idx == 0 else "—") for idx, c in enumerate(active_hierarchy_cols)}
        tot_row.update({
            "Total Consumers": format_in(kpi["total_consumers"]),
            "Billed Consumers": format_in(kpi["billed_consumers"]),
            "Unbilled Consumers": format_in(kpi["unbilled_consumers"]),
            "Billing %": f"{format_in(kpi['billing_ratio'], 1)}%",
            "Sold Units (MU)": format_in(kpi["sold_units_mu"], 2),
            "Assessment (₹ Cr)": f"₹ {format_in(kpi['current_assessment']/1e7, 2)} Cr",
            "CA Excl. Subsidy (₹ Cr)": f"₹ {format_in(kpi['ca_ex_subs']/1e7, 2)} Cr",
            "Paying Consumers": format_in(kpi["payment_count"]),
            "Realization (₹ Cr)": f"₹ {format_in(kpi['payment_amount']/1e7, 2)} Cr",
            "Outstanding Dues (₹ Cr)": f"₹ {format_in(kpi['total_outstanding']/1e7, 2)} Cr",
        })
        display_admin_df = pd.concat([display_admin_df, pd.DataFrame([tot_row])], ignore_index=True)

    st.dataframe(display_admin_df, use_container_width=True, hide_index=True)
    subtotal_note = " with hierarchical subtotals and Grand Total" if include_subtotals else " with Grand Total"
    st.caption(f"✓ Displaying {format_in(len(admin_summary_df))} rows for {selected_admin_display} level{subtotal_note}, reconciling 100% with KPI indicators.")

# ----------------- 4. VISUALIZATIONS SECTION -----------------
st.markdown("<hr style='margin: 12px 0 16px 0; border: none; border-top: 1px solid #334155;'/>", unsafe_allow_html=True)

tab1, tab2, tab3, tab4 = st.tabs([
    "📑 Billing Performance",
    "⚡ Energy Consumption Analysis",
    "💰 Revenue & Realization Assessment",
    "📟 Smart Metering & Open Access Analysis",
])

with tab1:
    v1_c1, v1_c2 = st.columns([1, 1.6])
    with v1_c1:
        fig_donut = go.Figure(data=[go.Pie(
            labels=["Billed Consumers", "Unbilled Consumers"],
            values=[kpi["billed_consumers"], kpi["unbilled_consumers"]],
            hole=0.55,
            marker=dict(colors=["#10B981", "#EF4444"]),
            textinfo="label+percent",
        )])
        fig_donut.update_layout(title="<b>Billed vs Unbilled Proportions</b>", margin=dict(l=10, r=10, t=35, b=10), height=300)
        st.plotly_chart(fig_donut, use_container_width=True)

    with v1_c2:
        if not active_df.empty:
            if "BILLED_FLAG" in active_df.columns:
                grp_disc = active_df.groupby(["DISCOM", "BILLED_FLAG"]).apply(
                    lambda g: int(g.groupby(["DISCOM", "ACCT_ID"]).ngroups)
                ).reset_index(name="Consumers")
            elif "billed_consumers" in active_df.columns:
                b_df = active_df.groupby("DISCOM")["billed_consumers"].sum().reset_index(name="Consumers")
                b_df["BILLED_FLAG"] = "Billed"
                ub_df = active_df.groupby("DISCOM")["unbilled_consumers"].sum().reset_index(name="Consumers")
                ub_df["BILLED_FLAG"] = "Unbilled"
                grp_disc = pd.concat([b_df, ub_df], ignore_index=True)
            else:
                grp_disc = pd.DataFrame()
            if not grp_disc.empty:
                fig_disc = px.bar(
                    grp_disc, x="DISCOM", y="Consumers", color="BILLED_FLAG", barmode="group",
                    title="<b>Billed Consumers by DISCOM</b>",
                    color_discrete_map={"Billed": "#10B981", "Unbilled": "#EF4444"},
                    text=grp_disc["Consumers"].apply(lambda v: format_in(v)),
                )
                fig_disc.update_layout(height=300, margin=dict(l=10, r=10, t=35, b=10))
                st.plotly_chart(fig_disc, use_container_width=True)

with tab2:
    v2_c1, v2_c2 = st.columns(2)
    with v2_c1:
        if not active_df.empty:
            e_col = "CONSUMPTION_CURR_MNTH" if "CONSUMPTION_CURR_MNTH" in active_df.columns else "sold_units_kwh"
            grp_e_disc = active_df.groupby("DISCOM")[e_col].sum().reset_index()
            grp_e_disc["MU"] = grp_e_disc[e_col] / 1e6
            fig_e1 = px.bar(
                grp_e_disc, x="DISCOM", y="MU", color="DISCOM",
                title="<b>Sold Units (Million Units MU) by DISCOM</b>",
                text=grp_e_disc["MU"].apply(lambda v: format_in(v, 2)),
            )
            fig_e1.update_layout(height=320, margin=dict(l=10, r=10, t=35, b=10), showlegend=False)
            st.plotly_chart(fig_e1, use_container_width=True)

    with v2_c2:
        if not active_df.empty:
            e_col = "CONSUMPTION_CURR_MNTH" if "CONSUMPTION_CURR_MNTH" in active_df.columns else "sold_units_kwh"
            rng_col = "LOAD_RANGE" if "LOAD_RANGE" in active_df.columns else "ZONE_NAME"
            grp_e_rng = active_df.groupby(rng_col)[e_col].sum().reset_index()
            grp_e_rng["MU"] = grp_e_rng[e_col] / 1e6
            fig_e2 = px.bar(
                grp_e_rng, x=rng_col, y="MU", color=rng_col,
                title=f"<b>Sold Units (MU) by {rng_col}</b>",
                text=grp_e_rng["MU"].apply(lambda v: format_in(v, 2)),
            )
            fig_e2.update_layout(height=320, margin=dict(l=10, r=10, t=35, b=10), showlegend=False)
            st.plotly_chart(fig_e2, use_container_width=True)

with tab3:
    v3_c1, v3_c2 = st.columns(2)
    with v3_c1:
        if not active_df.empty:
            ca_c = "CURRENT_ASSESSMENT" if "CURRENT_ASSESSMENT" in active_df.columns else "current_assessment"
            pay_c = "TOTAL_PAY_AMT" if "TOTAL_PAY_AMT" in active_df.columns else "payment_amount"
            grp_rev = active_df.groupby("DISCOM").agg({
                ca_c: lambda x: x.sum() / 1e7,
                pay_c: lambda x: x.sum() / 1e7,
            }).reset_index().rename(columns={ca_c: "Assessment (₹ Cr)", pay_c: "Realization (₹ Cr)"})
            grp_melt = grp_rev.melt(id_vars="DISCOM", value_vars=["Assessment (₹ Cr)", "Realization (₹ Cr)"], var_name="Metric", value_name="Amount_Cr")
            fig_rev = px.bar(
                grp_melt, x="DISCOM", y="Amount_Cr", color="Metric", barmode="group",
                title="<b>Current Assessment vs Payment Realization (₹ Crore)</b>",
                color_discrete_map={"Assessment (₹ Cr)": "#38BDF8", "Realization (₹ Cr)": "#10B981"},
                text=grp_melt["Amount_Cr"].apply(lambda v: format_in(v, 2)),
            )
            fig_rev.update_layout(height=320, margin=dict(l=10, r=10, t=35, b=10))
            st.plotly_chart(fig_rev, use_container_width=True)

    with v3_c2:
        if not active_df.empty:
            out_c = "TOTAL_OUTSTANDING" if "TOTAL_OUTSTANDING" in active_df.columns else "total_outstanding"
            grp_out = active_df.groupby("DISCOM")[out_c].sum().reset_index()
            grp_out["Outstanding_Cr"] = grp_out[out_c] / 1e7
            fig_out = px.bar(
                grp_out, x="DISCOM", y="Outstanding_Cr", color="DISCOM",
                title="<b>Total Outstanding Balance by DISCOM (₹ Crore)</b>",
                text=grp_out["Outstanding_Cr"].apply(lambda v: format_in(v, 2)),
            )
            fig_out.update_layout(height=320, margin=dict(l=10, r=10, t=35, b=10), showlegend=False)
            st.plotly_chart(fig_out, use_container_width=True)

with tab4:
    v4_c1, v4_c2 = st.columns(2)
    with v4_c1:
        if not active_df.empty:
            if "SMART_METER_FLAG" in active_df.columns:
                grp_sm = active_df["SMART_METER_FLAG"].value_counts().reset_index()
                grp_sm.columns = ["Smart_Meter", "Consumers"]
            elif "smart_meter_consumers" in active_df.columns:
                sm_y = int(active_df["smart_meter_consumers"].sum())
                sm_n = max(0, int(active_df["total_consumers"].sum()) - sm_y)
                grp_sm = pd.DataFrame([{"Smart_Meter": "YES", "Consumers": sm_y}, {"Smart_Meter": "NO", "Consumers": sm_n}])
            else:
                grp_sm = pd.DataFrame()
            if not grp_sm.empty and grp_sm["Consumers"].sum() > 0:
                fig_sm = px.pie(
                    grp_sm, names="Smart_Meter", values="Consumers", hole=0.5,
                    title="<b>Smart Metered Consumers Distribution</b>",
                    color="Smart_Meter", color_discrete_map={"YES": "#06B6D4", "NO": "#64748B"},
                )
                fig_sm.update_layout(height=300, margin=dict(l=10, r=10, t=35, b=10))
                st.plotly_chart(fig_sm, use_container_width=True)

    with v4_c2:
        if not active_df.empty:
            if "OA_CONFIG" in active_df.columns:
                grp_oa = active_df["OA_CONFIG"].value_counts().reset_index()
                grp_oa.columns = ["OA_Config", "Consumers"]
            elif "oa_consumers" in active_df.columns:
                oa_y = int(active_df["oa_consumers"].sum())
                oa_n = max(0, int(active_df["total_consumers"].sum()) - oa_y)
                grp_oa = pd.DataFrame([{"OA_Config": "YES", "Consumers": oa_y}, {"OA_Config": "NO", "Consumers": oa_n}])
            else:
                grp_oa = pd.DataFrame()
            if not grp_oa.empty and grp_oa["Consumers"].sum() > 0:
                fig_oa = px.pie(
                    grp_oa, names="OA_Config", values="Consumers", hole=0.5,
                    title="<b>Open Access Configuration Distribution</b>",
                    color="OA_Config", color_discrete_map={"YES": "#8B5CF6", "NO": "#94A3B8"},
                )
                fig_oa.update_layout(height=300, margin=dict(l=10, r=10, t=35, b=10))
                st.plotly_chart(fig_oa, use_container_width=True)

# ----------------- 5. CONSUMER-LEVEL / DIVISION-LEVEL DOSSIER TABLE (RULE #6) -----------------
st.markdown("<hr style='margin: 14px 0 16px 0; border: none; border-top: 1px solid #334155;'/>", unsafe_allow_html=True)

table_df = active_df.copy()
drill_type = st.session_state.drilldown_filter

if not is_summary_mode:
    if "BILLED_FLAG" in table_df.columns and drill_type in ("Billed", "Unbilled"):
        table_df = table_df[table_df["BILLED_FLAG"] == drill_type]
    elif "PAID_FLAG" in table_df.columns and drill_type == "Paid":
        table_df = table_df[table_df["PAID_FLAG"] == "Paid"]
    elif "TOTAL_OUTSTANDING" in table_df.columns and drill_type == "Outstanding":
        table_df = table_df[table_df["TOTAL_OUTSTANDING"] > 0]
elif drill_type != "All":
    st.info(
        f"ℹ️ Active cohort drilldown **`{drill_type}`** applies to individual consumer records. "
        "Showing all division summary rows below — switch to **⚡ Open Access Register** mode for consumer-level cohort drilldowns."
    )

section_title = "📋 Detailed Consumer Records (Strict 1:1 Parity)" if not is_summary_mode else "📋 Division-Level Summary Records (Statewide Mode)"
row_unit_txt = "Qualifying Records" if not is_summary_mode else "Division Rows"

st.markdown(f"""
<div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 8px;">
    <div>
        <span style="font-size: 1.15rem; font-weight: 700; color: #F8FAFC;">{section_title}</span>
        <span style="font-size: 0.82rem; color: #94A3B8; margin-left: 10px;">Active Cohort: <b style="color: #38BDF8;">{drill_type}</b></span>
    </div>
    <div style="font-size: 0.85rem; color: #10B981; font-weight: 600;">
        ✓ Exactly {format_in(len(table_df))} {row_unit_txt}
    </div>
</div>
""", unsafe_allow_html=True)

t_col1, t_col2, t_col3 = st.columns([3, 2, 2])
with t_col1:
    search_term = st.text_input(
        "Search Table:",
        placeholder="Type Account ID, Consumer Name, Division, Circle, Zone, or Meter No...",
        label_visibility="collapsed",
    ).strip().upper()
with t_col2:
    preset_names = list(COLUMN_PRESETS.keys()) + ["All Available Columns"]
    col_preset = st.selectbox("Column Preset:", preset_names, index=0, label_visibility="collapsed")
with t_col3:
    records_per_page = st.selectbox("Page Size:", options=DEFAULT_PAGE_SIZE_OPTIONS, index=1, label_visibility="collapsed")

if search_term and not table_df.empty:
    target_search_fields = [c for c in SEARCH_FIELDS if c in table_df.columns]
    mask = pd.Series([False] * len(table_df), index=table_df.index)
    for c in target_search_fields:
        mask = mask | table_df[c].astype(str).str.upper().str.contains(search_term, na=False, regex=False)
    table_df = table_df[mask]

if is_summary_mode:
    chosen_cols = [c for c in SUMMARY_VIEW_COLUMNS if c in table_df.columns] if col_preset != "All Available Columns" else list(table_df.columns)
elif col_preset in COLUMN_PRESETS:
    chosen_cols = COLUMN_PRESETS[col_preset]
else:
    chosen_cols = list(table_df.columns)

final_cols = [c for c in chosen_cols if c in table_df.columns] or list(table_df.columns)

total_table_rows = len(table_df)
total_pages = max(1, math.ceil(total_table_rows / records_per_page))
pg_c1, pg_c2, pg_c3 = st.columns([2, 3, 2])
with pg_c2:
    selected_page = st.number_input(f"Page (1 to {total_pages}):", min_value=1, max_value=total_pages, value=1, step=1)

idx_start = (selected_page - 1) * records_per_page
idx_end = min(idx_start + records_per_page, total_table_rows)

st.dataframe(table_df.iloc[idx_start:idx_end][final_cols], use_container_width=True, hide_index=True)
st.caption(
    f"Displaying rows {format_in(idx_start + 1 if total_table_rows > 0 else 0)} to {format_in(idx_end)} "
    f"of {format_in(total_table_rows)} {row_unit_txt.lower()}."
)

# ----------------- 6. TIERED EXPORT REPORTS ENGINE (RULES #6, #13.9, #14) -----------------
st.markdown("<hr style='margin: 12px 0 10px 0; border: none; border-top: 1px solid #334155;'/>", unsafe_allow_html=True)

exp_sel_c1, exp_sel_c2 = st.columns([3, 4])
with exp_sel_c1:
    export_column_mode = st.radio(
        "Export Column Scope:",
        options=[
            f"All Available Columns ({format_in(len(table_df.columns))} Columns - Full Master Register)",
            f"Active View Preset Columns Only ({format_in(len(final_cols))} Columns)",
        ],
        index=0,
        horizontal=True,
        help="Exports all authentic & derived columns by default, preserving strict 1:1 row parity.",
    )

if export_column_mode.startswith("All Available Columns"):
    export_dataset = table_df[list(table_df.columns)]
    n_exp_cols = len(table_df.columns)
else:
    export_dataset = table_df[final_cols]
    n_exp_cols = len(final_cols)

export_prefix = "Open_Access_Consumers" if not is_summary_mode else "Statewide_Division_Summary"
d_col1, d_col2 = st.columns(2)

with d_col1:
    excel_bytes = generate_excel_export(
        export_dataset,
        title=export_prefix,
        sheet_name="Consumer Details" if not is_summary_mode else "Division Summary",
        highlight_totals=False,
    )
    st.download_button(
        label=f"📥 Download Exact Records as Excel (.xlsx) [{format_in(n_exp_cols)} Columns • {format_in(len(table_df))} Rows]",
        data=excel_bytes,
        file_name=f"{export_prefix}_{effective_month}_{effective_year}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

with d_col2:
    _csv_rows, csv_bytes = export_csv_duckdb(export_dataset, out_path=None, gzip_compress=False)
    st.download_button(
        label=f"📥 Download Exact Records as CSV (.csv) [{format_in(n_exp_cols)} Columns • {format_in(len(table_df))} Rows]",
        data=csv_bytes or b"",
        file_name=f"{export_prefix}_{effective_month}_{effective_year}.csv",
        mime="text/csv",
        use_container_width=True,
    )
