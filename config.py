r"""
Centralized Configuration Module for Open Access Consumers & Billing Revenue Analysis.
Conforms to Universal Agent Rules (global.md):
- Rule #9: Avoid Hard-Coding and Build Generalized, Configurable Solutions
- Rule #13.9: Configurable Export Thresholds (Auto-Format, Tiered Styled vs Streaming Excel)
- Rule #14: DuckDB Default Database & Parquet ZSTD Settings
All filesystem paths and operational thresholds support environment-variable overrides.
"""

import os
from typing import Dict, List, Any, Optional

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))

# ----------------- PATHS (ENV-OVERRIDABLE) -----------------
DEFAULT_MASTER_DATA_DIR: str = os.environ.get("OA_MASTER_DATA_DIR", r"D:\Master Data\102026")
DEFAULT_MAPPING_PATH: str = os.environ.get(
    "OA_DIVISION_MAPPING_PATH",
    r"D:\Division Name Mapping\UPPCL Division Code Mapping.xlsx"
)
CACHE_DIR: str = os.environ.get("OA_CACHE_DIR", os.path.join(PROJECT_ROOT, "data_cache"))
OUTPUT_DIR: str = os.environ.get("OA_OUTPUT_DIR", os.path.join(PROJECT_ROOT, "output"))
BROWSE_INITIAL_DIR: str = os.environ.get("OA_BROWSE_INITIAL_DIR", r"D:\Master Data")

# ----------------- DUCKDB & INGESTION SETTINGS (RULE #14) -----------------
DUCKDB_THREADS: int = int(os.environ.get("OA_DUCKDB_THREADS", max(1, os.cpu_count() or 4)))
PARQUET_COMPRESSION: str = os.environ.get("OA_PARQUET_COMPRESSION", "ZSTD")
MIN_ARCHIVE_BYTES: int = int(os.environ.get("OA_MIN_ARCHIVE_BYTES", 500))
DEFAULT_OA_SUBSTRING: str = os.environ.get("OA_CONFIG_SUBSTRING", "OA")
DEFAULT_SMART_METER_SUBSTRING: str = os.environ.get("SMART_METER_SUBSTRING", "MD")

# ----------------- EXPORT THRESHOLDS (RULE #13.9) -----------------
AUTO_EXCEL_MAX_ROWS: int = int(os.environ.get("AUTO_EXCEL_MAX_ROWS", 100_000))
AUTO_EXCEL_MAX_CELLS: int = int(os.environ.get("AUTO_EXCEL_MAX_CELLS", 5_000_000))
STYLED_EXCEL_MAX_ROWS: int = int(os.environ.get("STYLED_EXCEL_MAX_ROWS", 10_000))
EXCEL_MAX_DATA_ROWS: int = 1_048_575  # Excel technical row ceiling minus header row
EXPORT_STREAM_BATCH_SIZE: int = int(os.environ.get("EXPORT_STREAM_BATCH_SIZE", 50_000))

# Indian Number Formats for Excel (Rule #8)
EXCEL_INT_FORMAT: str = "#,##,##0"
EXCEL_FLOAT_FORMAT: str = "#,##,##0.00"

# Styled Workbook Color Palette
EXCEL_THEME: Dict[str, str] = {
    "header_fill": "1E3A8A",
    "header_font": "FFFFFF",
    "border_color": "D1D5DB",
    "subtotal_fill": "F1F5F9",
    "subtotal_font": "1E293B",
    "grand_total_fill": "CBD5E1",
    "grand_total_font": "0F172A",
}

# ----------------- DOMAIN TAXONOMY -----------------
LOAD_RANGE_ORDER: List[str] = [
    "1-4 KW", "5-9 KW", "10-24 KW", "25-50 KW", "Above 50 KW", "Unknown/Invalid"
]

NUMERIC_METRIC_COLUMNS: List[str] = [
    "CONSUMPTION_CURR_MNTH", "CURRENT_ASSESSMENT", "CA_EX_SUBS",
    "TOTAL_PAY_AMT", "TOTAL_OUTSTANDING", "BILLED_AMOUNT", "ARREAR"
]

# Administrative Hierarchy Rollup Chains
HIERARCHY_LEVEL_CHAINS: Dict[str, List[str]] = {
    "DISCOM": ["DISCOM"],
    "ZONE_NAME": ["DISCOM", "ZONE_NAME"],
    "CIRCLE_NAME": ["DISCOM", "ZONE_NAME", "CIRCLE_NAME"],
    "DIVISION_NAME": ["DISCOM", "ZONE_NAME", "CIRCLE_NAME", "DIVISION_NAME"],
}

ADMIN_LEVEL_LABELS: Dict[str, str] = {
    "🏛️ DISCOM": "DISCOM",
    "🏢 Zone": "ZONE_NAME",
    "🏬 Circle": "CIRCLE_NAME",
    "⚡ Division": "DIVISION_NAME",
}

# ----------------- CONTEXTUAL FILTER DEFINITIONS (RULE #7) -----------------
# Each entry: dict with id, label, column, key, band, default_selected (optional)
# Note: Per commit 64f2ecf (explicit project requirement), 5. OPR_FLAG defaults to ["Y"]
# in granular Open Access mode to isolate active operational OA consumers initially.
# Users can check 'N' or '(Select All)' at any time to include disconnected records.
FILTER_DEFINITIONS: List[Dict[str, Any]] = [
    # Band 1: Administrative Hierarchy (Filters 1-4)
    {"id": 1, "label": "1. DISCOM", "column": "DISCOM", "key": "af_discom", "band": 1},
    {"id": 2, "label": "2. Zone", "column": "ZONE_NAME", "key": "af_zone", "band": 1},
    {"id": 3, "label": "3. Circle", "column": "CIRCLE_NAME", "key": "af_circle", "band": 1},
    {"id": 4, "label": "4. Division", "column": "DIVISION_NAME", "key": "af_division", "band": 1},
    # Band 2: Operational, Billing & Technical Flags (Filters 5-11)
    {"id": 5, "label": "5. OPR_FLAG", "column": "OPR_FLG", "key": "af_opr", "band": 2, "default_selected": ["Y"]},
    {"id": 6, "label": "6. Tariff Category", "column": "TARIFF_CATEGORY", "key": "af_tariff", "band": 2},
    {"id": 7, "label": "7. Billed Flag", "column": "BILLED_FLAG", "key": "af_billed", "band": 2},
    {"id": 8, "label": "8. Paid Flag", "column": "PAID_FLAG", "key": "af_paid", "band": 2},
    {"id": 9, "label": "9. OA Config", "column": "OA_CONFIG", "key": "af_oa", "band": 2},
    {"id": 10, "label": "10. Smart Meter Flag", "column": "SMART_METER_FLAG", "key": "af_sm", "band": 2},
    {"id": 11, "label": "11. Load Range", "column": "LOAD_RANGE", "key": "af_load_range", "band": 2, "order": LOAD_RANGE_ORDER},
    # Band 3: Metering, Reading & Connection Profile (Filters 12-22)
    {"id": 12, "label": "12. SUPPLY_TYPE", "column": "SUPPLY_TYPE", "key": "af_supply_type", "band": 3},
    {"id": 13, "label": "13. TYPE_of_Connection", "column": "CONNECTION_TYPE", "key": "af_conn_type", "band": 3},
    {"id": 14, "label": "14. BILL_CYC_CD", "column": "BILL_CYC_CD", "key": "af_bill_cyc", "band": 3},
    {"id": 15, "label": "15. MTR_TYPE_CD", "column": "MTR_TYPE_CD", "key": "af_mtr_type", "band": 3},
    {"id": 16, "label": "16. MTR_CONFIG_TY_CD", "column": "MTR_CONFIG_TY_CD", "key": "af_mtr_cfg", "band": 3},
    {"id": 17, "label": "17. MTR_MAKE", "column": "MTR_MAKE", "key": "af_mtr_make", "band": 3},
    {"id": 18, "label": "18. MR_SOURCE_CD", "column": "MR_SOURCE_CD", "key": "af_mr_src", "band": 3},
    {"id": 19, "label": "19. METER_READ_REMARK", "column": "METER_READ_REMARK", "key": "af_mr_remark", "band": 3},
    {"id": 20, "label": "20. BILL_BASIS", "column": "BILL_BASIS", "key": "af_bill_basis", "band": 3},
    {"id": 21, "label": "21. INF_BILL", "column": "INF_BILL", "key": "af_inf_bill", "band": 3},
    {"id": 22, "label": "22. PRESYS_CD", "column": "CMPRESYS_CODE", "alt_columns": ["CMPRESYS_CD", "PRESYS_CD"], "key": "af_presys", "band": 3},
]

# Full Statewide Summary Mode supports these summary columns cleanly
SUMMARY_VIEW_COLUMNS: List[str] = [
    "DISCOM", "ZONE_NAME", "CIRCLE_NAME", "DIVISION_NAME", "DIV_CODE",
    "total_consumers", "billed_consumers", "unbilled_consumers",
    "sold_units_kwh", "current_assessment", "ca_ex_subs",
    "payment_count", "payment_amount", "total_outstanding",
    "oa_consumers", "smart_meter_consumers",
]

# ----------------- TABLE COLUMN PRESETS -----------------
COLUMN_PRESETS: Dict[str, List[str]] = {
    "Standard Executive View": [
        "DISCOM_ACCT_ID", "ACCT_ID", "NAME", "DISCOM", "ZONE_NAME", "CIRCLE_NAME", "DIVISION_NAME",
        "SUPPLY_TYPE", "TARIFF_CATEGORY", "LOAD", "LOAD_UNIT", "LOAD_KW", "LOAD_RANGE",
        "OPR_FLG", "BILLED_FLAG", "PAID_FLAG", "LAST_BILL_DATE",
        "CONSUMPTION_CURR_MNTH", "CURRENT_ASSESSMENT", "CA_EX_SUBS",
        "TOTAL_PAY_AMT", "TOTAL_OUTSTANDING", "MTR_CONFIG_TY_CD", "OA_CONFIG", "SMART_METER_FLAG",
    ],
    "Billing & Financial": [
        "DISCOM_ACCT_ID", "ACCT_ID", "NAME", "DISCOM", "DIVISION_NAME", "SUPPLY_TYPE", "TARIFF_CATEGORY",
        "LAST_BILL_DATE", "BILLED_FLAG", "CONSUMPTION_CURR_MNTH", "BILLED_AMOUNT",
        "CURRENT_ASSESSMENT", "CA_EX_SUBS", "ENERGY_AMT", "NON_ENERGY_AMT",
        "PAY_AMT", "TOTAL_PAY_AMT", "PAID_FLAG", "PAY_DATE", "TOTAL_OUTSTANDING", "ARREAR",
    ],
    "Technical & Metering": [
        "DISCOM_ACCT_ID", "ACCT_ID", "NAME", "DISCOM", "DIVISION_NAME", "LOAD", "LOAD_UNIT", "LOAD_KW", "LOAD_RANGE",
        "SERIAL_NBR", "MTR_MAKE", "MTR_TYPE_CD", "MTR_CONFIG_TY_CD", "OA_CONFIG",
        "CMPRESYS_CODE", "SMART_METER_FLAG", "OPENING_READING_KWH", "CLOSING_READING_KWH",
        "CONSUMPTION_CURR_MNTH", "POWER_FACTOR", "METER_READ_REMARK",
    ],
}

SEARCH_FIELDS: List[str] = [
    "DISCOM_ACCT_ID", "ACCT_ID", "NAME", "DIV_CODE", "DIVISION_NAME",
    "CIRCLE_NAME", "ZONE_NAME", "DISCOM", "SERIAL_NBR", "METER_BADGE_NO", "SCNO", "KNO",
]

DEFAULT_PAGE_SIZE_OPTIONS: List[int] = [25, 50, 100, 250, 500, 1000]


def resolve_column(available_columns: List[str], preferred: str, alt_columns: Optional[List[str]] = None) -> Optional[str]:
    """Resolves a logical column name against actual dataset schema columns (Rule #9)."""
    col_set = set(available_columns)
    if preferred in col_set:
        return preferred
    for alt in (alt_columns or []):
        if alt in col_set:
            return alt
    return None
