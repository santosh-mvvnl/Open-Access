r"""
Centralized Configuration Module for Open Access Consumers & Billing Revenue Analysis.
Conforms to Universal Agent Rules (global.md):
- Rule #9: Avoid Hard-Coding and Build Generalized, Configurable Solutions
- Rule #13.9: Configurable Export Thresholds (Auto-Format, Tiered Styled vs Streaming Excel)
- Rule #14: DuckDB Default Database & Parquet ZSTD Settings
All filesystem paths and operational thresholds support environment-variable overrides.
"""

import ctypes
import math
import os
import re
import shutil
import sys
from typing import Dict, List, Any, Optional

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))

# ----------------- PATHS (ENV-OVERRIDABLE; NO SILENT AUTO-IMPORT, RULE #15) -----------------
DEFAULT_MASTER_DATA_DIR: str = os.environ.get("OA_MASTER_DATA_DIR", "")
DEFAULT_MAPPING_PATH: str = os.environ.get("OA_DIVISION_MAPPING_PATH", "")
CACHE_DIR: str = os.environ.get("OA_CACHE_DIR", os.path.join(PROJECT_ROOT, "data_cache"))
OUTPUT_DIR: str = os.environ.get("OA_OUTPUT_DIR", os.path.join(PROJECT_ROOT, "output"))
DEFAULT_TEMP_SPILL_DIR: str = os.environ.get(
    "DUCKDB_TEMP_DIR", os.path.join(PROJECT_ROOT, "temp", "duckdb_spill")
)
BROWSE_INITIAL_DIR: str = os.environ.get("OA_BROWSE_INITIAL_DIR", r"D:\Master Data")
MAPPING_BROWSE_INITIAL_DIR: str = os.environ.get(
    "OA_MAPPING_BROWSE_INITIAL_DIR", r"D:\Division Name Mapping"
)

# ----------------- DUCKDB & INGESTION SETTINGS (RULE #14 & #14.12) -----------------
PARQUET_COMPRESSION: str = os.environ.get("OA_PARQUET_COMPRESSION", "ZSTD")
MIN_ARCHIVE_BYTES: int = int(os.environ.get("OA_MIN_ARCHIVE_BYTES", 500))
DEFAULT_OA_SUBSTRING: str = os.environ.get("OA_CONFIG_SUBSTRING", "OA")
DEFAULT_SMART_METER_SUBSTRING: str = os.environ.get("SMART_METER_SUBSTRING", "MD")
DUCKDB_MEM_PER_THREAD_BYTES: int = int(0.75 * (1024 ** 3))
DUCKDB_MIN_MEMORY_BYTES: int = 512 * (1024 ** 2)
DUCKDB_MIN_TEMP_BYTES: int = 1 * (1024 ** 3)
DUCKDB_EXPANSION_FACTOR: float = float(os.environ.get("OA_DUCKDB_EXPANSION_FACTOR", 4.0))


def _format_bytes_duckdb(num_bytes: int) -> str:
    """Formats integer byte counts as DuckDB-compatible MiB/GiB strings."""
    b = max(1, int(num_bytes))
    gib = 1024 ** 3
    mib = 1024 ** 2
    if b >= gib:
        return f"{max(1, round(b / gib, 2)):g}GiB"
    return f"{max(1, int(b // mib))}MiB"


def format_bytes_human(num_bytes: float) -> str:
    """Formats byte counts for audit transparency displays."""
    val = max(0.0, float(num_bytes or 0.0))
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if val < 1024.0 or unit == "TB":
            return f"{val:.2f} {unit}" if unit != "B" else f"{int(val)} B"
        val /= 1024.0
    return f"{val:.2f} TB"


def parse_size_to_bytes(size_str: Optional[str]) -> Optional[int]:
    """Parses DuckDB-style size strings (e.g. '4GiB', '2048MB', '500M') into bytes."""
    if not size_str:
        return None
    m = re.match(r"^\s*(\d+(?:\.\d+)?)\s*(B|KB|KIB|K|MB|MIB|M|GB|GIB|G|TB|TIB|T)?\s*$", str(size_str), re.IGNORECASE)
    if not m:
        return None
    val = float(m.group(1))
    unit = (m.group(2) or "B").upper()
    mult = {
        "B": 1,
        "K": 1000, "KB": 1000, "KIB": 1024,
        "M": 1000 ** 2, "MB": 1000 ** 2, "MIB": 1024 ** 2,
        "G": 1000 ** 3, "GB": 1000 ** 3, "GIB": 1024 ** 3,
        "T": 1000 ** 4, "TB": 1000 ** 4, "TIB": 1024 ** 4,
    }.get(unit, 1)
    return int(val * mult)


def detect_host_resources(temp_dir: Optional[str] = None) -> Dict[str, Any]:
    """
    Detects host CPU cores, total/available RAM, and free disk space for temp spilling (Rule #14.12).
    Uses psutil if available, with OS stdlib fallbacks (Windows GlobalMemoryStatusEx, /proc/meminfo, os.sysconf).
    """
    cpu_cores = max(1, os.cpu_count() or 2)
    total_ram: Optional[int] = None
    avail_ram: Optional[int] = None
    ram_source = "fallback"

    try:
        import psutil  # type: ignore
        vm = psutil.virtual_memory()
        total_ram = int(vm.total)
        avail_ram = int(vm.available)
        ram_source = "psutil"
    except Exception:
        pass

    if total_ram is None or avail_ram is None:
        if sys.platform.startswith("win"):
            try:
                class _MEMORYSTATUSEX(ctypes.Structure):
                    _fields_ = [
                        ("dwLength", ctypes.c_ulong),
                        ("dwMemoryLoad", ctypes.c_ulong),
                        ("ullTotalPhys", ctypes.c_ulonglong),
                        ("ullAvailPhys", ctypes.c_ulonglong),
                        ("ullTotalPageFile", ctypes.c_ulonglong),
                        ("ullAvailPageFile", ctypes.c_ulonglong),
                        ("ullTotalVirtual", ctypes.c_ulonglong),
                        ("ullAvailVirtual", ctypes.c_ulonglong),
                        ("ullAvailExtendedVirtual", ctypes.c_ulonglong),
                    ]
                stat = _MEMORYSTATUSEX()
                stat.dwLength = ctypes.sizeof(_MEMORYSTATUSEX)
                if ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(stat)):
                    total_ram = int(stat.ullTotalPhys)
                    avail_ram = int(stat.ullAvailPhys)
                    ram_source = "GlobalMemoryStatusEx"
            except Exception:
                pass
        elif os.path.exists("/proc/meminfo"):
            try:
                info: Dict[str, int] = {}
                with open("/proc/meminfo", "r", encoding="utf-8") as fh:
                    for line in fh:
                        parts = line.split(":")
                        if len(parts) == 2:
                            nums = parts[1].strip().split()
                            if nums and nums[0].isdigit():
                                info[parts[0].strip()] = int(nums[0]) * 1024
                if "MemTotal" in info:
                    total_ram = info["MemTotal"]
                    avail_ram = info.get("MemAvailable", info.get("MemFree", total_ram // 2))
                    ram_source = "/proc/meminfo"
            except Exception:
                pass
        elif hasattr(os, "sysconf"):
            try:
                page_size = os.sysconf("SC_PAGE_SIZE")
                phys_pages = os.sysconf("SC_PHYS_PAGES")
                avail_pages = os.sysconf("SC_AVPHYS_PAGES") if "SC_AVPHYS_PAGES" in os.sysconf_names else phys_pages // 2
                total_ram = int(page_size * phys_pages)
                avail_ram = int(page_size * avail_pages)
                ram_source = "os.sysconf"
            except Exception:
                pass

    if total_ram is None or total_ram <= 0:
        total_ram = 2 * (1024 ** 3)
    if avail_ram is None or avail_ram <= 0:
        avail_ram = max(512 * (1024 ** 2), total_ram // 2)

    target_temp = temp_dir or DEFAULT_TEMP_SPILL_DIR
    probe_path = target_temp
    while probe_path and not os.path.exists(probe_path):
        parent = os.path.dirname(probe_path)
        if parent == probe_path:
            break
        probe_path = parent
    try:
        free_disk = int(shutil.disk_usage(probe_path or PROJECT_ROOT).free)
    except Exception:
        free_disk = 4 * (1024 ** 3)

    return {
        "cpu_cores": cpu_cores,
        "total_ram_bytes": total_ram,
        "avail_ram_bytes": avail_ram,
        "free_disk_bytes": free_disk,
        "ram_source": ram_source,
    }


def compute_duckdb_resource_limits(
    threads_override: Optional[int] = None,
    memory_limit_override: Optional[str] = None,
    temp_dir_override: Optional[str] = None,
    max_temp_size_override: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Computes safe, host-aware DuckDB runtime resource limits per Rule #14.12:
    - memory_limit = max(512 MiB, min(65% available RAM, 50% total RAM))
    - threads bounded by CPU headroom (cores // 2) and ~0.75 GiB per thread
    - max_temp_directory_size = max(1 GiB, 50% free disk)
    Honors env vars: DUCKDB_THREADS, DUCKDB_MEMORY_LIMIT, DUCKDB_TEMP_DIR, DUCKDB_MAX_TEMP_SIZE
    (with OA_DUCKDB_THREADS fallback) and explicit parameter/CLI overrides.
    """
    temp_dir = temp_dir_override or os.environ.get("DUCKDB_TEMP_DIR") or DEFAULT_TEMP_SPILL_DIR
    os.makedirs(temp_dir, exist_ok=True)
    host = detect_host_resources(temp_dir)

    env_mem = memory_limit_override or os.environ.get("DUCKDB_MEMORY_LIMIT")
    if env_mem:
        mem_bytes = parse_size_to_bytes(env_mem) or max(
            DUCKDB_MIN_MEMORY_BYTES,
            min(int(host["avail_ram_bytes"] * 0.65), int(host["total_ram_bytes"] * 0.50)),
        )
        mem_limit_str = env_mem.strip()
    else:
        mem_bytes = max(
            DUCKDB_MIN_MEMORY_BYTES,
            min(int(host["avail_ram_bytes"] * 0.65), int(host["total_ram_bytes"] * 0.50)),
        )
        mem_limit_str = _format_bytes_duckdb(mem_bytes)

    env_threads_raw = threads_override if threads_override is not None else (
        os.environ.get("DUCKDB_THREADS") or os.environ.get("OA_DUCKDB_THREADS")
    )
    if env_threads_raw is not None and str(env_threads_raw).strip() != "":
        threads = max(1, int(env_threads_raw))
    else:
        cpu_bound = max(1, host["cpu_cores"] // 2)
        mem_bound = max(1, mem_bytes // DUCKDB_MEM_PER_THREAD_BYTES)
        threads = max(1, min(cpu_bound, mem_bound))

    env_temp_max = max_temp_size_override or os.environ.get("DUCKDB_MAX_TEMP_SIZE")
    if env_temp_max:
        max_temp_bytes = parse_size_to_bytes(env_temp_max) or max(DUCKDB_MIN_TEMP_BYTES, int(host["free_disk_bytes"] * 0.50))
        max_temp_str = env_temp_max.strip()
    else:
        max_temp_bytes = max(DUCKDB_MIN_TEMP_BYTES, int(host["free_disk_bytes"] * 0.50))
        max_temp_str = _format_bytes_duckdb(max_temp_bytes)

    return {
        "threads": threads,
        "memory_limit": mem_limit_str,
        "memory_limit_bytes": mem_bytes,
        "temp_directory": temp_dir,
        "max_temp_directory_size": max_temp_str,
        "max_temp_directory_size_bytes": max_temp_bytes,
        "enable_external_file_cache": False,
        "host": host,
    }


DUCKDB_THREADS: int = compute_duckdb_resource_limits()["threads"]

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
