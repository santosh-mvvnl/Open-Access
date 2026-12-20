#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""
Open Access Consumers & Billing Revenue Analysis — Standalone CMD Script.
Self-contained, portable, zero project-module dependencies.

Usage (Windows CMD / PowerShell):
    python open_access_analysis_standalone.py
    python open_access_analysis_standalone.py --data-dir "D:\Master Data\102026" --admin-level circle
    python open_access_analysis_standalone.py --discom MVVNL,PVVNL --opr-flag Y --format auto
    python open_access_analysis_standalone.py --mode full --data-dir "D:\Master Data\102026" --format xlsx

Complies with Universal Agent Rules (global.md):
- Rule #4:  Strict Zero Synthetic Data Policy (pure authentic portal data)
- Rule #6:  Strict 1:1 Summary-to-List Count Parity ([PARITY OK] / [PARITY MISMATCH])
- Rule #8:  Indian Number Formatting (en-IN comma grouping & Excel #,##,##0 / #,##,##0.00)
- Rule #9:  Configurable paths, env vars, and thresholds (zero hard-coded secrets)
- Rule #13: Standalone portable CMD script exporting BOTH Summary & Detailed List files
            with auto-format thresholds, native DuckDB COPY CSV, and tiered styled/streaming Excel
- Rule #14: DuckDB as the default database and SQL query engine (ZSTD Parquet caching)
"""

import argparse
import ctypes
import glob
import math
import os
import re
import shutil
import sys
import time
from typing import Any, Callable, Dict, List, Optional, Tuple

# ----------------- DEPENDENCY CHECK (RULE #13.4) -----------------
_MISSING_DEPS: List[str] = []
for _pkg in ("duckdb", "pandas", "numpy", "openpyxl"):
    try:
        __import__(_pkg)
    except ImportError:
        _MISSING_DEPS.append(_pkg)

if _MISSING_DEPS:
    sys.stderr.write(
        "[ERROR] Missing required Python package(s): " + ", ".join(_MISSING_DEPS) + "\n"
        "Please install them via Windows CMD:\n"
        "    pip install " + " ".join(_MISSING_DEPS) + "\n"
    )
    sys.exit(1)

import duckdb
import numpy as np
import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ----------------- CONFIGURABLE DEFAULTS (ENV-OVERRIDABLE, RULES #9, #13.9, #14.12, #15) -----------------
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_MASTER_DATA_DIR = os.environ.get("OA_MASTER_DATA_DIR", None)
DEFAULT_MAPPING_PATH = os.environ.get("OA_DIVISION_MAPPING_PATH", None)
BROWSE_INITIAL_DIR = os.environ.get("OA_BROWSE_INITIAL_DIR", r"D:\Master Data")
MAPPING_BROWSE_INITIAL_DIR = os.environ.get("OA_MAPPING_BROWSE_INITIAL_DIR", r"D:\Division Name Mapping")
DEFAULT_CACHE_DIR = os.environ.get("OA_CACHE_DIR", os.path.join(SCRIPT_DIR, "data_cache"))
DEFAULT_OUTPUT_DIR = os.environ.get("OA_OUTPUT_DIR", os.path.join(SCRIPT_DIR, "output"))
DEFAULT_TEMP_SPILL_DIR = os.environ.get("DUCKDB_TEMP_DIR", os.path.join(SCRIPT_DIR, "temp", "duckdb_spill"))

PARQUET_COMPRESSION = os.environ.get("OA_PARQUET_COMPRESSION", "ZSTD")
MIN_ARCHIVE_BYTES = int(os.environ.get("OA_MIN_ARCHIVE_BYTES", 500))
OA_SUBSTRING = os.environ.get("OA_CONFIG_SUBSTRING", "OA")
SMART_METER_SUBSTRING = os.environ.get("SMART_METER_SUBSTRING", "MD")
DUCKDB_MEM_PER_THREAD_BYTES = int(0.75 * (1024 ** 3))
DUCKDB_MIN_MEMORY_BYTES = 512 * (1024 ** 2)
DUCKDB_MIN_TEMP_BYTES = 1 * (1024 ** 3)
DUCKDB_EXPANSION_FACTOR = float(os.environ.get("OA_DUCKDB_EXPANSION_FACTOR", 4.0))
_RUNTIME_DUCKDB_OVERRIDES: Dict[str, Any] = {}

AUTO_EXCEL_MAX_ROWS = int(os.environ.get("AUTO_EXCEL_MAX_ROWS", 100_000))
AUTO_EXCEL_MAX_CELLS = int(os.environ.get("AUTO_EXCEL_MAX_CELLS", 5_000_000))
STYLED_EXCEL_MAX_ROWS = int(os.environ.get("STYLED_EXCEL_MAX_ROWS", 10_000))
EXCEL_MAX_DATA_ROWS = 1_048_575
EXPORT_STREAM_BATCH_SIZE = int(os.environ.get("EXPORT_STREAM_BATCH_SIZE", 50_000))

EXCEL_INT_FORMAT = "#,##,##0"
EXCEL_FLOAT_FORMAT = "#,##,##0.00"
EXCEL_THEME = {
    "header_fill": "1E3A8A",
    "header_font": "FFFFFF",
    "border_color": "D1D5DB",
    "subtotal_fill": "F1F5F9",
    "subtotal_font": "1E293B",
    "grand_total_fill": "CBD5E1",
    "grand_total_font": "0F172A",
}

DISCOMS = ["DVVNL", "KESCO", "MVVNL", "PuVVNL", "PVVNL"]
MONTH_NAMES = {
    "01": "January", "02": "February", "03": "March", "04": "April",
    "05": "May", "06": "June", "07": "July", "08": "August",
    "09": "September", "10": "October", "11": "November", "12": "December",
}
MONTH_SHORT_TO_NUM = {
    "JAN": "01", "FEB": "02", "MAR": "03", "APR": "04",
    "MAY": "05", "JUN": "06", "JUL": "07", "AUG": "08",
    "SEP": "09", "OCT": "10", "NOV": "11", "DEC": "12",
}
NUM_TO_MONTH_SHORT = {v: k for k, v in MONTH_SHORT_TO_NUM.items()}
NUMERIC_METRIC_COLUMNS = [
    "CONSUMPTION_CURR_MNTH", "CURRENT_ASSESSMENT", "CA_EX_SUBS",
    "TOTAL_PAY_AMT", "TOTAL_OUTSTANDING", "BILLED_AMOUNT", "ARREAR",
]
HIERARCHY_LEVEL_CHAINS = {
    "DISCOM": ["DISCOM"],
    "ZONE_NAME": ["DISCOM", "ZONE_NAME"],
    "CIRCLE_NAME": ["DISCOM", "ZONE_NAME", "CIRCLE_NAME"],
    "DIVISION_NAME": ["DISCOM", "ZONE_NAME", "CIRCLE_NAME", "DIVISION_NAME"],
}
ADMIN_CLI_MAP = {
    "discom": "DISCOM",
    "zone": "ZONE_NAME",
    "circle": "CIRCLE_NAME",
    "division": "DIVISION_NAME",
}
COLUMN_PRESETS = {
    "executive": [
        "DISCOM_ACCT_ID", "ACCT_ID", "NAME", "DISCOM", "ZONE_NAME", "CIRCLE_NAME", "DIVISION_NAME",
        "SUPPLY_TYPE", "TARIFF_CATEGORY", "LOAD", "LOAD_UNIT", "LOAD_KW", "LOAD_RANGE",
        "OPR_FLG", "BILLED_FLAG", "PAID_FLAG", "LAST_BILL_DATE",
        "CONSUMPTION_CURR_MNTH", "CURRENT_ASSESSMENT", "CA_EX_SUBS",
        "TOTAL_PAY_AMT", "TOTAL_OUTSTANDING", "MTR_CONFIG_TY_CD", "OA_CONFIG", "SMART_METER_FLAG",
    ],
    "billing": [
        "DISCOM_ACCT_ID", "ACCT_ID", "NAME", "DISCOM", "DIVISION_NAME", "SUPPLY_TYPE", "TARIFF_CATEGORY",
        "LAST_BILL_DATE", "BILLED_FLAG", "CONSUMPTION_CURR_MNTH", "BILLED_AMOUNT",
        "CURRENT_ASSESSMENT", "CA_EX_SUBS", "ENERGY_AMT", "NON_ENERGY_AMT",
        "PAY_AMT", "TOTAL_PAY_AMT", "PAID_FLAG", "PAY_DATE", "TOTAL_OUTSTANDING", "ARREAR",
    ],
    "technical": [
        "DISCOM_ACCT_ID", "ACCT_ID", "NAME", "DISCOM", "DIVISION_NAME", "LOAD", "LOAD_UNIT", "LOAD_KW", "LOAD_RANGE",
        "SERIAL_NBR", "MTR_MAKE", "MTR_TYPE_CD", "MTR_CONFIG_TY_CD", "OA_CONFIG",
        "CMPRESYS_CODE", "SMART_METER_FLAG", "OPENING_READING_KWH", "CLOSING_READING_KWH",
        "CONSUMPTION_CURR_MNTH", "POWER_FACTOR", "METER_READ_REMARK",
    ],
}

_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F]")


# ----------------- FORMATTING & SCHEMA UTILITIES -----------------
def format_in(val: Any, decimals: int = 0, prefix: str = "") -> str:
    """Indian comma-grouping number formatter (Rule #8)."""
    if val is None or isinstance(val, bool):
        return "-"
    try:
        if pd.isna(val) or val == "":
            return "-"
    except (ValueError, TypeError):
        pass
    try:
        num = float(val)
    except (ValueError, TypeError):
        return str(val)
    if math.isnan(num) or math.isinf(num):
        return "-"
    is_neg = num < 0
    num = abs(num)
    if decimals > 0:
        integer_part, decimal_part = f"{num:.{decimals}f}".split(".")
        dec_suffix = "." + decimal_part
    else:
        integer_part = str(int(round(num)))
        dec_suffix = ""
    if len(integer_part) <= 3:
        res = integer_part
    else:
        last3 = integer_part[-3:]
        rem = integer_part[:-3]
        groups = []
        while len(rem) > 2:
            groups.insert(0, rem[-2:])
            rem = rem[:-2]
        if rem:
            groups.insert(0, rem)
        res = ",".join(groups) + "," + last3
    return f"{'-' if is_neg else ''}{prefix}{res}{dec_suffix}"


def parse_folder_period(folder_path: str) -> Dict[str, str]:
    folder_name = os.path.basename(os.path.normpath(folder_path)).strip() if folder_path else ""
    raw = "".join(re.findall(r"\d+", folder_name))
    m_str, y_str = (raw[:2], raw[-4:]) if len(raw) >= 6 else ("10", "2026")
    m_int = int(m_str) if m_str.isdigit() and 1 <= int(m_str) <= 12 else 10
    m_pad = f"{m_int:02d}"
    return {"month": m_pad, "year": y_str, "month_name": MONTH_NAMES.get(m_pad, "Unknown"), "display": f"{MONTH_NAMES.get(m_pad, 'Unknown')} {y_str}"}


def load_division_mapping(mapping_path: str) -> Dict[str, Dict[str, str]]:
    div_map: Dict[str, Dict[str, str]] = {}
    if not mapping_path or not os.path.exists(mapping_path):
        return div_map
    try:
        df1 = pd.read_excel(mapping_path, sheet_name="Major Divisions")
        for _, row in df1.iterrows():
            code = str(row.get("Div_Code", "")).strip().upper()
            if code and code != "NAN":
                div_map[code] = {
                    "DIVISION_NAME": str(row.get("Division Name", "")).strip(),
                    "CIRCLE_NAME": str(row.get("Circle Name", "")).strip(),
                    "ZONE_NAME": str(row.get("Zone Name", "")).strip(),
                    "DISCOM": str(row.get("DISCOM", "")).strip().upper(),
                    "DISTRICT": str(row.get("District", "")).strip(),
                }
    except Exception as e:
        print(f"[WARN] Could not load 'Major Divisions' sheet from mapping file: {e}")
    try:
        xl = pd.ExcelFile(mapping_path)
        for s in xl.sheet_names:
            if s == "Major Divisions":
                continue
            try:
                df = xl.parse(s)
                for _, row in df.iterrows():
                    code = str(row.get("Div_Code", row.get("DIV_CODE", ""))).strip().upper()
                    if code and code != "NAN" and code not in div_map:
                        div_map[code] = {
                            "DIVISION_NAME": str(row.get("Division Name", row.get("DIVISION_NAME", ""))).strip(),
                            "CIRCLE_NAME": str(row.get("Circle Name", row.get("CIRCLE_NAME", ""))).strip(),
                            "ZONE_NAME": str(row.get("Zone Name", row.get("ZONE_NAME", ""))).strip(),
                            "DISCOM": str(row.get("DISCOM", "")).strip().upper(),
                            "DISTRICT": str(row.get("District", row.get("DISTRICT", ""))).strip(),
                        }
            except Exception:
                pass
    except Exception:
        pass
    return div_map


def derive_billed_flag(val: Any, master_month: str, master_year: str) -> str:
    if val is None or pd.isna(val):
        return "Unbilled"
    s = str(val).strip().upper()
    if not s or s in ("-", "NAN", "NULL", "NONE"):
        return "Unbilled"
    m_num = f"{int(master_month):02d}"
    m_short = NUM_TO_MONTH_SHORT.get(m_num, "")
    y_full = str(master_year).strip()
    y_short = y_full[-2:]
    m1 = re.search(r"(\d{1,2})[-/ ]([A-Z]{3})[-/ ](\d{2,4})", s)
    if m1:
        yr_ok = (m1.group(3) == y_short) if len(m1.group(3)) == 2 else (m1.group(3) == y_full)
        return "Billed" if (m1.group(2) == m_short and yr_ok) else "Unbilled"
    m2 = re.search(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", s)
    if m2:
        return "Billed" if (m2.group(1) == y_full and f"{int(m2.group(2)):02d}" == m_num) else "Unbilled"
    m3 = re.search(r"(\d{1,2})[-/](\d{1,2})[-/](\d{4})", s)
    if m3:
        return "Billed" if (m3.group(3) == y_full and f"{int(m3.group(2)):02d}" == m_num) else "Unbilled"
    return "Unbilled"


def derive_paid_flag(val: Any) -> str:
    try:
        return "Paid" if (val is not None and not pd.isna(val) and float(val) > 0) else "Unpaid"
    except (ValueError, TypeError):
        return "Unpaid"


def derive_tariff_category(val: Any) -> str:
    if val is None or pd.isna(val):
        return "Unknown"
    st = str(val).strip().upper()
    if not st:
        return "Unknown"
    if st.startswith("10") and len(st) == 3:
        return "LMV-10"
    if st.startswith("11") and len(st) == 3:
        return "LMV-11"
    if st.startswith("1") and len(st) == 2 and st.isdigit():
        return "LMV-1"
    for d in ("2", "3", "4", "5", "6", "7", "8", "9"):
        if st.startswith(d):
            return f"LMV-{d}"
    for h in ("1", "2", "3", "4"):
        if st.startswith(f"H{h}"):
            return f"HV-{h}"
    return "Unknown"


def convert_load_kw_and_range(load_val: Any, unit_val: Any) -> Tuple[Optional[int], str]:
    if load_val is None or pd.isna(load_val) or unit_val is None or pd.isna(unit_val):
        return None, "Unknown/Invalid"
    try:
        raw = float(load_val)
    except (ValueError, TypeError):
        return None, "Unknown/Invalid"
    if raw <= 0:
        return None, "Unknown/Invalid"
    unit = str(unit_val).strip().upper()
    ceil_orig = math.ceil(raw)
    if unit == "KW":
        conv = float(ceil_orig)
    elif unit == "KVA":
        conv = ceil_orig * 0.9
    elif unit == "BHP":
        conv = ceil_orig * 0.746
    else:
        return None, "Unknown/Invalid"
    kw = math.ceil(conv)
    if 1 <= kw <= 4:
        rng = "1-4 KW"
    elif 5 <= kw <= 9:
        rng = "5-9 KW"
    elif 10 <= kw <= 24:
        rng = "10-24 KW"
    elif 25 <= kw <= 50:
        rng = "25-50 KW"
    elif kw > 50:
        rng = "Above 50 KW"
    else:
        rng = "Unknown/Invalid"
    return kw, rng


# ----------------- HOST-AWARE DUCKDB RESOURCE SIZING & HELPERS (RULE #14.12) -----------------
def _format_bytes_duckdb(n: int) -> str:
    b = max(1, int(n))
    return f"{max(1, round(b / (1024 ** 3), 2)):g}GiB" if b >= 1024 ** 3 else f"{max(1, int(b // (1024 ** 2)))}MiB"


def format_bytes_human(num_bytes: float) -> str:
    val = max(0.0, float(num_bytes or 0.0))
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if val < 1024.0 or unit == "TB":
            return f"{val:.2f} {unit}" if unit != "B" else f"{int(val)} B"
        val /= 1024.0
    return f"{val:.2f} TB"


def _parse_size_bytes(size_str: Optional[str]) -> Optional[int]:
    if not size_str:
        return None
    m = re.match(r"^\s*(\d+(?:\.\d+)?)\s*(B|KB|KIB|K|MB|MIB|M|GB|GIB|G|TB|TIB|T)?\s*$", str(size_str), re.IGNORECASE)
    if not m:
        return None
    mult = {"B": 1, "K": 1000, "KB": 1000, "KIB": 1024, "M": 1000 ** 2, "MB": 1000 ** 2, "MIB": 1024 ** 2,
            "G": 1000 ** 3, "GB": 1000 ** 3, "GIB": 1024 ** 3, "T": 1000 ** 4, "TB": 1000 ** 4, "TIB": 1024 ** 4}.get((m.group(2) or "B").upper(), 1)
    return int(float(m.group(1)) * mult)


def detect_host_resources(temp_dir: Optional[str] = None) -> Dict[str, Any]:
    cpu_cores = max(1, os.cpu_count() or 2)
    total_ram, avail_ram = None, None
    try:
        import psutil  # type: ignore
        vm = psutil.virtual_memory()
        total_ram, avail_ram = int(vm.total), int(vm.available)
    except Exception:
        pass
    if total_ram is None or avail_ram is None:
        if sys.platform.startswith("win"):
            try:
                class _MEM(ctypes.Structure):
                    _fields_ = [("dwLength", ctypes.c_ulong), ("dwMemoryLoad", ctypes.c_ulong),
                                ("ullTotalPhys", ctypes.c_ulonglong), ("ullAvailPhys", ctypes.c_ulonglong),
                                ("ullTotalPageFile", ctypes.c_ulonglong), ("ullAvailPageFile", ctypes.c_ulonglong),
                                ("ullTotalVirtual", ctypes.c_ulonglong), ("ullAvailVirtual", ctypes.c_ulonglong),
                                ("ullAvailExtendedVirtual", ctypes.c_ulonglong)]
                st_m = _MEM()
                st_m.dwLength = ctypes.sizeof(_MEM)
                if ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(st_m)):
                    total_ram, avail_ram = int(st_m.ullTotalPhys), int(st_m.ullAvailPhys)
            except Exception:
                pass
        elif os.path.exists("/proc/meminfo"):
            try:
                info: Dict[str, int] = {}
                with open("/proc/meminfo", "r", encoding="utf-8") as fh:
                    for line in fh:
                        p = line.split(":")
                        if len(p) == 2 and p[1].strip().split() and p[1].strip().split()[0].isdigit():
                            info[p[0].strip()] = int(p[1].strip().split()[0]) * 1024
                if "MemTotal" in info:
                    total_ram = info["MemTotal"]
                    avail_ram = info.get("MemAvailable", info.get("MemFree", total_ram // 2))
            except Exception:
                pass
        elif hasattr(os, "sysconf"):
            try:
                ps = os.sysconf("SC_PAGE_SIZE")
                pp = os.sysconf("SC_PHYS_PAGES")
                ap = os.sysconf("SC_AVPHYS_PAGES") if "SC_AVPHYS_PAGES" in os.sysconf_names else pp // 2
                total_ram, avail_ram = int(ps * pp), int(ps * ap)
            except Exception:
                pass
    total_ram = total_ram if (total_ram and total_ram > 0) else 2 * (1024 ** 3)
    avail_ram = avail_ram if (avail_ram and avail_ram > 0) else max(512 * (1024 ** 2), total_ram // 2)
    probe = temp_dir or DEFAULT_TEMP_SPILL_DIR
    while probe and not os.path.exists(probe):
        parent = os.path.dirname(probe)
        if parent == probe:
            break
        probe = parent
    try:
        free_disk = int(shutil.disk_usage(probe or SCRIPT_DIR).free)
    except Exception:
        free_disk = 4 * (1024 ** 3)
    return {"cpu_cores": cpu_cores, "total_ram_bytes": total_ram, "avail_ram_bytes": avail_ram, "free_disk_bytes": free_disk}


def compute_duckdb_limits() -> Dict[str, Any]:
    td = _RUNTIME_DUCKDB_OVERRIDES.get("temp_dir") or os.environ.get("DUCKDB_TEMP_DIR") or DEFAULT_TEMP_SPILL_DIR
    os.makedirs(td, exist_ok=True)
    host = detect_host_resources(td)
    default_mem = max(DUCKDB_MIN_MEMORY_BYTES, min(int(host["avail_ram_bytes"] * 0.65), int(host["total_ram_bytes"] * 0.50)))
    mem_ov = _RUNTIME_DUCKDB_OVERRIDES.get("memory_limit") or os.environ.get("DUCKDB_MEMORY_LIMIT")
    mem_bytes = (_parse_size_bytes(mem_ov) or default_mem) if mem_ov else default_mem
    mem_str = mem_ov.strip() if mem_ov else _format_bytes_duckdb(mem_bytes)
    thr_ov = _RUNTIME_DUCKDB_OVERRIDES.get("threads")
    thr_raw = thr_ov if thr_ov is not None else (os.environ.get("DUCKDB_THREADS") or os.environ.get("OA_DUCKDB_THREADS"))
    threads = max(1, int(thr_raw)) if (thr_raw is not None and str(thr_raw).strip() != "") else max(1, min(max(1, host["cpu_cores"] // 2), max(1, mem_bytes // DUCKDB_MEM_PER_THREAD_BYTES)))
    default_tmp = max(DUCKDB_MIN_TEMP_BYTES, int(host["free_disk_bytes"] * 0.50))
    tmp_ov = _RUNTIME_DUCKDB_OVERRIDES.get("max_temp_size") or os.environ.get("DUCKDB_MAX_TEMP_SIZE")
    tmp_bytes = (_parse_size_bytes(tmp_ov) or default_tmp) if tmp_ov else default_tmp
    tmp_str = tmp_ov.strip() if tmp_ov else _format_bytes_duckdb(tmp_bytes)
    return {"threads": threads, "memory_limit": mem_str, "memory_limit_bytes": mem_bytes, "temp_directory": td, "max_temp_directory_size": tmp_str, "host": host}


def create_con() -> duckdb.DuckDBPyConnection:
    limits = compute_duckdb_limits()
    con = duckdb.connect(database=":memory:")
    con.execute("SET preserve_insertion_order = false;")
    con.execute("SET enable_external_file_cache = false;")
    con.execute(f"SET threads TO {int(limits['threads'])};")
    con.execute(f"SET memory_limit = {_sql_lit(limits['memory_limit'])};")
    con.execute(f"SET temp_directory = {_sql_lit(limits['temp_directory'].replace(os.sep, '/'))};")
    con.execute(f"SET max_temp_directory_size = {_sql_lit(limits['max_temp_directory_size'])};")
    return con


def _is_schema_mismatch(err: Exception) -> bool:
    msg = str(err).lower()
    return any(t in msg for t in ("column", "mismatch", "schema", "binder error", "different number of"))


def plan_file_batches(file_rows: List[Dict[str, Any]], mem_limit_bytes: Optional[int] = None) -> List[List[str]]:
    if not file_rows:
        return []
    mem_b = mem_limit_bytes or compute_duckdb_limits()["memory_limit_bytes"]
    budget = max(16 * (1024 ** 2), int((mem_b * 0.35) / max(1.0, DUCKDB_EXPANSION_FACTOR)))
    batches, cur, cur_b = [], [], 0
    for r in file_rows:
        fp = str(r["filepath"])
        sz = os.path.getsize(fp) if os.path.exists(fp) else 0
        if cur and (cur_b + sz > budget):
            batches.append(cur)
            cur, cur_b = [], 0
        cur.append(fp)
        cur_b += sz
    if cur:
        batches.append(cur)
    return batches


def _sql_lit(val: str) -> str:
    return "'" + str(val).replace("'", "''") + "'"


def _sql_ident(ident: str) -> str:
    return '"' + str(ident).replace('"', '""') + '"'


def _escape_params_single_pass(sql: str, params: List[Any]) -> str:
    if not params:
        return sql
    it = iter(params)

    def _fmt(v: Any) -> str:
        if v is None:
            return "NULL"
        if isinstance(v, bool):
            return "TRUE" if v else "FALSE"
        if isinstance(v, (int, np.integer)):
            return str(int(v))
        if isinstance(v, (float, np.floating)):
            return str(float(v)) if math.isfinite(float(v)) else "NULL"
        return _sql_lit(str(v))

    return re.sub(r"\?", lambda _: _fmt(next(it)), sql)


def sanitize_excel_value(val: Any) -> Any:
    return _ILLEGAL_XML_RE.sub("", val) if isinstance(val, str) else val


def sanitize_sheet_name(name: str, default: str = "Sheet1") -> str:
    cleaned = re.sub(r"[:\\/?*\[\]]", "_", str(name or "").strip())[:31].strip()
    return cleaned or default


def build_billed_flag_sql(col_name: str, master_month: str, master_year: str) -> str:
    m_num = f"{int(master_month):02d}"
    m_short = NUM_TO_MONTH_SHORT.get(m_num, "OCT")
    y_full = str(master_year).strip()
    y_short = y_full[-2:]
    col = f"UPPER(TRIM(COALESCE({_sql_ident(col_name)}, '')))"
    return (
        f"(regexp_matches({col}, '[0-9]{{1,2}}[-/ ]{m_short}[-/ ]({y_full}|{y_short})([^0-9]|$)')"
        f" OR regexp_matches({col}, '^{y_full}[-/]0?{int(m_num)}[-/][0-9]{{1,2}}([^0-9]|$)')"
        f" OR regexp_matches({col}, '^[0-9]{{1,2}}[-/]0?{int(m_num)}[-/]{y_full}([^0-9]|$)'))"
    )


def discover_master_files(base_dir: str) -> pd.DataFrame:
    if not base_dir or not os.path.exists(base_dir):
        return pd.DataFrame()
    files = sorted(set(glob.glob(os.path.join(base_dir, "*", "*.csv.gz")) + glob.glob(os.path.join(base_dir, "*.csv.gz"))))
    discom_lookup = {d.upper(): d for d in DISCOMS}
    rows = []
    for f in files:
        try:
            if os.path.getsize(f) < MIN_ARCHIVE_BYTES:
                continue
        except OSError:
            continue
        fname = os.path.basename(f)
        parent = os.path.basename(os.path.dirname(f)).upper()
        m = re.search(r"(DIV\d+)", fname, re.IGNORECASE)
        div_code = m.group(1).upper() if m else ""
        discom = discom_lookup.get(parent, "")
        if not discom:
            if div_code.startswith("DIV1"):
                discom = "PVVNL"
            elif div_code.startswith("DIV2"):
                discom = "DVVNL"
            elif div_code.startswith("DIV3"):
                discom = "MVVNL"
            elif div_code.startswith("DIV4"):
                discom = "PuVVNL"
            elif div_code.startswith("DIV5"):
                discom = "KESCO"
            else:
                discom = "OTHER"
        rows.append({"filepath": f.replace("\\", "/"), "discom": discom, "div_code": div_code})
    return pd.DataFrame(rows)


def enrich_dataframe(df: pd.DataFrame, master_month: str, master_year: str, div_map: Dict[str, Dict[str, str]]) -> pd.DataFrame:
    if df.empty:
        return df
    df = df.copy()
    df.columns = [c.strip().upper() for c in df.columns]
    div_codes = df["DIV_CODE"].astype(str).str.strip().str.upper() if "DIV_CODE" in df.columns else pd.Series([""] * len(df), index=df.index)
    m_div, m_cir, m_zone, m_disc, m_dist = [], [], [], [], []
    for dc in div_codes:
        meta = div_map.get(dc, {})
        m_div.append(meta.get("DIVISION_NAME", dc or "Unmapped"))
        m_cir.append(meta.get("CIRCLE_NAME", "Unmapped"))
        m_zone.append(meta.get("ZONE_NAME", "Unmapped"))
        disc = meta.get("DISCOM", "")
        if not disc or disc == "NAN":
            disc = (
                "PVVNL" if dc.startswith("DIV1") else
                "DVVNL" if dc.startswith("DIV2") else
                "MVVNL" if dc.startswith("DIV3") else
                "PuVVNL" if dc.startswith("DIV4") else
                "KESCO" if dc.startswith("DIV5") else "OTHER"
            )
        m_disc.append(disc)
        m_dist.append(meta.get("DISTRICT", ""))
    df["DIVISION_NAME"], df["CIRCLE_NAME"], df["ZONE_NAME"], df["DISCOM"], df["DISTRICT"] = m_div, m_cir, m_zone, m_disc, m_dist
    df["DISCOM_ACCT_ID"] = (
        [
            f"{str(d).strip().upper()}_{str(a).strip()}"
            if a is not None and not pd.isna(a) and str(a).strip() and str(a).strip().upper() not in ("-", "NAN", "NULL", "NONE")
            else ""
            for d, a in zip(df["DISCOM"], df["ACCT_ID"])
        ]
        if "ACCT_ID" in df.columns else ""
    )
    df["BILLED_FLAG"] = [derive_billed_flag(v, master_month, master_year) for v in df["LAST_BILL_DATE"]] if "LAST_BILL_DATE" in df.columns else "Unbilled"
    df["PAID_FLAG"] = [derive_paid_flag(v) for v in df["TOTAL_PAY_AMT"]] if "TOTAL_PAY_AMT" in df.columns else "Unpaid"
    df["TARIFF_CATEGORY"] = [derive_tariff_category(v) for v in df["SUPPLY_TYPE"]] if "SUPPLY_TYPE" in df.columns else "Unknown"
    df["OA_CONFIG"] = [
        "YES" if (v is not None and not pd.isna(v) and OA_SUBSTRING.upper() in str(v).strip().upper()) else "NO"
        for v in df["MTR_CONFIG_TY_CD"]
    ] if "MTR_CONFIG_TY_CD" in df.columns else "NO"
    smart_col = next((c for c in ("CMPRESYS_CODE", "CMPRESYS_CD", "PRESYS_CD") if c in df.columns), None)
    df["SMART_METER_FLAG"] = [
        "YES" if (v is not None and not pd.isna(v) and SMART_METER_SUBSTRING.upper() in str(v).strip().upper()) else "NO"
        for v in df[smart_col]
    ] if smart_col else "NO"
    if "LOAD" in df.columns and "LOAD_UNIT" in df.columns:
        pairs = [convert_load_kw_and_range(lv, uv) for lv, uv in zip(df["LOAD"], df["LOAD_UNIT"])]
        df["LOAD_KW"] = [p[0] for p in pairs]
        df["LOAD_RANGE"] = [p[1] for p in pairs]
    else:
        df["LOAD_KW"], df["LOAD_RANGE"] = None, "Unknown/Invalid"
    for nf in NUMERIC_METRIC_COLUMNS:
        if nf in df.columns:
            df[nf] = pd.to_numeric(df[nf], errors="coerce").fillna(0.0)
    return df


def save_parquet_duckdb(df: pd.DataFrame, path: str) -> None:
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    con = create_con()
    try:
        con.register("_pq_src", df)
        con.execute(
            f"COPY (SELECT * FROM _pq_src) TO {_sql_lit(path.replace(os.sep, '/'))} "
            f"(FORMAT PARQUET, COMPRESSION {PARQUET_COMPRESSION.upper()})"
        )
    finally:
        con.close()


def load_or_build_parquet(
    mode: str,
    data_dir: str,
    mapping_path: str,
    cache_dir: str,
    month: str,
    year: str,
    force_refresh: bool = False,
    explicit_parquet: Optional[str] = None,
) -> str:
    if explicit_parquet:
        if not os.path.exists(explicit_parquet):
            raise FileNotFoundError(f"Parquet file not found: {explicit_parquet}")
        return explicit_parquet

    os.makedirs(cache_dir, exist_ok=True)
    folder_name = os.path.basename(os.path.normpath(data_dir)).strip()
    pq_name = f"{folder_name}_oa_dataset.parquet" if mode == "oa" else f"{folder_name}_full_master_summary.parquet"
    cache_path = os.path.join(cache_dir, pq_name)

    if os.path.exists(cache_path) and not force_refresh:
        print(f"[CACHE] Using existing DuckDB Parquet cache: {cache_path}")
        return cache_path

    if not os.path.exists(data_dir):
        raise FileNotFoundError(f"Master data directory not found: {data_dir}")

    cat = discover_master_files(data_dir)
    if cat.empty:
        raise RuntimeError(f"No valid .csv.gz master archives found in {data_dir}")

    div_map = load_division_mapping(mapping_path) if mapping_path else {}
    frames: List[pd.DataFrame] = []
    oa_pat = f"%{OA_SUBSTRING.upper()}%"
    sm_pat = f"%{SMART_METER_SUBSTRING.upper()}%"
    billed_sql = build_billed_flag_sql("LAST_BILL_DATE", month, year)

    for discom, grp in cat.groupby("discom"):
        file_rows = grp.to_dict("records")
        batches = plan_file_batches(file_rows)
        print(f"[INGEST] Processing {discom} ({len(file_rows)} archives across {len(batches)} RAM-scaled batch(es))...")
        con = create_con()
        try:
            if mode == "oa":
                q_oa = (
                    "SELECT * FROM read_csv_auto(?, all_varchar=true) "
                    "WHERE UPPER(COALESCE(MTR_CONFIG_TY_CD, '')) LIKE ?"
                )
                for batch in batches:
                    try:
                        df_d = con.execute(q_oa, [batch, oa_pat]).df()
                    except Exception as e:
                        if _is_schema_mismatch(e):
                            df_d = con.execute(
                                "SELECT * FROM read_csv_auto(?, all_varchar=true, union_by_name=true) "
                                "WHERE UPPER(COALESCE(MTR_CONFIG_TY_CD, '')) LIKE ?",
                                [batch, oa_pat],
                            ).df()
                        else:
                            raise
                    if not df_d.empty:
                        frames.append(df_d)
            else:
                partials: List[pd.DataFrame] = []
                for batch in batches:
                    cols = [str(r[0]).upper() for r in con.execute("DESCRIBE SELECT * FROM read_csv_auto(?, all_varchar=true) LIMIT 0", [batch[0]]).fetchall()]
                    sm_col = next((c for c in ("CMPRESYS_CODE", "CMPRESYS_CD", "PRESYS_CD") if c in cols), None)
                    sm_expr = f"CASE WHEN UPPER(COALESCE({_sql_ident(sm_col)}, '')) LIKE ? THEN 1 ELSE 0 END" if sm_col else "0"
                    params = [oa_pat] + ([sm_pat] if sm_col else []) + [batch]

                    def _sql(use_union: bool = False) -> str:
                        u_cl = ", union_by_name=true" if use_union else ""
                        return f"""
                            SELECT
                                DIV_CODE,
                                COUNT(*) AS total_consumers,
                                CAST(SUM(CASE WHEN {billed_sql} THEN 1 ELSE 0 END) AS BIGINT) AS billed_consumers,
                                SUM(COALESCE(TRY_CAST(CONSUMPTION_CURR_MNTH AS DOUBLE), 0.0)) AS sold_units_kwh,
                                SUM(COALESCE(TRY_CAST(CURRENT_ASSESSMENT AS DOUBLE), 0.0)) AS current_assessment,
                                SUM(COALESCE(TRY_CAST(CA_EX_SUBS AS DOUBLE), 0.0)) AS ca_ex_subs,
                                CAST(SUM(CASE WHEN COALESCE(TRY_CAST(TOTAL_PAY_AMT AS DOUBLE), 0.0) > 0 THEN 1 ELSE 0 END) AS BIGINT) AS payment_count,
                                SUM(COALESCE(TRY_CAST(TOTAL_PAY_AMT AS DOUBLE), 0.0)) AS payment_amount,
                                SUM(COALESCE(TRY_CAST(TOTAL_OUTSTANDING AS DOUBLE), 0.0)) AS total_outstanding,
                                CAST(SUM(CASE WHEN UPPER(COALESCE(MTR_CONFIG_TY_CD, '')) LIKE ? THEN 1 ELSE 0 END) AS BIGINT) AS oa_consumers,
                                CAST(SUM({sm_expr}) AS BIGINT) AS smart_meter_consumers
                            FROM read_csv_auto(?, all_varchar=true{u_cl})
                            GROUP BY DIV_CODE
                        """

                    try:
                        p_df = con.execute(_sql(False), params).df()
                    except Exception as e:
                        if _is_schema_mismatch(e):
                            p_df = con.execute(_sql(True), params).df()
                        else:
                            raise
                    if not p_df.empty:
                        partials.append(p_df)
                if partials:
                    if len(partials) == 1:
                        df_d = partials[0].copy()
                    else:
                        con.register("_bp", pd.concat(partials, ignore_index=True))
                        df_d = con.execute("""
                            SELECT DIV_CODE,
                                   CAST(SUM(total_consumers) AS BIGINT) AS total_consumers,
                                   CAST(SUM(billed_consumers) AS BIGINT) AS billed_consumers,
                                   SUM(sold_units_kwh) AS sold_units_kwh, SUM(current_assessment) AS current_assessment,
                                   SUM(ca_ex_subs) AS ca_ex_subs,
                                   CAST(SUM(payment_count) AS BIGINT) AS payment_count,
                                   SUM(payment_amount) AS payment_amount, SUM(total_outstanding) AS total_outstanding,
                                   CAST(SUM(oa_consumers) AS BIGINT) AS oa_consumers,
                                   CAST(SUM(smart_meter_consumers) AS BIGINT) AS smart_meter_consumers
                            FROM _bp GROUP BY DIV_CODE ORDER BY DIV_CODE
                        """).df()
                    df_d["DISCOM"] = discom
                    frames.append(df_d)
        finally:
            con.close()

    if not frames:
        raise RuntimeError("No qualifying records extracted from source archives.")

    combined = pd.concat(frames, ignore_index=True)
    if mode == "oa":
        combined = enrich_dataframe(combined, month, year, div_map)
    else:
        combined["unbilled_consumers"] = (combined["total_consumers"] - combined["billed_consumers"]).clip(lower=0)
        combined["ZONE_NAME"] = [div_map.get(str(d).strip().upper(), {}).get("ZONE_NAME", "Unmapped") for d in combined["DIV_CODE"]]
        combined["CIRCLE_NAME"] = [div_map.get(str(d).strip().upper(), {}).get("CIRCLE_NAME", "Unmapped") for d in combined["DIV_CODE"]]
        combined["DIVISION_NAME"] = [div_map.get(str(d).strip().upper(), {}).get("DIVISION_NAME", str(d)) for d in combined["DIV_CODE"]]
        combined["MASTER_PERIOD"] = f"{int(month):02d}{year}"

    save_parquet_duckdb(combined, cache_path)
    print(f"[CACHE] Saved ZSTD Parquet cache: {cache_path}")
    return cache_path


# ----------------- ANALYTICAL & SUMMARY FUNCTIONS -----------------
def build_where_clause(filter_map: Dict[str, List[str]], avail_cols: List[str]) -> Tuple[str, List[Any]]:
    col_set = set(avail_cols)
    clauses: List[str] = []
    params: List[Any] = []
    for col, vals in filter_map.items():
        if not vals:
            continue
        if col not in col_set:
            print(f"[WARN] Filter column '{col}' not present in active dataset; skipped.")
            continue
        placeholders = ", ".join(["?"] * len(vals))
        clauses.append(f"UPPER(TRIM(CAST(COALESCE({_sql_ident(col)}, '') AS VARCHAR))) IN ({placeholders})")
        params.extend([v.strip().upper() for v in vals])
    return ("WHERE " + " AND ".join(clauses)) if clauses else "", params


def compute_kpi(df: pd.DataFrame) -> Dict[str, Any]:
    if df.empty:
        return {k: 0 if "count" in k or "consumers" in k else 0.0 for k in (
            "total_consumers", "billed_consumers", "unbilled_consumers", "billing_ratio",
            "sold_units_kwh", "sold_units_mu", "current_assessment", "ca_ex_subs",
            "payment_count", "payment_amount", "total_outstanding",
        )}
    con = create_con()
    try:
        con.register("_k", df)
        cols = set(df.columns)
        if "total_consumers" in cols:
            r = con.execute("""
                SELECT COALESCE(SUM(total_consumers),0), COALESCE(SUM(billed_consumers),0),
                       COALESCE(SUM(sold_units_kwh),0), COALESCE(SUM(current_assessment),0),
                       COALESCE(SUM(ca_ex_subs),0), COALESCE(SUM(payment_count),0),
                       COALESCE(SUM(payment_amount),0), COALESCE(SUM(total_outstanding),0)
                FROM _k
            """).fetchone()
            tot, bil = int(r[0] or 0), int(r[1] or 0)
            return {
                "total_consumers": tot, "billed_consumers": bil, "unbilled_consumers": max(0, tot - bil),
                "billing_ratio": round((bil / tot * 100.0) if tot else 0.0, 2),
                "sold_units_kwh": round(float(r[2] or 0), 2), "sold_units_mu": round(float(r[2] or 0) / 1e6, 4),
                "current_assessment": round(float(r[3] or 0), 2), "ca_ex_subs": round(float(r[4] or 0), 2),
                "payment_count": int(r[5] or 0), "payment_amount": round(float(r[6] or 0), 2),
                "total_outstanding": round(float(r[7] or 0), 2),
            }
        key_expr = "CONCAT_WS('|', UPPER(TRIM(CAST(DISCOM AS VARCHAR))), TRIM(CAST(ACCT_ID AS VARCHAR)))"
        valid_pred = "ACCT_ID IS NOT NULL AND TRIM(CAST(ACCT_ID AS VARCHAR)) <> '' AND UPPER(TRIM(CAST(ACCT_ID AS VARCHAR))) <> 'NAN'"
        r = con.execute(f"""
            SELECT
                COUNT(DISTINCT CASE WHEN {valid_pred} THEN {key_expr} END),
                COUNT(DISTINCT CASE WHEN ({valid_pred}) AND UPPER(TRIM(COALESCE(BILLED_FLAG,'')))='BILLED' THEN {key_expr} END),
                COALESCE(SUM(TRY_CAST(CONSUMPTION_CURR_MNTH AS DOUBLE)),0),
                COALESCE(SUM(TRY_CAST(CURRENT_ASSESSMENT AS DOUBLE)),0),
                COALESCE(SUM(TRY_CAST(CA_EX_SUBS AS DOUBLE)),0),
                COUNT(DISTINCT CASE WHEN ({valid_pred}) AND UPPER(TRIM(COALESCE(PAID_FLAG,'')))='PAID' THEN {key_expr} END),
                COALESCE(SUM(TRY_CAST(TOTAL_PAY_AMT AS DOUBLE)),0),
                COALESCE(SUM(TRY_CAST(TOTAL_OUTSTANDING AS DOUBLE)),0)
            FROM _k
        """).fetchone()
        tot, bil = int(r[0] or 0), int(r[1] or 0)
        return {
            "total_consumers": tot, "billed_consumers": bil, "unbilled_consumers": max(0, tot - bil),
            "billing_ratio": round((bil / tot * 100.0) if tot else 0.0, 2),
            "sold_units_kwh": round(float(r[2] or 0), 2), "sold_units_mu": round(float(r[2] or 0) / 1e6, 4),
            "current_assessment": round(float(r[3] or 0), 2), "ca_ex_subs": round(float(r[4] or 0), 2),
            "payment_count": int(r[5] or 0), "payment_amount": round(float(r[6] or 0), 2),
            "total_outstanding": round(float(r[7] or 0), 2),
        }
    finally:
        con.close()


def _metrics_row(g: pd.DataFrame) -> Dict[str, Any]:
    k = compute_kpi(g)
    return {
        "Total Consumers": k["total_consumers"],
        "Billed Consumers": k["billed_consumers"],
        "Unbilled Consumers": k["unbilled_consumers"],
        "Billing %": round(k["billing_ratio"], 1),
        "Sold Units (MU)": round(k["sold_units_mu"], 2),
        "Assessment (₹ Cr)": round(k["current_assessment"] / 1e7, 2),
        "CA Excl. Subsidy (₹ Cr)": round(k["ca_ex_subs"] / 1e7, 2),
        "Paying Consumers": k["payment_count"],
        "Realization (₹ Cr)": round(k["payment_amount"] / 1e7, 2),
        "Outstanding Dues (₹ Cr)": round(k["total_outstanding"] / 1e7, 2),
    }


def build_admin_summary(df: pd.DataFrame, group_col: str, include_subtotals: bool = True) -> pd.DataFrame:
    if df.empty or group_col not in df.columns:
        return pd.DataFrame()
    valid = df.copy()
    chain = [c for c in HIERARCHY_LEVEL_CHAINS.get(group_col, [group_col]) if c in valid.columns]
    cols = set(valid.columns)
    for c in chain:
        valid[c] = valid[c].fillna("Unmapped").astype(str).str.strip().replace("", "Unmapped")

    is_sum = "total_consumers" in cols
    def _sc(c: str) -> str:
        return f"COALESCE(SUM(TRY_CAST({_sql_ident(c)} AS DOUBLE)), 0)" if c in cols else "0"

    if is_sum:
        agg_sql = (
            f"{_sc('total_consumers')}, {_sc('billed_consumers')}, {_sc('sold_units_kwh')}, "
            f"{_sc('current_assessment')}, {_sc('ca_ex_subs')}, {_sc('payment_count')}, "
            f"{_sc('payment_amount')}, {_sc('total_outstanding')}"
        )
    else:
        key_expr = "CONCAT_WS('|', UPPER(TRIM(CAST(DISCOM AS VARCHAR))), TRIM(CAST(ACCT_ID AS VARCHAR)))"
        b_pred = "UPPER(TRIM(COALESCE(BILLED_FLAG, ''))) = 'BILLED'" if "BILLED_FLAG" in cols else "1 = 0"
        p_pred = "UPPER(TRIM(COALESCE(PAID_FLAG, ''))) = 'PAID'" if "PAID_FLAG" in cols else "1 = 0"
        agg_sql = (
            f"COUNT(DISTINCT {key_expr}), COUNT(DISTINCT CASE WHEN {b_pred} THEN {key_expr} END), "
            f"{_sc('CONSUMPTION_CURR_MNTH')}, {_sc('CURRENT_ASSESSMENT')}, {_sc('CA_EX_SUBS')}, "
            f"COUNT(DISTINCT CASE WHEN {p_pred} THEN {key_expr} END), {_sc('TOTAL_PAY_AMT')}, {_sc('TOTAL_OUTSTANDING')}"
        )

    def _to_metrics(r: Tuple[Any, ...]) -> Dict[str, Any]:
        tot_c, b_c = int(round(r[0] or 0)), int(round(r[1] or 0))
        return {
            "Total Consumers": tot_c,
            "Billed Consumers": b_c,
            "Unbilled Consumers": max(0, tot_c - b_c),
            "Billing %": round((b_c / tot_c * 100.0) if tot_c else 0.0, 1),
            "Sold Units (MU)": round(float(r[2] or 0.0) / 1e6, 2),
            "Assessment (₹ Cr)": round(float(r[3] or 0.0) / 1e7, 2),
            "CA Excl. Subsidy (₹ Cr)": round(float(r[4] or 0.0) / 1e7, 2),
            "Paying Consumers": int(round(r[5] or 0)),
            "Realization (₹ Cr)": round(float(r[6] or 0.0) / 1e7, 2),
            "Outstanding Dues (₹ Cr)": round(float(r[7] or 0.0) / 1e7, 2),
        }

    prefix_metrics: Dict[Tuple[str, ...], Dict[str, Any]] = {}
    children_map: Dict[Tuple[str, ...], List[str]] = {}
    con = create_con()
    try:
        con.register("_adm_src", valid)
        levels = [chain[:d] for d in range(1, len(chain) + 1)] if include_subtotals else [chain]
        for lvl_cols in levels:
            grp_sql = ", ".join(_sql_ident(c) for c in lvl_cols)
            k_len = len(lvl_cols)
            for row in con.execute(f"SELECT {grp_sql}, {agg_sql} FROM _adm_src GROUP BY {grp_sql} ORDER BY {grp_sql}").fetchall():
                kt = tuple(str(x) for x in row[:k_len])
                prefix_metrics[kt] = _to_metrics(row[k_len:])
                children_map.setdefault(kt[:-1], []).append(kt[-1])
        if include_subtotals:
            prefix_metrics[()] = _to_metrics(con.execute(f"SELECT {agg_sql} FROM _adm_src").fetchone())
    finally:
        con.close()

    rows: List[Dict[str, Any]] = []
    if not include_subtotals:
        for kt in sorted(prefix_metrics.keys()):
            r = {c: v for c, v in zip(chain, kt)}
            r.update(prefix_metrics[kt])
            rows.append(r)
        return pd.DataFrame(rows)

    def _emit(prefix: Tuple[str, ...]) -> None:
        depth = len(prefix)
        for child in sorted(set(children_map.get(prefix, []))):
            cur = prefix + (child,)
            if depth == len(chain) - 1:
                r = {c: v for c, v in zip(chain, cur)}
                r.update(prefix_metrics[cur])
                rows.append(r)
            else:
                _emit(cur)
                stars = "★" * (len(chain) - 1 - depth)
                sub = {chain[i]: cur[i] for i in range(depth)}
                sub[chain[depth]] = f"{stars} Subtotal ({child})"
                for cc in chain[depth + 1:]:
                    sub[cc] = "—"
                sub.update(prefix_metrics[cur])
                rows.append(sub)

    _emit(())
    gt = {chain[0]: f"{'★' * len(chain)} GRAND TOTAL"}
    for cc in chain[1:]:
        gt[cc] = "—"
    gt.update(prefix_metrics[()])
    rows.append(gt)
    return pd.DataFrame(rows)


# ----------------- TIERED EXPORT ENGINE (RULE #13.9) -----------------
def _style_sheet(ws, df: pd.DataFrame, highlight_totals: bool = True) -> None:
    ws.views.sheetView[0].showGridLines = True
    hfill = PatternFill(start_color=EXCEL_THEME["header_fill"], end_color=EXCEL_THEME["header_fill"], fill_type="solid")
    hfont = Font(name="Calibri", size=11, bold=True, color=EXCEL_THEME["header_font"])
    dfont = Font(name="Calibri", size=10)
    sfill = PatternFill(start_color=EXCEL_THEME["subtotal_fill"], end_color=EXCEL_THEME["subtotal_fill"], fill_type="solid")
    sfont = Font(name="Calibri", size=10, bold=True, color=EXCEL_THEME["subtotal_font"])
    gfill = PatternFill(start_color=EXCEL_THEME["grand_total_fill"], end_color=EXCEL_THEME["grand_total_fill"], fill_type="solid")
    gfont = Font(name="Calibri", size=10, bold=True, color=EXCEL_THEME["grand_total_font"])
    border = Border(*([Side(style="thin", color=EXCEL_THEME["border_color"])] * 4))
    align_c = Alignment(horizontal="center", vertical="center")
    align_l = Alignment(horizontal="left", vertical="center")
    align_r = Alignment(horizontal="right", vertical="center")

    cols = [sanitize_excel_value(str(c)) for c in df.columns]
    ws.append(cols)
    for ci in range(1, len(cols) + 1):
        c = ws.cell(row=1, column=ci)
        c.fill, c.font, c.alignment, c.border = hfill, hfont, align_c, border

    for ri, row in enumerate(df.itertuples(index=False), start=2):
        clean = [sanitize_excel_value(None if pd.isna(v) else v) for v in row]
        ws.append(clean)
        head = [str(v) for v in clean[:4] if v is not None]
        is_gt = highlight_totals and any("GRAND TOTAL" in s for s in head)
        is_sub = highlight_totals and (not is_gt) and any("Subtotal" in s for s in head)
        for ci, val in enumerate(clean, start=1):
            c = ws.cell(row=ri, column=ci)
            c.border = border
            if is_gt:
                c.fill, c.font = gfill, gfont
            elif is_sub:
                c.fill, c.font = sfill, sfont
            else:
                c.font = dfont
            if isinstance(val, (int, np.integer)) and not isinstance(val, bool):
                c.alignment, c.number_format = align_r, EXCEL_INT_FORMAT
            elif isinstance(val, (float, np.floating)):
                c.alignment, c.number_format = align_r, EXCEL_FLOAT_FORMAT
            else:
                c.alignment = align_l

    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        w = max((len(str(cell.value or "")) for cell in col[:100]), default=10)
        ws.column_dimensions[letter].width = min(max(w + 3, 12), 45)


def export_summary_xlsx(kpi: Dict[str, Any], admin_df: pd.DataFrame, out_path: str, period_display: str, mode: str) -> Dict[str, Any]:
    t0 = time.perf_counter()
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    kpi_rows = [
        {"Metric": "Master Period", "Value": period_display},
        {"Metric": "Data Scope Mode", "Value": "Open Access Register" if mode == "oa" else "Full Statewide Division Summary"},
        {"Metric": "Total Consumers (Distinct DISCOM + ACCT_ID)", "Value": kpi["total_consumers"]},
        {"Metric": "Billed Consumers", "Value": kpi["billed_consumers"]},
        {"Metric": "Unbilled Consumers", "Value": kpi["unbilled_consumers"]},
        {"Metric": "Billing Ratio (%)", "Value": kpi["billing_ratio"]},
        {"Metric": "Sold Units (kWh)", "Value": kpi["sold_units_kwh"]},
        {"Metric": "Sold Units (MU)", "Value": kpi["sold_units_mu"]},
        {"Metric": "Current Assessment (₹)", "Value": kpi["current_assessment"]},
        {"Metric": "CA Excl. Subsidy (₹)", "Value": kpi["ca_ex_subs"]},
        {"Metric": "Paying Consumers", "Value": kpi["payment_count"]},
        {"Metric": "Total Payment Realization (₹)", "Value": kpi["payment_amount"]},
        {"Metric": "Total Outstanding Balance (₹)", "Value": kpi["total_outstanding"]},
    ]
    wb = openpyxl.Workbook()
    ws_kpi = wb.active
    ws_kpi.title = "KPI Summary"
    _style_sheet(ws_kpi, pd.DataFrame(kpi_rows), highlight_totals=False)
    ws_adm = wb.create_sheet(title="Admin Summary")
    _style_sheet(ws_adm, admin_df, highlight_totals=True)
    wb.save(out_path)
    return {"path": out_path, "rows": len(admin_df), "elapsed_s": round(time.perf_counter() - t0, 3)}


def decide_export_format(row_count: int, col_count: int, requested: str) -> Tuple[str, Optional[str]]:
    req = (requested or "auto").strip().lower().lstrip(".")
    cells = row_count * col_count
    if req == "auto":
        if row_count > AUTO_EXCEL_MAX_ROWS or cells > AUTO_EXCEL_MAX_CELLS:
            return "csv", (
                f"[AUTO-FORMAT] Switching detailed list to CSV "
                f"(rows={row_count:,}, cols={col_count:,}, cells={cells:,} > "
                f"AUTO_EXCEL_MAX_ROWS={AUTO_EXCEL_MAX_ROWS:,} or AUTO_EXCEL_MAX_CELLS={AUTO_EXCEL_MAX_CELLS:,}). "
                f"Use --format xlsx to force Excel (up to {EXCEL_MAX_DATA_ROWS:,} rows)."
            )
        return "xlsx", None
    if req == "xlsx" and row_count > EXCEL_MAX_DATA_ROWS:
        return "csv", f"[FORMAT OVERRIDE] Exceeds Excel ceiling ({EXCEL_MAX_DATA_ROWS:,}); falling back to CSV."
    return req, None


def export_detail_list(
    parquet_path: str,
    where_sql: str,
    params: List[Any],
    select_cols: List[str],
    out_base: str,
    requested_format: str,
) -> Dict[str, Any]:
    t0 = time.perf_counter()
    norm_pq = parquet_path.replace("\\", "/")
    col_sql = ", ".join(_sql_ident(c) for c in select_cols) if select_cols else "*"
    sql_body = f"SELECT {col_sql} FROM read_parquet({_sql_lit(norm_pq)}) {where_sql}"

    con = create_con()
    try:
        expected = int(con.execute(f"SELECT COUNT(*) FROM read_parquet({_sql_lit(norm_pq)}) {where_sql}", params).fetchone()[0])
        col_count = len(select_cols)
        fmt, notice = decide_export_format(expected, col_count, requested_format)
        if notice:
            print(notice)
        out_path = f"{out_base}.{fmt}"
        os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
        norm_out = out_path.replace("\\", "/")

        if fmt in ("csv", "csv.gz"):
            comp = ", COMPRESSION GZIP" if fmt == "csv.gz" else ""
            raw_sql = _escape_params_single_pass(sql_body, params)
            try:
                con.execute(f"COPY ({raw_sql}) TO {_sql_lit(norm_out)} (FORMAT CSV, HEADER true{comp})")
                exported = int(con.execute(f"SELECT COUNT(*) FROM read_csv_auto({_sql_lit(norm_out)}, all_varchar=true)").fetchone()[0])
            except Exception as copy_err:
                print(f"[WARN] DuckDB COPY fallback ({copy_err}); using DataFrame CSV export.")
                df_fb = con.execute(sql_body, params).df()
                df_fb.to_csv(out_path, index=False, compression="gzip" if fmt == "csv.gz" else None)
                exported = len(df_fb)
        else:
            if expected <= STYLED_EXCEL_MAX_ROWS:
                df_out = con.execute(sql_body, params).df()
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "Detail List"
                _style_sheet(ws, df_out, highlight_totals=False)
                wb.save(out_path)
                exported = len(df_out)
            else:
                cur = con.execute(sql_body, params)
                wb = openpyxl.Workbook(write_only=True)
                ws = wb.create_sheet(title="Detail List")
                hfill = PatternFill(start_color=EXCEL_THEME["header_fill"], end_color=EXCEL_THEME["header_fill"], fill_type="solid")
                hfont = Font(name="Calibri", size=11, bold=True, color=EXCEL_THEME["header_font"])
                hcells = []
                for d in (cur.description or []):
                    hc = openpyxl.cell.WriteOnlyCell(ws, value=sanitize_excel_value(d[0]))
                    hc.fill, hc.font = hfill, hfont
                    hcells.append(hc)
                ws.append(hcells)
                exported = 0
                while True:
                    batch = cur.fetchmany(EXPORT_STREAM_BATCH_SIZE)
                    if not batch:
                        break
                    for tup in batch:
                        ws.append([sanitize_excel_value(v) for v in tup])
                    exported += len(batch)
                    if exported % 50_000 == 0:
                        print(f"  [STREAM] Wrote {format_in(exported)} / {format_in(expected)} rows...")
                wb.save(out_path)
    finally:
        con.close()

    elapsed = round(time.perf_counter() - t0, 3)
    return {
        "path": out_path,
        "format": fmt,
        "expected_rows": expected,
        "exported_rows": exported,
        "col_count": col_count,
        "parity_ok": (exported == expected),
        "elapsed_s": elapsed,
    }


def _split_arg(val: Optional[str]) -> List[str]:
    if not val:
        return []
    return [x.strip() for x in val.split(",") if x.strip()]


# ----------------- INTERACTIVE MASTER DATA SELECTION -----------------
def prompt_for_master_data_dir(initial_dir: str = BROWSE_INITIAL_DIR, use_gui: bool = True) -> Optional[str]:
    """
    Interactively prompts the user to select the monthly Master Data folder:
    1. Tries native Windows folder picker (tkinter) when use_gui=True.
    2. Falls back cleanly to a CMD input() prompt (strips surrounding quotes from dragged paths).
    Returns normalized directory path, or None if cancelled/EOF.
    """
    if use_gui and sys.stdin and sys.stdin.isatty():
        try:
            import tkinter as tk
            from tkinter import filedialog
            root = tk.Tk()
            root.withdraw()
            root.attributes("-topmost", True)
            start_dir = initial_dir if (initial_dir and os.path.isdir(initial_dir)) else os.path.expanduser("~")
            print("[PROMPT] Opening folder picker dialog to select Master Data folder...")
            selected = filedialog.askdirectory(
                initialdir=start_dir,
                title="Select Master Data Month Folder (e.g. 102026)",
            )
            root.destroy()
            if selected:
                return os.path.normpath(selected)
            print("[INFO] Folder picker cancelled; enter path below or type 'q' to quit.")
        except Exception as e:
            print(f"[INFO] GUI folder picker unavailable ({e}); falling back to CMD prompt.")

    while True:
        try:
            raw = input("Enter Master Data folder path (e.g. D:\\Master Data\\102026) or 'q' to quit: ").strip()
        except (EOFError, KeyboardInterrupt):
            print()
            return None
        cleaned = raw.strip('"').strip("'").strip()
        if not cleaned:
            print("[WARN] Folder path cannot be empty.")
            continue
        if cleaned.lower() in ("q", "quit", "exit"):
            return None
        norm = os.path.normpath(cleaned)
        if os.path.isdir(norm):
            return norm
        print(f"[WARN] Directory not found: {norm}. Please try again.")


def prompt_for_mapping_file(initial_dir: str = MAPPING_BROWSE_INITIAL_DIR, use_gui: bool = True) -> Optional[str]:
    """Interactively prompts the user to select the Division Mapping Excel workbook (Rule #15)."""
    if use_gui and sys.stdin and sys.stdin.isatty():
        try:
            import tkinter as tk
            from tkinter import filedialog
            root = tk.Tk()
            root.withdraw()
            root.attributes("-topmost", True)
            start_dir = initial_dir if (initial_dir and os.path.isdir(initial_dir)) else os.path.expanduser("~")
            print("[PROMPT] Opening file picker dialog to select Division Mapping workbook (.xlsx)...")
            selected = filedialog.askopenfilename(
                initialdir=start_dir,
                title="Select UPPCL Division Code Mapping Workbook",
                filetypes=[("Excel Workbooks", "*.xlsx *.xls *.xlsm"), ("All Files", "*.*")],
            )
            root.destroy()
            if selected:
                return os.path.normpath(selected)
            print("[INFO] File picker cancelled; enter path below or type 'q' to quit.")
        except Exception as e:
            print(f"[INFO] GUI file picker unavailable ({e}); falling back to CMD prompt.")

    while True:
        try:
            raw = input("Enter Division Mapping Excel path (.xlsx) or 'q' to quit: ").strip()
        except (EOFError, KeyboardInterrupt):
            print()
            return None
        cleaned = raw.strip('"').strip("'").strip()
        if not cleaned:
            print("[WARN] Mapping file path cannot be empty.")
            continue
        if cleaned.lower() in ("q", "quit", "exit"):
            return None
        norm = os.path.normpath(cleaned)
        if not os.path.isfile(norm):
            print(f"[WARN] File not found: {norm}. Please try again.")
            continue
        if os.path.splitext(norm)[1].lower() not in (".xlsx", ".xls", ".xlsm"):
            print("[WARN] Expected an Excel workbook (.xlsx / .xls / .xlsm). Please try again.")
            continue
        return norm


def prompt_for_mode() -> str:
    """Interactively asks user to choose OA Register vs Full Statewide Summary (default: oa)."""
    try:
        choice = input("Select mode — [1] Open Access Register (default) | [2] Full Statewide Summary: ").strip()
    except (EOFError, KeyboardInterrupt):
        return "oa"
    return "full" if choice == "2" or choice.lower() == "full" else "oa"


# ----------------- MAIN CLI ENTRYPOINT -----------------
def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="Standalone Open Access & Billing Revenue Analysis (DuckDB + Tiered Excel/CSV Exports)"
    )
    parser.add_argument("--data-dir", default=DEFAULT_MASTER_DATA_DIR, help="Path to monthly master data folder (if omitted, prompts interactively)")
    parser.add_argument("--no-gui", action="store_true", help="Skip tkinter dialogs and use CMD text prompts when paths are omitted")
    parser.add_argument("--mapping-file", default=DEFAULT_MAPPING_PATH, help="Path to UPPCL Division Code Mapping.xlsx (if omitted and scanning source, prompts interactively)")
    parser.add_argument("--duckdb-threads", type=int, default=None, help="Override DuckDB thread count (env: DUCKDB_THREADS)")
    parser.add_argument("--duckdb-memory-limit", default=None, help="Override DuckDB memory_limit, e.g. 4GiB (env: DUCKDB_MEMORY_LIMIT)")
    parser.add_argument("--duckdb-temp-dir", default=None, help="Override DuckDB disk-spill temp directory (env: DUCKDB_TEMP_DIR)")
    parser.add_argument("--duckdb-max-temp-size", default=None, help="Override DuckDB max_temp_directory_size, e.g. 20GiB (env: DUCKDB_MAX_TEMP_SIZE)")
    parser.add_argument("--cache-dir", default=DEFAULT_CACHE_DIR, help="Directory for ZSTD Parquet caches")
    parser.add_argument("--parquet", default=None, help="Optional explicit Parquet file (bypasses source directory scan)")
    parser.add_argument("--mode", choices=["oa", "full"], default=None, help="Dataset mode: oa (Open Access register) or full (statewide division summary)")
    parser.add_argument("--month", default=None, help="Override master month (01-12)")
    parser.add_argument("--year", default=None, help="Override master year (YYYY)")
    parser.add_argument("--admin-level", choices=["discom", "zone", "circle", "division"], default="division", help="Admin hierarchy summary level")
    parser.add_argument("--no-subtotals", action="store_true", help="Disable Circle/Zone/DISCOM subtotal rows in summary")
    parser.add_argument("--output-dir", default=DEFAULT_OUTPUT_DIR, help="Output directory (defaults to ./output alongside script)")
    parser.add_argument("--format", choices=["auto", "xlsx", "csv", "csv.gz"], default="auto", help="Detailed list export format")
    parser.add_argument("--column-scope", choices=["all", "executive", "billing", "technical"], default="all", help="Columns exported in detailed list")
    parser.add_argument("--force-refresh", action="store_true", help="Force rebuild Parquet cache from source .csv.gz files")

    # Multi-value filters (comma-separated)
    filter_arg_map = {
        "--discom": "DISCOM", "--zone": "ZONE_NAME", "--circle": "CIRCLE_NAME",
        "--division": "DIVISION_NAME", "--opr-flag": "OPR_FLG", "--tariff": "TARIFF_CATEGORY",
        "--billed": "BILLED_FLAG", "--paid": "PAID_FLAG", "--oa-config": "OA_CONFIG",
        "--smart-meter": "SMART_METER_FLAG", "--load-range": "LOAD_RANGE",
        "--supply-type": "SUPPLY_TYPE", "--connection-type": "CONNECTION_TYPE",
        "--bill-cyc": "BILL_CYC_CD", "--mtr-type": "MTR_TYPE_CD",
        "--mtr-config": "MTR_CONFIG_TY_CD", "--mtr-make": "MTR_MAKE",
        "--mr-source": "MR_SOURCE_CD", "--mr-remark": "METER_READ_REMARK",
        "--bill-basis": "BILL_BASIS", "--inf-bill": "INF_BILL", "--presys": "CMPRESYS_CODE",
    }
    for flag, col in filter_arg_map.items():
        parser.add_argument(flag, default=None, help=f"Comma-separated filter on {col}")

    args = parser.parse_args(argv)
    t_total = time.perf_counter()

    _RUNTIME_DUCKDB_OVERRIDES.clear()
    if args.duckdb_threads is not None:
        _RUNTIME_DUCKDB_OVERRIDES["threads"] = args.duckdb_threads
    if args.duckdb_memory_limit:
        _RUNTIME_DUCKDB_OVERRIDES["memory_limit"] = args.duckdb_memory_limit
    if args.duckdb_temp_dir:
        _RUNTIME_DUCKDB_OVERRIDES["temp_dir"] = args.duckdb_temp_dir
    if args.duckdb_max_temp_size:
        _RUNTIME_DUCKDB_OVERRIDES["max_temp_size"] = args.duckdb_max_temp_size

    print("=" * 78)
    print("OPEN ACCESS & BILLING REVENUE ANALYSIS — STANDALONE DUCKDB RUNNER")
    print("=" * 78)

    # Rule #15: Prompt for Master Data folder if neither --data-dir nor --parquet was passed
    if not args.data_dir and not args.parquet:
        selected_dir = prompt_for_master_data_dir(
            initial_dir=BROWSE_INITIAL_DIR,
            use_gui=(not args.no_gui),
        )
        if not selected_dir:
            print("[CANCELLED] No Master Data folder selected. Exiting.")
            return 0
        args.data_dir = selected_dir

    # Rule #15: Prompt for Division Mapping workbook when scanning source archives without --mapping-file
    if not args.parquet and not args.mapping_file:
        selected_map = prompt_for_mapping_file(
            initial_dir=MAPPING_BROWSE_INITIAL_DIR,
            use_gui=(not args.no_gui),
        )
        if not selected_map:
            print("[CANCELLED] No Division Mapping workbook selected. Exiting.")
            return 0
        args.mapping_file = selected_map

    # Ask for mode interactively only when user had to select the folder and didn't pass --mode
    if args.mode is None:
        if sys.stdin and sys.stdin.isatty() and not args.parquet:
            args.mode = prompt_for_mode()
        else:
            args.mode = "oa"

    # Rule #14.12 & #15: Print host-aware DuckDB resource limits & full import audit transparency
    limits = compute_duckdb_limits()
    period_src = args.data_dir if args.data_dir else os.path.basename(args.parquet or "")
    period = parse_folder_period(period_src)
    month = f"{int(args.month):02d}" if args.month else period["month"]
    year = args.year.strip() if args.year else period["year"]
    period_display = f"{MONTH_NAMES.get(month, month)} {year}"
    period_tag = f"{month}{year}"

    print(f"Master Source: {args.parquet if args.parquet else args.data_dir}")
    if args.parquet and os.path.exists(args.parquet):
        print(f"  Audit Info : 1 Parquet file | {format_bytes_human(os.path.getsize(args.parquet))}")
    elif args.data_dir and os.path.isdir(args.data_dir):
        _cat = discover_master_files(args.data_dir)
        _tot_b = sum(os.path.getsize(fp) for fp in _cat["filepath"] if os.path.exists(fp)) if not _cat.empty else 0
        print(f"  Audit Info : {format_in(len(_cat))} valid .csv.gz files | {format_bytes_human(_tot_b)}")
    if args.mapping_file and os.path.isfile(args.mapping_file):
        print(f"Mapping File : {args.mapping_file} ({format_bytes_human(os.path.getsize(args.mapping_file))})")
    print(f"DuckDB Limits: RAM={limits['memory_limit']} | Threads={limits['threads']} | Spill={limits['max_temp_directory_size']} | ExtCache=OFF")
    print(f"Temp SpillDir: {limits['temp_directory']}")
    print(f"Period       : {period_display}")
    print(f"Mode         : {args.mode.upper()}")
    print(f"Admin Level  : {args.admin_level.upper()} (subtotals={'ON' if not args.no_subtotals else 'OFF'})")
    print(f"Output Dir   : {args.output_dir}")

    try:
        parquet_path = load_or_build_parquet(
            mode=args.mode,
            data_dir=args.data_dir,
            mapping_path=args.mapping_file,
            cache_dir=args.cache_dir,
            month=month,
            year=year,
            force_refresh=args.force_refresh,
            explicit_parquet=args.parquet,
        )
    except Exception as e:
        sys.stderr.write(f"[ERROR] Failed to prepare DuckDB Parquet source: {e}\n")
        return 1

    # Inspect schema & apply filters via DuckDB
    con = create_con()
    try:
        avail_cols = [str(r[0]) for r in con.execute(f"DESCRIBE SELECT * FROM read_parquet({_sql_lit(parquet_path.replace(os.sep, '/'))}) LIMIT 0").fetchall()]
        active_filters: Dict[str, List[str]] = {}
        for flag, col in filter_arg_map.items():
            attr = flag.lstrip("-").replace("-", "_")
            vals = _split_arg(getattr(args, attr, None))
            if vals:
                if len(vals) == 1 and vals[0].upper() == "ALL":
                    continue
                active_filters[col] = vals

        # Option B parity alignment with dashboard (config.py / commit 64f2ecf):
        # In OA Register mode, default OPR_FLG to ['Y'] unless user explicitly passed --opr-flag
        if args.mode == "oa" and "OPR_FLG" in avail_cols and args.opr_flag is None:
            active_filters["OPR_FLG"] = ["Y"]
            print("[DEFAULT FILTER] OPR_FLG=Y (matches dashboard default). Pass --opr-flag ALL or --opr-flag Y,N to include disconnected records.")

        where_sql, params = build_where_clause(active_filters, avail_cols)
        df_filtered = con.execute(
            f"SELECT * FROM read_parquet({_sql_lit(parquet_path.replace(os.sep, '/'))}) {where_sql}",
            params,
        ).df()
    finally:
        con.close()

    kpi = compute_kpi(df_filtered)
    admin_col = ADMIN_CLI_MAP[args.admin_level]
    admin_df = build_admin_summary(df_filtered, group_col=admin_col, include_subtotals=(not args.no_subtotals))

    print("-" * 78)
    print(f"Total Consumers     : {format_in(kpi['total_consumers'])}")
    print(f"Billed / Unbilled   : {format_in(kpi['billed_consumers'])} / {format_in(kpi['unbilled_consumers'])} ({format_in(kpi['billing_ratio'], 1)}%)")
    print(f"Sold Units          : {format_in(kpi['sold_units_mu'], 2)} MU ({format_in(kpi['sold_units_kwh'], 0)} kWh)")
    print(f"Current Assessment  : ₹ {format_in(kpi['current_assessment']/1e7, 2)} Cr")
    print(f"CA Excl. Subsidy    : ₹ {format_in(kpi['ca_ex_subs']/1e7, 2)} Cr")
    print(f"Payment Realization : ₹ {format_in(kpi['payment_amount']/1e7, 2)} Cr ({format_in(kpi['payment_count'])} paying)")
    print(f"Total Outstanding   : ₹ {format_in(kpi['total_outstanding']/1e7, 2)} Cr")
    print("-" * 78)

    os.makedirs(args.output_dir, exist_ok=True)
    mode_tag = "OA" if args.mode == "oa" else "Statewide"
    summary_path = os.path.join(args.output_dir, f"{mode_tag}_Summary_{args.admin_level}_{period_tag}.xlsx")
    detail_base = os.path.join(args.output_dir, f"{mode_tag}_Detail_List_{period_tag}")

    select_cols = (
        [c for c in COLUMN_PRESETS[args.column_scope] if c in avail_cols]
        if args.column_scope in COLUMN_PRESETS and args.mode == "oa"
        else avail_cols
    )
    if not select_cols:
        select_cols = avail_cols

    sum_res = export_summary_xlsx(kpi, admin_df, summary_path, period_display, args.mode)
    print(f"[EXPORT] Summary (.xlsx)     : {sum_res['path']} | {format_in(sum_res['rows'])} rows | {sum_res['elapsed_s']:.3f}s")

    det_res = export_detail_list(parquet_path, where_sql, params, select_cols, detail_base, args.format)
    parity_tag = "[PARITY OK]" if det_res["parity_ok"] else "[PARITY MISMATCH]"
    print(
        f"[EXPORT] Detail ({det_res['format']})     : {det_res['path']} | "
        f"{format_in(det_res['exported_rows'])}/{format_in(det_res['expected_rows'])} rows | "
        f"{det_res['col_count']} cols | {det_res['elapsed_s']:.3f}s | {parity_tag}"
    )

    if not det_res["parity_ok"]:
        sys.stderr.write("[ERROR] Export row parity mismatch detected!\n")
        return 2

    print(f"[DONE] Completed successfully in {time.perf_counter() - t_total:.2f}s.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
