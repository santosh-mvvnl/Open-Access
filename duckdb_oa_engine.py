r"""
DuckDB High-Performance Vectorized Open Access & Billing Engine.
Direct query & extraction on compressed CSV (.csv.gz) and ZSTD Parquet files.
Conforms strictly to Universal Agent Rules (global.md):
- Rule #4: Pure Authentic Portal Data (Zero Synthetic Data Policy)
- Rule #6: Programmatic 1:1 Summary-to-Detail Count Parity Validation
- Rule #7 & #12: Omnidirectional Cascading Filters with Independent Exclusion Recalculation
- Rule #8: Indian Number Formatting (`#,##,##0` / `#,##,##0.00`)
- Rule #9: Configurable Paths, Thresholds, and Column Resolution
- Rule #13.9: Tiered Export Architecture (Native DuckDB COPY CSV + Styled/Streaming Excel)
- Rule #14: DuckDB as Mandatory Default Database & SQL Query Engine
"""

import io
import os
import re
import glob
import time
import math
from typing import Dict, List, Any, Optional, Tuple, Callable

import duckdb
import pandas as pd
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from config import (
    CACHE_DIR,
    PARQUET_COMPRESSION,
    MIN_ARCHIVE_BYTES,
    DEFAULT_OA_SUBSTRING,
    DEFAULT_SMART_METER_SUBSTRING,
    DUCKDB_EXPANSION_FACTOR,
    AUTO_EXCEL_MAX_ROWS,
    AUTO_EXCEL_MAX_CELLS,
    STYLED_EXCEL_MAX_ROWS,
    EXCEL_MAX_DATA_ROWS,
    EXPORT_STREAM_BATCH_SIZE,
    EXCEL_INT_FORMAT,
    EXCEL_FLOAT_FORMAT,
    EXCEL_THEME,
    HIERARCHY_LEVEL_CHAINS,
    NUMERIC_METRIC_COLUMNS,
    compute_duckdb_resource_limits,
    format_bytes_human,
)
from open_access_schema import (
    DISCOMS,
    MONTH_SHORT_TO_NUM,
    load_division_mapping,
    derive_tariff_category,
    derive_billed_flag,
    derive_paid_flag,
    derive_oa_config,
    derive_smart_meter_flag,
    convert_load_kw_and_range,
)

os.makedirs(CACHE_DIR, exist_ok=True)

_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F]")
_NUM_TO_MONTH_SHORT: Dict[str, str] = {v: k for k, v in MONTH_SHORT_TO_NUM.items()}


# ----------------- DUCKDB CONNECTION, RESOURCE SIZING & SQL HELPERS (RULE #14.12) -----------------
def create_duckdb_connection(
    db_path: str = ":memory:",
    threads: Optional[int] = None,
    memory_limit: Optional[str] = None,
    temp_dir: Optional[str] = None,
    max_temp_size: Optional[str] = None,
) -> duckdb.DuckDBPyConnection:
    """
    Creates a host-aware DuckDB connection per Rule #14.12:
    - Dynamic memory_limit, threads, and max_temp_directory_size scaled from host RAM/CPU/disk
    - Explicit auto-created temp_directory (git-ignored) for safe disk spilling
    - enable_external_file_cache = false & preserve_insertion_order = false
    """
    limits = compute_duckdb_resource_limits(
        threads_override=threads,
        memory_limit_override=memory_limit,
        temp_dir_override=temp_dir,
        max_temp_size_override=max_temp_size,
    )
    spill_dir = limits["temp_directory"].replace("\\", "/")
    con = duckdb.connect(database=db_path)
    con.execute("SET preserve_insertion_order = false;")
    con.execute("SET enable_external_file_cache = false;")
    con.execute(f"SET threads TO {int(limits['threads'])};")
    con.execute(f"SET memory_limit = {_sql_escape_literal(limits['memory_limit'])};")
    con.execute(f"SET temp_directory = {_sql_escape_literal(spill_dir)};")
    con.execute(f"SET max_temp_directory_size = {_sql_escape_literal(limits['max_temp_directory_size'])};")
    return con


def _is_schema_mismatch_error(err: Exception) -> bool:
    """Detects DuckDB CSV schema/column-mismatch errors where union_by_name=true fallback is warranted."""
    msg = str(err).lower()
    return any(tok in msg for tok in ("column", "mismatch", "schema", "binder error", "different number of"))


def plan_file_batches(
    file_rows: List[Dict[str, Any]],
    memory_limit_bytes: Optional[int] = None,
    max_files_per_batch: Optional[int] = None,
) -> List[List[str]]:
    """
    Dynamically splits compressed master files into RAM-scaled batches (Rule #14.12).
    Uses ~35% of DuckDB memory_limit divided by DUCKDB_EXPANSION_FACTOR as batch compressed-size budget.
    """
    if not file_rows:
        return []
    mem_bytes = memory_limit_bytes or compute_duckdb_resource_limits()["memory_limit_bytes"]
    budget_bytes = max(16 * (1024 ** 2), int((mem_bytes * 0.35) / max(1.0, DUCKDB_EXPANSION_FACTOR)))

    batches: List[List[str]] = []
    cur_batch: List[str] = []
    cur_bytes = 0
    for rec in file_rows:
        fp = str(rec["filepath"])
        sz = max(0, int(rec.get("size_bytes", 0) or (float(rec.get("size_mb", 0.0)) * 1024 * 1024)))
        limit_hit = (max_files_per_batch is not None and len(cur_batch) >= max_files_per_batch)
        if cur_batch and ((cur_bytes + sz > budget_bytes) or limit_hit):
            batches.append(cur_batch)
            cur_batch = []
            cur_bytes = 0
        cur_batch.append(fp)
        cur_bytes += sz
    if cur_batch:
        batches.append(cur_batch)
    return batches


def inspect_import_folder(base_dir: str) -> Dict[str, Any]:
    """Validates and summarizes a Master Data folder for Rule #15 audit transparency."""
    if not base_dir or not str(base_dir).strip():
        return {"ok": False, "error": "No Master Data folder selected.", "path": "", "file_count": 0, "total_bytes": 0, "total_human": "0 B"}
    norm = os.path.normpath(str(base_dir).strip())
    if not os.path.exists(norm):
        return {"ok": False, "error": f"Folder not found: {norm}", "path": norm, "file_count": 0, "total_bytes": 0, "total_human": "0 B"}
    if not os.path.isdir(norm):
        return {"ok": False, "error": f"Path is not a directory: {norm}", "path": norm, "file_count": 0, "total_bytes": 0, "total_human": "0 B"}
    cat = discover_master_files(norm)
    if cat.empty:
        return {"ok": False, "error": f"No valid .csv.gz master archives found in: {norm}", "path": norm, "file_count": 0, "total_bytes": 0, "total_human": "0 B"}
    total_bytes = int(sum(os.path.getsize(fp) for fp in cat["filepath"] if os.path.exists(fp)))
    return {
        "ok": True,
        "error": "",
        "path": norm,
        "file_count": len(cat),
        "discoms": sorted(cat["discom"].unique().tolist()),
        "total_bytes": total_bytes,
        "total_human": format_bytes_human(total_bytes),
    }


def inspect_mapping_file(mapping_path: str) -> Dict[str, Any]:
    """Validates and summarizes a Division Mapping Excel workbook for Rule #15 audit transparency."""
    if not mapping_path or not str(mapping_path).strip():
        return {"ok": False, "error": "No Division Mapping workbook selected.", "path": "", "size_bytes": 0, "size_human": "0 B"}
    norm = os.path.normpath(str(mapping_path).strip())
    if not os.path.exists(norm):
        return {"ok": False, "error": f"Mapping file not found: {norm}", "path": norm, "size_bytes": 0, "size_human": "0 B"}
    if not os.path.isfile(norm):
        return {"ok": False, "error": f"Mapping path is not a file: {norm}", "path": norm, "size_bytes": 0, "size_human": "0 B"}
    ext = os.path.splitext(norm)[1].lower()
    if ext not in (".xlsx", ".xls", ".xlsm"):
        return {"ok": False, "error": f"Unsupported mapping file extension '{ext}'. Expected .xlsx or .xls.", "path": norm, "size_bytes": 0, "size_human": "0 B"}
    size_bytes = os.path.getsize(norm)
    if size_bytes <= 0:
        return {"ok": False, "error": f"Mapping file is empty: {norm}", "path": norm, "size_bytes": 0, "size_human": "0 B"}
    return {
        "ok": True,
        "error": "",
        "path": norm,
        "size_bytes": size_bytes,
        "size_human": format_bytes_human(size_bytes),
    }


def _sql_escape_literal(val: str) -> str:
    """Safely escapes a string literal for DuckDB SQL single-quoted contexts."""
    return "'" + str(val).replace("'", "''") + "'"


def _sql_quote_ident(ident: str) -> str:
    """Safely double-quotes a SQL identifier for DuckDB."""
    return '"' + str(ident).replace('"', '""') + '"'


def _escape_sql_params_single_pass(sql: str, params: List[Any]) -> str:
    """
    Safely substitutes `?` placeholders in a single pass for DuckDB COPY statements
    (which in some DuckDB versions do not accept bound parameter arrays).
    """
    if not params:
        return sql
    param_iter = iter(params)

    def _fmt(v: Any) -> str:
        if v is None:
            return "NULL"
        if isinstance(v, bool):
            return "TRUE" if v else "FALSE"
        if isinstance(v, (int, np.integer)):
            return str(int(v))
        if isinstance(v, (float, np.floating)):
            return str(float(v)) if math.isfinite(float(v)) else "NULL"
        return _sql_escape_literal(str(v))

    def _repl(_match: re.Match) -> str:
        try:
            return _fmt(next(param_iter))
        except StopIteration:
            raise ValueError("Fewer parameters supplied than '?' placeholders in SQL.")

    out = re.sub(r"\?", _repl, sql)
    return out


def sanitize_excel_value(val: Any) -> Any:
    """Removes illegal XML 1.0 control characters to avoid openpyxl IllegalCharacterError."""
    if isinstance(val, str):
        return _ILLEGAL_XML_RE.sub("", val)
    return val


def sanitize_sheet_name(name: str, default: str = "Sheet1") -> str:
    """Sanitizes Excel worksheet title to satisfy Excel's 31-character and forbidden-char rules."""
    cleaned = re.sub(r"[:\\/?*\[\]]", "_", str(name or "").strip())
    cleaned = cleaned[:31].strip()
    return cleaned or default


def write_dataframe_to_parquet_duckdb(df: pd.DataFrame, parquet_path: str, compression: Optional[str] = None) -> None:
    """Writes a DataFrame to a compressed Parquet file via DuckDB COPY (Rule #14)."""
    os.makedirs(os.path.dirname(os.path.abspath(parquet_path)), exist_ok=True)
    comp = (compression or PARQUET_COMPRESSION).upper()
    norm_path = parquet_path.replace("\\", "/")
    con = create_duckdb_connection()
    try:
        con.register("_export_src_df", df)
        con.execute(
            f"COPY (SELECT * FROM _export_src_df) TO {_sql_escape_literal(norm_path)} "
            f"(FORMAT PARQUET, COMPRESSION {comp})"
        )
    finally:
        con.close()


def read_parquet_duckdb(parquet_path: str) -> pd.DataFrame:
    """Reads a Parquet cache file via DuckDB (Rule #14)."""
    norm_path = parquet_path.replace("\\", "/")
    con = create_duckdb_connection()
    try:
        return con.execute("SELECT * FROM read_parquet(?)", [norm_path]).df()
    finally:
        con.close()


def build_billed_flag_sql(col_name: str, master_month: str, master_year: str) -> str:
    """
    Constructs a dynamic DuckDB SQL boolean expression matching LAST_BILL_DATE
    against master_month & master_year across all authentic UPPCL formats:
    - DD-MMM-YYYY / DD-MMM-YY (e.g., 21-OCT-2026, 21-OCT-26)
    - YYYY-MM-DD / YYYY/MM/DD (e.g., 2026-10-21)
    - DD/MM/YYYY / DD-MM-YYYY (e.g., 21/10/2026)
    """
    m_num = f"{int(master_month):02d}"
    m_short = _NUM_TO_MONTH_SHORT.get(m_num, "OCT")
    y_full = str(master_year).strip()
    y_short = y_full[-2:]
    col = f"UPPER(TRIM(COALESCE({_sql_quote_ident(col_name)}, '')))"
    return (
        f"("
        f"regexp_matches({col}, '[0-9]{{1,2}}[-/ ]{m_short}[-/ ]({y_full}|{y_short})([^0-9]|$)')"
        f" OR regexp_matches({col}, '^{y_full}[-/]0?{int(m_num)}[-/][0-9]{{1,2}}([^0-9]|$)')"
        f" OR regexp_matches({col}, '^[0-9]{{1,2}}[-/]0?{int(m_num)}[-/]{y_full}([^0-9]|$)')"
        f")"
    )


def get_parquet_cache_paths(base_dir: str, cache_dir: Optional[str] = None) -> Dict[str, str]:
    """Returns canonical Parquet cache file paths for a master data folder."""
    target_dir = cache_dir or CACHE_DIR
    os.makedirs(target_dir, exist_ok=True)
    folder_name = os.path.basename(os.path.normpath(base_dir)).strip()
    return {
        "oa": os.path.join(target_dir, f"{folder_name}_oa_dataset.parquet"),
        "full_summary": os.path.join(target_dir, f"{folder_name}_full_master_summary.parquet"),
    }


def is_summary_dataframe(df: pd.DataFrame) -> bool:
    """Identifies whether a DataFrame is a pre-aggregated division summary table."""
    return df is not None and not df.empty and "total_consumers" in df.columns


# ----------------- FILE DISCOVERY -----------------
def discover_master_files(base_dir: str, min_bytes: Optional[int] = None) -> pd.DataFrame:
    """
    Scans base_dir and returns catalog of all valid master files (> min_bytes):
    [filepath, discom, div_code, filename, size_mb]
    """
    if not base_dir or not os.path.exists(base_dir):
        return pd.DataFrame()

    threshold = MIN_ARCHIVE_BYTES if min_bytes is None else min_bytes
    pattern1 = os.path.join(base_dir, "*", "*.csv.gz")
    pattern2 = os.path.join(base_dir, "*.csv.gz")
    all_files = sorted(set(glob.glob(pattern1) + glob.glob(pattern2)))

    records = []
    for f in all_files:
        try:
            size_bytes = os.path.getsize(f)
        except OSError:
            continue
        if size_bytes < threshold:  # Skip empty gzip headers
            continue

        fname = os.path.basename(f)
        parent = os.path.basename(os.path.dirname(f)).upper()
        m = re.search(r"(DIV\d+)", fname, re.IGNORECASE)
        div_code = m.group(1).upper() if m else ""

        discom_lookup = {d.upper(): d for d in DISCOMS}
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

        records.append({
            "filepath": f.replace("\\", "/"),
            "discom": discom,
            "div_code": div_code,
            "filename": fname,
            "size_mb": round(size_bytes / (1024 * 1024), 2),
        })

    return pd.DataFrame(records)


def _discover_csv_columns(file_path: str) -> List[str]:
    """Discovers authentic column names from a compressed CSV via DuckDB (Rule #9)."""
    con = create_duckdb_connection(threads=2)
    try:
        desc = con.execute(
            "DESCRIBE SELECT * FROM read_csv_auto(?, all_varchar=true) LIMIT 0",
            [file_path],
        ).df()
        return [str(c).strip().upper() for c in desc["column_name"].tolist()]
    except Exception:
        return []
    finally:
        con.close()


# ----------------- VECTORIZED ENRICHMENT -----------------
def enrich_master_dataframe(
    df: pd.DataFrame,
    master_month: str,
    master_year: str,
    div_map: Dict[str, Dict[str, str]],
) -> pd.DataFrame:
    """
    Applies authoritative division hierarchy and all derived columns:
    1. Administrative Hierarchy: DISCOM, ZONE_NAME, CIRCLE_NAME, DIVISION_NAME, DISTRICT
    1B. Composite Consumer Key: DISCOM_ACCT_ID (guaranteed statewide uniqueness)
    2. BILLED_FLAG
    3. PAID_FLAG
    4. TARIFF_CATEGORY
    5. OA_CONFIG
    6. SMART_METER_FLAG
    7. LOAD_KW & LOAD_RANGE
    """
    if df.empty:
        return df

    df = df.copy()
    df.columns = [c.strip().upper() for c in df.columns]

    if "DIV_CODE" in df.columns:
        div_codes = df["DIV_CODE"].astype(str).str.strip().str.upper()
    else:
        div_codes = pd.Series([""] * len(df), index=df.index)

    mapped_div, mapped_circle, mapped_zone, mapped_discom, mapped_district = [], [], [], [], []
    for d_code in div_codes:
        meta = div_map.get(d_code, {})
        mapped_div.append(meta.get("DIVISION_NAME", d_code or "Unmapped"))
        mapped_circle.append(meta.get("CIRCLE_NAME", "Unmapped"))
        mapped_zone.append(meta.get("ZONE_NAME", "Unmapped"))
        disc = meta.get("DISCOM", "")
        if not disc or disc == "NAN":
            if d_code.startswith("DIV1"):
                disc = "PVVNL"
            elif d_code.startswith("DIV2"):
                disc = "DVVNL"
            elif d_code.startswith("DIV3"):
                disc = "MVVNL"
            elif d_code.startswith("DIV4"):
                disc = "PuVVNL"
            elif d_code.startswith("DIV5"):
                disc = "KESCO"
            else:
                disc = "OTHER"
        mapped_discom.append(disc)
        mapped_district.append(meta.get("DISTRICT", ""))

    df["DIVISION_NAME"] = mapped_div
    df["CIRCLE_NAME"] = mapped_circle
    df["ZONE_NAME"] = mapped_zone
    df["DISCOM"] = mapped_discom
    df["DISTRICT"] = mapped_district

    # 1B. Composite uniqueness key: DISCOM + ACCT_ID
    if "ACCT_ID" in df.columns:
        df["DISCOM_ACCT_ID"] = [
            f"{str(d).strip().upper()}_{str(a).strip()}"
            if a is not None and not pd.isna(a) and str(a).strip() and str(a).strip().upper() not in ("-", "NAN", "NULL", "NONE")
            else ""
            for d, a in zip(df["DISCOM"], df["ACCT_ID"])
        ]
    else:
        df["DISCOM_ACCT_ID"] = ""

    # 2. BILLED_FLAG
    df["BILLED_FLAG"] = (
        [derive_billed_flag(dt, master_month, master_year) for dt in df["LAST_BILL_DATE"]]
        if "LAST_BILL_DATE" in df.columns
        else "Unbilled"
    )

    # 3. PAID_FLAG
    df["PAID_FLAG"] = (
        [derive_paid_flag(amt) for amt in df["TOTAL_PAY_AMT"]]
        if "TOTAL_PAY_AMT" in df.columns
        else "Unpaid"
    )

    # 4. TARIFF_CATEGORY
    df["TARIFF_CATEGORY"] = (
        [derive_tariff_category(st) for st in df["SUPPLY_TYPE"]]
        if "SUPPLY_TYPE" in df.columns
        else "Unknown"
    )

    # 5. OA_CONFIG
    df["OA_CONFIG"] = (
        [derive_oa_config(cfg) for cfg in df["MTR_CONFIG_TY_CD"]]
        if "MTR_CONFIG_TY_CD" in df.columns
        else "NO"
    )

    # 6. SMART_METER_FLAG
    smart_col = next(
        (c for c in ("CMPRESYS_CODE", "CMPRESYS_CD", "PRESYS_CD") if c in df.columns),
        None,
    )
    df["SMART_METER_FLAG"] = (
        [derive_smart_meter_flag(v) for v in df[smart_col]] if smart_col else "NO"
    )

    # 7. LOAD_KW & LOAD_RANGE
    if "LOAD" in df.columns and "LOAD_UNIT" in df.columns:
        kw_list, range_list = [], []
        for l_val, u_val in zip(df["LOAD"], df["LOAD_UNIT"]):
            kw, rng = convert_load_kw_and_range(l_val, u_val)
            kw_list.append(kw)
            range_list.append(rng)
        df["LOAD_KW"] = kw_list
        df["LOAD_RANGE"] = range_list
    else:
        df["LOAD_KW"] = None
        df["LOAD_RANGE"] = "Unknown/Invalid"

    # Numeric conversion for KPI metrics
    for num_f in NUMERIC_METRIC_COLUMNS:
        if num_f in df.columns:
            df[num_f] = pd.to_numeric(df[num_f], errors="coerce").fillna(0.0)

    return df


# ----------------- OPEN ACCESS EXTRACTION & CACHE ENGINE -----------------
def load_or_extract_oa_dataset(
    base_dir: str,
    master_month: str,
    master_year: str,
    progress_callback: Optional[Callable[[float, str], None]] = None,
    force_refresh: bool = False,
    cache_dir: Optional[str] = None,
    mapping_path: Optional[str] = None,
) -> pd.DataFrame:
    """
    Extracts all Open Access records (MTR_CONFIG_TY_CD contains OA substring) across all DISCOMs.
    Caches as ZSTD-compressed Parquet via DuckDB COPY for sub-second reloading (Rule #14).
    """
    cache_file = get_parquet_cache_paths(base_dir, cache_dir=cache_dir)["oa"]

    if os.path.exists(cache_file) and not force_refresh:
        try:
            df = read_parquet_duckdb(cache_file)
            if not df.empty:
                return df
        except Exception as e:
            print(f"Cache read error ({cache_file}): {e}; rebuilding from source archives.")

    file_catalog = discover_master_files(base_dir)
    if file_catalog.empty:
        return pd.DataFrame()

    div_map = load_division_mapping(mapping_path) if mapping_path else {}
    extracted_dfs = []
    oa_pattern = f"%{DEFAULT_OA_SUBSTRING.upper()}%"

    discom_groups = list(file_catalog.groupby("discom"))
    total_groups = max(1, len(discom_groups))

    for idx, (discom, group) in enumerate(discom_groups):
        if progress_callback:
            progress_callback(idx / total_groups, f"Extracting Open Access records for {discom} ({len(group)} files)...")

        flist = group["filepath"].tolist()
        if not flist:
            continue

        file_rows = group.to_dict("records")
        batches = plan_file_batches(file_rows)
        con = create_duckdb_connection()
        try:
            for batch in batches:
                query = """
                    SELECT *
                    FROM read_csv_auto(?, all_varchar=true)
                    WHERE UPPER(COALESCE(MTR_CONFIG_TY_CD, '')) LIKE ?
                """
                try:
                    batch_df = con.execute(query, [batch, oa_pattern]).df()
                    if not batch_df.empty:
                        extracted_dfs.append(batch_df)
                except Exception as e:
                    if _is_schema_mismatch_error(e):
                        try:
                            q_union = """
                                SELECT *
                                FROM read_csv_auto(?, all_varchar=true, union_by_name=true)
                                WHERE UPPER(COALESCE(MTR_CONFIG_TY_CD, '')) LIKE ?
                            """
                            batch_df = con.execute(q_union, [batch, oa_pattern]).df()
                            if not batch_df.empty:
                                extracted_dfs.append(batch_df)
                            continue
                        except Exception as union_err:
                            print(f"Schema-union fallback warning for {discom}: {union_err}; retrying file-by-file.")
                    else:
                        print(f"Batch read warning for {discom}: {e}; retrying file-by-file.")
                    for single_f in batch:
                        try:
                            s_df = con.execute(query, [single_f, oa_pattern]).df()
                            if not s_df.empty:
                                extracted_dfs.append(s_df)
                        except Exception as file_err:
                            print(f"  Skipping unreadable file {single_f}: {file_err}")
        finally:
            con.close()

    if progress_callback:
        progress_callback(0.95, "Enriching derived columns and administrative taxonomy...")

    if not extracted_dfs:
        return pd.DataFrame()

    full_oa_df = pd.concat(extracted_dfs, ignore_index=True)
    full_oa_df = enrich_master_dataframe(full_oa_df, master_month, master_year, div_map)

    try:
        write_dataframe_to_parquet_duckdb(full_oa_df, cache_file)
    except Exception as e:
        print(f"Warning: Could not write Parquet cache via DuckDB: {e}")

    if progress_callback:
        progress_callback(1.0, f"Extraction complete: {len(full_oa_df)} Open Access records found.")

    return full_oa_df


# ----------------- RAM-SCALED BATCHED AGGREGATION (RULE #14.12) -----------------
def aggregate_files_batched_duckdb(
    file_rows: List[Dict[str, Any]],
    master_month: str,
    master_year: str,
    discom: str = "",
    max_files_per_batch: Optional[int] = None,
) -> pd.DataFrame:
    """
    RAM-scaled batched additive pre-aggregation across multiple .csv.gz files (Rule #14.12).
    Pre-aggregates additive metrics (COUNT, SUM) per batch and rolls up identically in DuckDB.
    Uses standard read_csv_auto by default; retries with union_by_name=true ONLY on schema mismatch.
    """
    if not file_rows:
        return pd.DataFrame()

    billed_expr = build_billed_flag_sql("LAST_BILL_DATE", master_month, master_year)
    oa_pattern = f"%{DEFAULT_OA_SUBSTRING.upper()}%"
    sm_pattern = f"%{DEFAULT_SMART_METER_SUBSTRING.upper()}%"

    batches = plan_file_batches(file_rows, max_files_per_batch=max_files_per_batch)
    batch_partials: List[pd.DataFrame] = []

    con = create_duckdb_connection()
    try:
        for batch in batches:
            sample_cols = _discover_csv_columns(batch[0])
            smart_col = next(
                (c for c in ("CMPRESYS_CODE", "CMPRESYS_CD", "PRESYS_CD") if c in sample_cols),
                None,
            )
            sm_expr = (
                f"CASE WHEN UPPER(COALESCE({_sql_quote_ident(smart_col)}, '')) LIKE ? THEN 1 ELSE 0 END"
                if smart_col
                else "0"
            )
            ordered_params: List[Any] = [oa_pattern] + ([sm_pattern] if smart_col else []) + [batch]

            def _make_sql(union_by_name: bool = False) -> str:
                union_clause = ", union_by_name=true" if union_by_name else ""
                return f"""
                    SELECT
                        DIV_CODE,
                        COUNT(*) AS total_consumers,
                        CAST(SUM(CASE WHEN {billed_expr} THEN 1 ELSE 0 END) AS BIGINT) AS billed_consumers,
                        SUM(COALESCE(TRY_CAST(CONSUMPTION_CURR_MNTH AS DOUBLE), 0.0)) AS sold_units_kwh,
                        SUM(COALESCE(TRY_CAST(CURRENT_ASSESSMENT AS DOUBLE), 0.0)) AS current_assessment,
                        SUM(COALESCE(TRY_CAST(CA_EX_SUBS AS DOUBLE), 0.0)) AS ca_ex_subs,
                        CAST(SUM(CASE WHEN COALESCE(TRY_CAST(TOTAL_PAY_AMT AS DOUBLE), 0.0) > 0 THEN 1 ELSE 0 END) AS BIGINT) AS payment_count,
                        SUM(COALESCE(TRY_CAST(TOTAL_PAY_AMT AS DOUBLE), 0.0)) AS payment_amount,
                        SUM(COALESCE(TRY_CAST(TOTAL_OUTSTANDING AS DOUBLE), 0.0)) AS total_outstanding,
                        CAST(SUM(CASE WHEN UPPER(COALESCE(MTR_CONFIG_TY_CD, '')) LIKE ? THEN 1 ELSE 0 END) AS BIGINT) AS oa_consumers,
                        CAST(SUM({sm_expr}) AS BIGINT) AS smart_meter_consumers
                    FROM read_csv_auto(?, all_varchar=true{union_clause})
                    GROUP BY DIV_CODE
                """

            try:
                part_df = con.execute(_make_sql(False), ordered_params).df()
            except Exception as e:
                if _is_schema_mismatch_error(e):
                    part_df = con.execute(_make_sql(True), ordered_params).df()
                else:
                    raise
            if not part_df.empty:
                batch_partials.append(part_df)

        if not batch_partials:
            return pd.DataFrame()
        if len(batch_partials) == 1:
            rolled = batch_partials[0].copy()
        else:
            combined_parts = pd.concat(batch_partials, ignore_index=True)
            con.register("_batch_parts", combined_parts)
            rolled = con.execute("""
                SELECT
                    DIV_CODE,
                    CAST(SUM(total_consumers) AS BIGINT) AS total_consumers,
                    CAST(SUM(billed_consumers) AS BIGINT) AS billed_consumers,
                    SUM(sold_units_kwh) AS sold_units_kwh,
                    SUM(current_assessment) AS current_assessment,
                    SUM(ca_ex_subs) AS ca_ex_subs,
                    CAST(SUM(payment_count) AS BIGINT) AS payment_count,
                    SUM(payment_amount) AS payment_amount,
                    SUM(total_outstanding) AS total_outstanding,
                    CAST(SUM(oa_consumers) AS BIGINT) AS oa_consumers,
                    CAST(SUM(smart_meter_consumers) AS BIGINT) AS smart_meter_consumers
                FROM _batch_parts
                GROUP BY DIV_CODE
                ORDER BY DIV_CODE
            """).df()
    finally:
        con.close()

    if discom:
        rolled["DISCOM"] = discom
    return rolled


# ----------------- STATEWIDE FULL MASTER SUMMARY EXTRACTION & CACHE ENGINE -----------------
def load_or_extract_full_master_summary(
    base_dir: str,
    master_month: str,
    master_year: str,
    progress_callback: Optional[Callable[[float, str], None]] = None,
    force_refresh: bool = False,
    cache_dir: Optional[str] = None,
    mapping_path: Optional[str] = None,
) -> pd.DataFrame:
    """
    Computes or loads the statewide division-level aggregated summary across all archives
    using RAM-scaled batched DuckDB SQL with dynamic period-aware BILLED_FLAG parsing.
    Caches as ZSTD-compressed Parquet via DuckDB COPY.
    """
    cache_file = get_parquet_cache_paths(base_dir, cache_dir=cache_dir)["full_summary"]

    if os.path.exists(cache_file) and not force_refresh:
        try:
            df = read_parquet_duckdb(cache_file)
            if not df.empty:
                return df
        except Exception as e:
            print(f"Summary cache read error ({cache_file}): {e}; rebuilding from source archives.")

    file_catalog = discover_master_files(base_dir)
    if file_catalog.empty:
        return pd.DataFrame()

    div_map = load_division_mapping(mapping_path) if mapping_path else {}
    all_res = []
    discom_groups = list(file_catalog.groupby("discom"))
    total_groups = max(1, len(discom_groups))

    for idx, (discom, group) in enumerate(discom_groups):
        if progress_callback:
            progress_callback(idx / total_groups, f"Aggregating {discom} ({len(group)} division files)...")

        try:
            df_d = aggregate_files_batched_duckdb(
                group.to_dict("records"),
                master_month=master_month,
                master_year=master_year,
                discom=str(discom),
            )
            if not df_d.empty:
                all_res.append(df_d)
        except Exception as e:
            print(f"Error aggregating {discom}: {e}")

    if not all_res:
        return pd.DataFrame()

    full_summary = pd.concat(all_res, ignore_index=True)
    full_summary["unbilled_consumers"] = (full_summary["total_consumers"] - full_summary["billed_consumers"]).clip(lower=0)
    full_summary["ZONE_NAME"] = [div_map.get(str(d).strip().upper(), {}).get("ZONE_NAME", "Unmapped") for d in full_summary["DIV_CODE"]]
    full_summary["CIRCLE_NAME"] = [div_map.get(str(d).strip().upper(), {}).get("CIRCLE_NAME", "Unmapped") for d in full_summary["DIV_CODE"]]
    full_summary["DIVISION_NAME"] = [div_map.get(str(d).strip().upper(), {}).get("DIVISION_NAME", str(d)) for d in full_summary["DIV_CODE"]]
    full_summary["MASTER_PERIOD"] = f"{int(master_month):02d}{master_year}"

    try:
        write_dataframe_to_parquet_duckdb(full_summary, cache_file)
    except Exception as e:
        print(f"Warning: Could not save summary cache via DuckDB: {e}")

    if progress_callback:
        progress_callback(1.0, f"Statewide summary complete: {int(full_summary['total_consumers'].sum()):,} consumers across {len(full_summary)} divisions.")

    return full_summary


# ----------------- DUCKDB OMNIDIRECTIONAL FILTER ENGINE (RULES #7, #12, #14) -----------------
def build_duckdb_where_clause(
    filter_selections: Dict[str, List[Any]],
    available_columns: List[str],
    exclude_key: Optional[str] = None,
    column_map: Optional[Dict[str, str]] = None,
    available_options_map: Optional[Dict[str, List[Any]]] = None,
) -> Tuple[str, List[Any]]:
    """
    Constructs a parameterized DuckDB WHERE clause from active filter selections.
    Supports Independent Exclusion Recalculation (exclude_key) per Rule #12.
    When a filter has zero selections, emits `1 = 0` to honestly yield zero records.
    When a filter selects ALL available options in scope, omits the predicate unless narrowing.
    """
    clauses: List[str] = []
    params: List[Any] = []
    col_set = set(available_columns)

    for key, sel_vals in filter_selections.items():
        if key == exclude_key:
            continue
        col_name = column_map.get(key, key) if column_map else key
        if col_name not in col_set:
            continue
        if sel_vals is None:
            continue
        if available_options_map and key in available_options_map:
            avail_all = available_options_map[key]
            if len(avail_all) > 0 and len(sel_vals) >= len(avail_all) and set(str(x) for x in sel_vals) >= set(str(x) for x in avail_all):
                continue
        if len(sel_vals) == 0:
            clauses.append("1 = 0")
            continue
        ident = _sql_quote_ident(col_name)
        str_vals = [str(v).strip() for v in sel_vals]
        placeholders = ", ".join(["?"] * len(str_vals))
        clauses.append(f"TRIM(CAST(COALESCE({ident}, '') AS VARCHAR)) IN ({placeholders})")
        params.extend(str_vals)

    where_sql = ("WHERE " + " AND ".join(clauses)) if clauses else ""
    return where_sql, params


def compute_omnidirectional_options_duckdb(
    df: pd.DataFrame,
    filter_specs: List[Dict[str, Any]],
    active_selections: Dict[str, Optional[List[Any]]],
) -> Dict[str, List[str]]:
    """
    Computes omnidirectional cascading distinct options for every active filter dimension
    via DuckDB SQL with Independent Exclusion Recalculation (Rule #7 & #12):
    For each filter F, applies all active filters on OTHER dimensions while excluding F itself.
    """
    if df is None or df.empty:
        return {spec["key"]: [] for spec in filter_specs}

    avail_cols = list(df.columns)
    col_map: Dict[str, str] = {}
    for spec in filter_specs:
        k = spec["key"]
        resolved = spec["column"] if spec["column"] in avail_cols else next(
            (a for a in spec.get("alt_columns", []) if a in avail_cols), None
        )
        if resolved:
            col_map[k] = resolved

    con = create_duckdb_connection()
    options_out: Dict[str, List[str]] = {}
    try:
        con.register("_om_src", df)
        for spec in filter_specs:
            k = spec["key"]
            if k not in col_map:
                options_out[k] = []
                continue
            where_sql, params = build_duckdb_where_clause(
                filter_selections=active_selections,
                available_columns=avail_cols,
                exclude_key=k,
                column_map=col_map,
            )
            col_ident = _sql_quote_ident(col_map[k])
            q = (
                f"SELECT DISTINCT CAST({col_ident} AS VARCHAR) AS opt "
                f"FROM _om_src {where_sql} "
            )
            raw_opts = [
                str(r[0]).strip()
                for r in con.execute(q, params).fetchall()
                if r[0] is not None and str(r[0]).strip() != "" and str(r[0]).strip().upper() != "NAN"
            ]
            # Deduplicate preserving sort/custom order
            unique_opts = sorted(set(raw_opts))
            if "order" in spec and spec["order"]:
                order_idx = {val: i for i, val in enumerate(spec["order"])}
                unique_opts.sort(key=lambda x: (order_idx.get(x, 999), x))
            options_out[k] = unique_opts
    finally:
        con.close()

    return options_out


def filter_dataframe_duckdb(
    df: pd.DataFrame,
    filter_selections: Dict[str, Optional[List[Any]]],
    column_map: Optional[Dict[str, str]] = None,
) -> pd.DataFrame:
    """Applies active filter criteria to a DataFrame via parameterized DuckDB SQL (Rule #14)."""
    if df is None or df.empty:
        return pd.DataFrame(columns=df.columns if df is not None else [])
    where_sql, params = build_duckdb_where_clause(
        filter_selections=filter_selections,
        available_columns=list(df.columns),
        column_map=column_map,
    )
    if not where_sql:
        return df.copy()
    con = create_duckdb_connection()
    try:
        con.register("_flt_src", df)
        return con.execute(f"SELECT * FROM _flt_src {where_sql}", params).df()
    finally:
        con.close()


# ----------------- FULL MASTER DATA DISCOM/DIVISION QUERY -----------------
def query_master_subset(
    file_list: List[str],
    master_month: str,
    master_year: str,
    limit: Optional[int] = None,
    mapping_path: Optional[str] = None,
) -> pd.DataFrame:
    """Executes a direct DuckDB query over a specific set of master files and applies enrichment."""
    if not file_list:
        return pd.DataFrame()

    con = create_duckdb_connection()
    try:
        limit_clause = f"LIMIT {int(limit)}" if limit else ""
        df = con.execute(
            f"SELECT * FROM read_csv_auto(?, all_varchar=true) {limit_clause}",
            [file_list],
        ).df()
    finally:
        con.close()

    div_map = load_division_mapping(mapping_path) if mapping_path else {}
    return enrich_master_dataframe(df, master_month, master_year, div_map)


# ----------------- KPI METRICS CALCULATION (DUCKDB SQL ENGINE, RULE #14) -----------------
def calculate_kpi_summary(df: pd.DataFrame) -> Dict[str, Any]:
    """
    Calculates the 8 standard summary indicators using DuckDB SQL:
    - Total Consumers: Distinct DISCOM + ACCT_ID (excluding blank/null)
    - Billed Consumers: Distinct DISCOM + ACCT_ID where BILLED_FLAG = 'Billed'
    - Unbilled Consumers: Total - Billed
    - Sold Units: SUM of CONSUMPTION_CURR_MNTH (kWh & MU)
    - Current Assessment: SUM of CURRENT_ASSESSMENT
    - CA Excl. Subsidy: SUM of CA_EX_SUBS
    - Payment Count: Distinct paying consumers (DISCOM + ACCT_ID where PAID_FLAG = 'Paid')
    - Payment Amount: SUM of TOTAL_PAY_AMT
    - Total Outstanding: SUM of TOTAL_OUTSTANDING
    """
    empty_kpi = {
        "total_consumers": 0,
        "billed_consumers": 0,
        "unbilled_consumers": 0,
        "billing_ratio": 0.0,
        "sold_units_kwh": 0.0,
        "sold_units_mu": 0.0,
        "current_assessment": 0.0,
        "ca_ex_subs": 0.0,
        "payment_count": 0,
        "payment_amount": 0.0,
        "total_outstanding": 0.0,
    }
    if df is None or df.empty:
        return empty_kpi

    con = create_duckdb_connection()
    try:
        con.register("_kpi_src", df)
        cols = set(df.columns)

        if "total_consumers" in cols:
            row = con.execute("""
                SELECT
                    COALESCE(SUM(TRY_CAST(total_consumers AS DOUBLE)), 0) AS tot_c,
                    COALESCE(SUM(TRY_CAST(billed_consumers AS DOUBLE)), 0) AS b_c,
                    COALESCE(SUM(TRY_CAST(sold_units_kwh AS DOUBLE)), 0) AS sold_kwh,
                    COALESCE(SUM(TRY_CAST(current_assessment AS DOUBLE)), 0) AS ca_amt,
                    COALESCE(SUM(TRY_CAST(ca_ex_subs AS DOUBLE)), 0) AS ca_ex_amt,
                    COALESCE(SUM(TRY_CAST(payment_count AS DOUBLE)), 0) AS pay_cnt,
                    COALESCE(SUM(TRY_CAST(payment_amount AS DOUBLE)), 0) AS pay_amt,
                    COALESCE(SUM(TRY_CAST(total_outstanding AS DOUBLE)), 0) AS out_amt
                FROM _kpi_src
            """).fetchone()
            tot_c = int(round(row[0] or 0))
            b_c = int(round(row[1] or 0))
            unb_c = max(0, tot_c - b_c)
            b_ratio = (b_c / tot_c * 100.0) if tot_c > 0 else 0.0
            sold_kwh = float(row[2] or 0.0)
            return {
                "total_consumers": tot_c,
                "billed_consumers": b_c,
                "unbilled_consumers": unb_c,
                "billing_ratio": round(b_ratio, 2),
                "sold_units_kwh": round(sold_kwh, 2),
                "sold_units_mu": round(sold_kwh / 1e6, 4),
                "current_assessment": round(float(row[3] or 0.0), 2),
                "ca_ex_subs": round(float(row[4] or 0.0), 2),
                "payment_count": int(round(row[5] or 0)),
                "payment_amount": round(float(row[6] or 0.0), 2),
                "total_outstanding": round(float(row[7] or 0.0), 2),
            }

        has_key = ("DISCOM" in cols and "ACCT_ID" in cols)
        valid_pred = (
            "ACCT_ID IS NOT NULL AND TRIM(CAST(ACCT_ID AS VARCHAR)) <> '' "
            "AND UPPER(TRIM(CAST(ACCT_ID AS VARCHAR))) <> 'NAN'"
            if "ACCT_ID" in cols
            else "1 = 1"
        )
        key_expr = "CONCAT_WS('|', UPPER(TRIM(CAST(DISCOM AS VARCHAR))), TRIM(CAST(ACCT_ID AS VARCHAR)))" if has_key else "NULL"
        billed_pred = "UPPER(TRIM(COALESCE(BILLED_FLAG, ''))) = 'BILLED'" if "BILLED_FLAG" in cols else "1 = 0"
        paid_pred = "UPPER(TRIM(COALESCE(PAID_FLAG, ''))) = 'PAID'" if "PAID_FLAG" in cols else "1 = 0"

        def _sum_col(c: str) -> str:
            return f"COALESCE(SUM(TRY_CAST({_sql_quote_ident(c)} AS DOUBLE)), 0)" if c in cols else "0"

        row = con.execute(f"""
            SELECT
                COUNT(DISTINCT CASE WHEN {valid_pred} THEN {key_expr} END) AS tot_c,
                COUNT(DISTINCT CASE WHEN ({valid_pred}) AND ({billed_pred}) THEN {key_expr} END) AS b_c,
                {_sum_col('CONSUMPTION_CURR_MNTH')} AS sold_kwh,
                {_sum_col('CURRENT_ASSESSMENT')} AS ca_amt,
                {_sum_col('CA_EX_SUBS')} AS ca_ex_amt,
                COUNT(DISTINCT CASE WHEN ({valid_pred}) AND ({paid_pred}) THEN {key_expr} END) AS pay_cnt,
                {_sum_col('TOTAL_PAY_AMT')} AS pay_amt,
                {_sum_col('TOTAL_OUTSTANDING')} AS out_amt
            FROM _kpi_src
        """).fetchone()

        tot_c = int(row[0] or 0)
        b_c = int(row[1] or 0)
        unb_c = max(0, tot_c - b_c)
        b_ratio = (b_c / tot_c * 100.0) if tot_c > 0 else 0.0
        sold_kwh = float(row[2] or 0.0)
        return {
            "total_consumers": tot_c,
            "billed_consumers": b_c,
            "unbilled_consumers": unb_c,
            "billing_ratio": round(b_ratio, 2),
            "sold_units_kwh": round(sold_kwh, 2),
            "sold_units_mu": round(sold_kwh / 1e6, 4),
            "current_assessment": round(float(row[3] or 0.0), 2),
            "ca_ex_subs": round(float(row[4] or 0.0), 2),
            "payment_count": int(row[5] or 0),
            "payment_amount": round(float(row[6] or 0.0), 2),
            "total_outstanding": round(float(row[7] or 0.0), 2),
        }
    finally:
        con.close()


# ----------------- PROGRAMMATIC 1:1 PARITY VALIDATION (RULE #6) -----------------
def validate_count_parity(summary_count: int, detail_df: pd.DataFrame, label: str = "Active Scope") -> Dict[str, Any]:
    """
    Validates exact 1:1 parity between a summary KPI count and its corresponding detail dataset.
    For granular datasets, evaluates distinct composite key (DISCOM + ACCT_ID) and row count.
    For pre-aggregated summary datasets, compares SUM(total_consumers).
    """
    if detail_df is None or detail_df.empty:
        detail_count = 0
        row_count = 0
    elif is_summary_dataframe(detail_df):
        detail_count = int(round(pd.to_numeric(detail_df["total_consumers"], errors="coerce").fillna(0).sum()))
        row_count = len(detail_df)
    else:
        kpi_check = calculate_kpi_summary(detail_df)
        detail_count = kpi_check["total_consumers"]
        row_count = len(detail_df)

    is_ok = (int(summary_count) == int(detail_count))
    return {
        "ok": is_ok,
        "label": label,
        "summary_count": int(summary_count),
        "detail_count": int(detail_count),
        "detail_rows": int(row_count),
        "diff": int(summary_count) - int(detail_count),
    }


# ----------------- ADMINISTRATIVE HIERARCHY SUMMARY AGGREGATION -----------------
def _compute_admin_metrics(g: pd.DataFrame) -> Dict[str, Any]:
    """Helper computing metrics across a group via DuckDB-aligned rules."""
    if "total_consumers" in g.columns:
        tot_c = int(round(pd.to_numeric(g["total_consumers"], errors="coerce").fillna(0).sum()))
        b_c = int(round(pd.to_numeric(g["billed_consumers"], errors="coerce").fillna(0).sum())) if "billed_consumers" in g.columns else 0
        unb_c = max(0, tot_c - b_c)
        b_ratio = round(b_c / tot_c * 100.0, 1) if tot_c > 0 else 0.0
        sold_mu = round(float(pd.to_numeric(g["sold_units_kwh"], errors="coerce").fillna(0).sum()) / 1e6, 2) if "sold_units_kwh" in g.columns else 0.0
        ca_cr = round(float(pd.to_numeric(g["current_assessment"], errors="coerce").fillna(0).sum()) / 1e7, 2) if "current_assessment" in g.columns else 0.0
        ca_ex_subs_cr = round(float(pd.to_numeric(g["ca_ex_subs"], errors="coerce").fillna(0).sum()) / 1e7, 2) if "ca_ex_subs" in g.columns else 0.0
        pay_cnt = int(round(pd.to_numeric(g["payment_count"], errors="coerce").fillna(0).sum())) if "payment_count" in g.columns else 0
        pay_cr = round(float(pd.to_numeric(g["payment_amount"], errors="coerce").fillna(0).sum()) / 1e7, 2) if "payment_amount" in g.columns else 0.0
        out_cr = round(float(pd.to_numeric(g["total_outstanding"], errors="coerce").fillna(0).sum()) / 1e7, 2) if "total_outstanding" in g.columns else 0.0
    else:
        kpi_g = calculate_kpi_summary(g)
        tot_c = kpi_g["total_consumers"]
        b_c = kpi_g["billed_consumers"]
        unb_c = kpi_g["unbilled_consumers"]
        b_ratio = round(kpi_g["billing_ratio"], 1)
        sold_mu = round(kpi_g["sold_units_mu"], 2)
        ca_cr = round(kpi_g["current_assessment"] / 1e7, 2)
        ca_ex_subs_cr = round(kpi_g["ca_ex_subs"] / 1e7, 2)
        pay_cnt = kpi_g["payment_count"]
        pay_cr = round(kpi_g["payment_amount"] / 1e7, 2)
        out_cr = round(kpi_g["total_outstanding"] / 1e7, 2)

    return {
        "Total Consumers": tot_c,
        "Billed Consumers": b_c,
        "Unbilled Consumers": unb_c,
        "Billing %": b_ratio,
        "Sold Units (MU)": sold_mu,
        "Assessment (₹ Cr)": ca_cr,
        "CA Excl. Subsidy (₹ Cr)": ca_ex_subs_cr,
        "Paying Consumers": pay_cnt,
        "Realization (₹ Cr)": pay_cr,
        "Outstanding Dues (₹ Cr)": out_cr,
    }


def calculate_admin_hierarchy_summary(
    df: pd.DataFrame,
    group_col: str = "DISCOM",
    include_subtotals: bool = True,
) -> pd.DataFrame:
    """
    Computes summary metrics aggregated down to the administrative hierarchy level
    (DISCOM, ZONE_NAME, CIRCLE_NAME, or DIVISION_NAME), preserving upper-level hierarchy
    lineage and optionally interleaving Circle, Zone, and DISCOM subtotals + Grand Total.
    """
    if df is None or df.empty or group_col not in df.columns:
        return pd.DataFrame()

    if "total_consumers" in df.columns:
        valid = df.copy()
    else:
        valid = df[
            df["ACCT_ID"].notna()
            & (df["ACCT_ID"].astype(str).str.strip() != "")
            & (df["ACCT_ID"].astype(str).str.strip().str.upper() != "NAN")
        ].copy()
    if valid.empty:
        return pd.DataFrame()

    # Fill missing hierarchy labels cleanly for consistent grouping
    for h_col in HIERARCHY_LEVEL_CHAINS.get(group_col, [group_col]):
        if h_col in valid.columns:
            valid[h_col] = valid[h_col].fillna("Unmapped").astype(str).str.strip()
            valid.loc[valid[h_col] == "", h_col] = "Unmapped"

    records: List[Dict[str, Any]] = []
    chain = HIERARCHY_LEVEL_CHAINS.get(group_col, [group_col])
    active_chain = [col for col in chain if col in valid.columns]
    cols = set(valid.columns)

    # Single DuckDB SQL pass computes exact distinct/sum metrics at every hierarchy prefix
    # (avoids spawning one DuckDB connection per Circle/Zone/Division node!)
    con = create_duckdb_connection()
    prefix_metrics: Dict[Tuple[str, ...], Dict[str, Any]] = {}
    leaf_rows_by_prefix: Dict[Tuple[str, ...], List[str]] = {}
    try:
        con.register("_adm_src", valid)
        is_sum = "total_consumers" in cols

        def _agg_select() -> str:
            if is_sum:
                def _s(c: str) -> str:
                    return f"COALESCE(SUM(TRY_CAST({_sql_quote_ident(c)} AS DOUBLE)), 0)" if c in cols else "0"
                return (
                    f"{_s('total_consumers')} AS tot_c, "
                    f"{_s('billed_consumers')} AS b_c, "
                    f"{_s('sold_units_kwh')} AS sold_kwh, "
                    f"{_s('current_assessment')} AS ca_amt, "
                    f"{_s('ca_ex_subs')} AS ca_ex_amt, "
                    f"{_s('payment_count')} AS pay_cnt, "
                    f"{_s('payment_amount')} AS pay_amt, "
                    f"{_s('total_outstanding')} AS out_amt"
                )
            key_expr = "CONCAT_WS('|', UPPER(TRIM(CAST(DISCOM AS VARCHAR))), TRIM(CAST(ACCT_ID AS VARCHAR)))"
            b_pred = "UPPER(TRIM(COALESCE(BILLED_FLAG, ''))) = 'BILLED'" if "BILLED_FLAG" in cols else "1 = 0"
            p_pred = "UPPER(TRIM(COALESCE(PAID_FLAG, ''))) = 'PAID'" if "PAID_FLAG" in cols else "1 = 0"
            def _sc(c: str) -> str:
                return f"COALESCE(SUM(TRY_CAST({_sql_quote_ident(c)} AS DOUBLE)), 0)" if c in cols else "0"
            return (
                f"COUNT(DISTINCT {key_expr}) AS tot_c, "
                f"COUNT(DISTINCT CASE WHEN {b_pred} THEN {key_expr} END) AS b_c, "
                f"{_sc('CONSUMPTION_CURR_MNTH')} AS sold_kwh, "
                f"{_sc('CURRENT_ASSESSMENT')} AS ca_amt, "
                f"{_sc('CA_EX_SUBS')} AS ca_ex_amt, "
                f"COUNT(DISTINCT CASE WHEN {p_pred} THEN {key_expr} END) AS pay_cnt, "
                f"{_sc('TOTAL_PAY_AMT')} AS pay_amt, "
                f"{_sc('TOTAL_OUTSTANDING')} AS out_amt"
            )

        def _row_to_metrics(r: Tuple[Any, ...]) -> Dict[str, Any]:
            tot_c = int(round(r[0] or 0))
            b_c = int(round(r[1] or 0))
            unb_c = max(0, tot_c - b_c)
            b_ratio = round(b_c / tot_c * 100.0, 1) if tot_c > 0 else 0.0
            return {
                "Total Consumers": tot_c,
                "Billed Consumers": b_c,
                "Unbilled Consumers": unb_c,
                "Billing %": b_ratio,
                "Sold Units (MU)": round(float(r[2] or 0.0) / 1e6, 2),
                "Assessment (₹ Cr)": round(float(r[3] or 0.0) / 1e7, 2),
                "CA Excl. Subsidy (₹ Cr)": round(float(r[4] or 0.0) / 1e7, 2),
                "Paying Consumers": int(round(r[5] or 0)),
                "Realization (₹ Cr)": round(float(r[6] or 0.0) / 1e7, 2),
                "Outstanding Dues (₹ Cr)": round(float(r[7] or 0.0) / 1e7, 2),
            }

        # Aggregate leaf level + every parent rollup prefix (including Grand Total ()) in one connection
        levels_to_query = [active_chain[:d] for d in range(1, len(active_chain) + 1)] if include_subtotals else [active_chain]
        for lvl_cols in levels_to_query:
            grp_sql = ", ".join(_sql_quote_ident(c) for c in lvl_cols)
            q = f"SELECT {grp_sql}, {_agg_select()} FROM _adm_src GROUP BY {grp_sql} ORDER BY {grp_sql}"
            k_len = len(lvl_cols)
            for row in con.execute(q).fetchall():
                key_t = tuple(str(x) for x in row[:k_len])
                prefix_metrics[key_t] = _row_to_metrics(row[k_len:])
                if k_len > 0:
                    parent = key_t[:-1]
                    leaf_rows_by_prefix.setdefault(parent, []).append(key_t[-1])

        if include_subtotals:
            gt_row_data = con.execute(f"SELECT {_agg_select()} FROM _adm_src").fetchone()
            prefix_metrics[()] = _row_to_metrics(gt_row_data)
    finally:
        con.close()

    if not include_subtotals:
        for key_t in sorted(prefix_metrics.keys()):
            row_dict = {col: val for col, val in zip(active_chain, key_t)}
            row_dict.update(prefix_metrics[key_t])
            records.append(row_dict)
        return pd.DataFrame(records)

    def _emit(prefix: Tuple[str, ...]) -> None:
        depth = len(prefix)
        children = sorted(set(leaf_rows_by_prefix.get(prefix, [])))
        for child in children:
            cur = prefix + (child,)
            if depth == len(active_chain) - 1:
                row = {col: val for col, val in zip(active_chain, cur)}
                row.update(prefix_metrics[cur])
                records.append(row)
            else:
                _emit(cur)
                stars = "★" * (len(active_chain) - 1 - depth)
                sub_row = {active_chain[i]: cur[i] for i in range(depth)}
                sub_row[active_chain[depth]] = f"{stars} Subtotal ({child})"
                for cc in active_chain[depth + 1:]:
                    sub_row[cc] = "—"
                sub_row.update(prefix_metrics[cur])
                records.append(sub_row)

    _emit(())
    gt_stars = "★" * len(active_chain)
    gt_row: Dict[str, Any] = {active_chain[0]: f"{gt_stars} GRAND TOTAL"}
    for child_col in active_chain[1:]:
        gt_row[child_col] = "—"
    gt_row.update(prefix_metrics[()])
    records.append(gt_row)

    return pd.DataFrame(records)


# ----------------- HIGH-PERFORMANCE TIERED EXPORT ARCHITECTURE (RULE #13.9) -----------------
def decide_export_format(
    row_count: int,
    col_count: int,
    requested_format: str = "auto",
) -> Tuple[str, Optional[str]]:
    """
    Determines the optimal export format using practical row/cell thresholds:
    - AUTO_EXCEL_MAX_ROWS (default 100,000)
    - AUTO_EXCEL_MAX_CELLS (default 5,000,000)
    - EXCEL_MAX_DATA_ROWS (1,048,575)
    Returns (chosen_format, optional_notice).
    """
    req = (requested_format or "auto").strip().lower().lstrip(".")
    cell_count = int(row_count) * int(col_count)

    if req == "auto":
        if row_count > AUTO_EXCEL_MAX_ROWS or cell_count > AUTO_EXCEL_MAX_CELLS:
            notice = (
                f"[AUTO-FORMAT] Switching detailed list export to CSV "
                f"(rows={row_count:,}, cols={col_count:,}, cells={cell_count:,} exceeds "
                f"AUTO_EXCEL_MAX_ROWS={AUTO_EXCEL_MAX_ROWS:,} or AUTO_EXCEL_MAX_CELLS={AUTO_EXCEL_MAX_CELLS:,}). "
                f"Pass --format xlsx to force Excel (up to {EXCEL_MAX_DATA_ROWS:,} rows)."
            )
            return "csv", notice
        return "xlsx", None

    if req == "xlsx" and row_count > EXCEL_MAX_DATA_ROWS:
        notice = (
            f"[FORMAT OVERRIDE] Requested .xlsx exceeds Excel ceiling ({EXCEL_MAX_DATA_ROWS:,} rows); "
            f"falling back to .csv for {row_count:,} rows."
        )
        return "csv", notice

    if req in ("csv", "csv.gz", "xlsx"):
        return req, None
    raise ValueError(f"Unsupported export format: {requested_format!r}. Choose auto, xlsx, csv, or csv.gz.")


def _style_excel_worksheet(ws, df: pd.DataFrame, highlight_totals: bool = True) -> None:
    """Applies styled openpyxl formatting with Indian number formats to small/executive sheets."""
    ws.views.sheetView[0].showGridLines = True
    header_fill = PatternFill(start_color=EXCEL_THEME["header_fill"], end_color=EXCEL_THEME["header_fill"], fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color=EXCEL_THEME["header_font"])
    data_font = Font(name="Calibri", size=10)
    sub_fill = PatternFill(start_color=EXCEL_THEME["subtotal_fill"], end_color=EXCEL_THEME["subtotal_fill"], fill_type="solid")
    sub_font = Font(name="Calibri", size=10, bold=True, color=EXCEL_THEME["subtotal_font"])
    gt_fill = PatternFill(start_color=EXCEL_THEME["grand_total_fill"], end_color=EXCEL_THEME["grand_total_fill"], fill_type="solid")
    gt_font = Font(name="Calibri", size=10, bold=True, color=EXCEL_THEME["grand_total_font"])
    thin_border = Border(
        left=Side(style="thin", color=EXCEL_THEME["border_color"]),
        right=Side(style="thin", color=EXCEL_THEME["border_color"]),
        top=Side(style="thin", color=EXCEL_THEME["border_color"]),
        bottom=Side(style="thin", color=EXCEL_THEME["border_color"]),
    )
    center_align = Alignment(horizontal="center", vertical="center")
    left_align = Alignment(horizontal="left", vertical="center")
    right_align = Alignment(horizontal="right", vertical="center")

    cols = [sanitize_excel_value(str(c)) for c in df.columns]
    ws.append(cols)
    for col_idx in range(1, len(cols) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center_align
        cell.border = thin_border

    for row_idx, row_data in enumerate(df.itertuples(index=False), start=2):
        clean_row = [sanitize_excel_value(None if pd.isna(v) else v) for v in row_data]
        ws.append(clean_row)
        is_grand_total = False
        is_subtotal_row = False
        if highlight_totals:
            first_vals = [str(v) for v in clean_row[:4] if v is not None]
            is_grand_total = any("GRAND TOTAL" in s or "TOTAL / ACTIVE SCOPE" in s for s in first_vals)
            is_subtotal_row = (not is_grand_total) and any("Subtotal" in s for s in first_vals)

        for col_idx, val in enumerate(clean_row, start=1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = thin_border
            if is_grand_total:
                cell.fill = gt_fill
                cell.font = gt_font
            elif is_subtotal_row:
                cell.fill = sub_fill
                cell.font = sub_font
            else:
                cell.font = data_font

            if isinstance(val, (int, np.integer)) and not isinstance(val, bool):
                cell.alignment = right_align
                cell.number_format = EXCEL_INT_FORMAT
            elif isinstance(val, (float, np.floating)):
                cell.alignment = right_align
                cell.number_format = EXCEL_FLOAT_FORMAT
            else:
                cell.alignment = left_align

    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = max((len(str(cell.value or "")) for cell in col[:100]), default=10)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 45)


def export_excel_streaming_from_cursor(
    cursor: duckdb.DuckDBPyConnection,
    out_path: Optional[str],
    sheet_name: str = "Consumer Details",
    batch_size: Optional[int] = None,
    progress_callback: Optional[Callable[[int], None]] = None,
) -> Tuple[int, Optional[bytes]]:
    """
    Streams rows directly from a DuckDB query cursor into openpyxl write_only=True workbook.
    Header styling only, illegal XML control character sanitization, zero Pandas DOM overhead.
    Returns (exported_row_count, bytes_if_in_memory).
    """
    b_size = int(batch_size or EXPORT_STREAM_BATCH_SIZE)
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet(title=sanitize_sheet_name(sheet_name))
    cols = [sanitize_excel_value(desc[0]) for desc in (cursor.description or [])]
    header_fill = PatternFill(start_color=EXCEL_THEME["header_fill"], end_color=EXCEL_THEME["header_fill"], fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color=EXCEL_THEME["header_font"])
    header_cells = []
    for col_name in cols:
        c = openpyxl.cell.WriteOnlyCell(ws, value=col_name)
        c.fill = header_fill
        c.font = header_font
        header_cells.append(c)
    ws.append(header_cells)

    exported_rows = 0
    while True:
        batch = cursor.fetchmany(b_size)
        if not batch:
            break
        for tup in batch:
            ws.append([sanitize_excel_value(v) for v in tup])
        exported_rows += len(batch)
        if progress_callback:
            progress_callback(exported_rows)

    if out_path:
        os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
        wb.save(out_path)
        return exported_rows, None

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return exported_rows, buf.getvalue()


def generate_excel_export(
    df: pd.DataFrame,
    title: str = "Open_Access_Consumers_Analysis",
    sheet_name: Optional[str] = None,
    highlight_totals: bool = True,
) -> bytes:
    """
    Tiered Excel (.xlsx) generator (Rule #13.9):
    - <= STYLED_EXCEL_MAX_ROWS: styled openpyxl workbook with Indian number formats & subtotal shading.
    - > STYLED_EXCEL_MAX_ROWS: streaming write_only=True export directly from DuckDB cursor.
    """
    target_sheet = sanitize_sheet_name(sheet_name or title or "Consumer Details")
    if df is None:
        df = pd.DataFrame()

    if len(df) > STYLED_EXCEL_MAX_ROWS:
        con = create_duckdb_connection()
        try:
            con.register("_stream_df", df)
            cur = con.execute("SELECT * FROM _stream_df")
            _, payload = export_excel_streaming_from_cursor(cur, out_path=None, sheet_name=target_sheet)
            return payload or b""
        finally:
            con.close()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = target_sheet
    _style_excel_worksheet(ws, df, highlight_totals=highlight_totals)
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()


def export_csv_duckdb(
    df: pd.DataFrame,
    out_path: Optional[str] = None,
    gzip_compress: bool = False,
) -> Tuple[int, Optional[bytes]]:
    """
    Exports a DataFrame to CSV / CSV.GZ via multi-threaded native DuckDB COPY (Rule #13.9 & #14).
    Returns (row_count, bytes_if_in_memory).
    """
    if df is None:
        df = pd.DataFrame()
    if out_path:
        os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
        norm_path = out_path.replace("\\", "/")
        comp_clause = ", COMPRESSION GZIP" if gzip_compress else ""
        con = create_duckdb_connection()
        try:
            con.register("_csv_df", df)
            con.execute(
                f"COPY (SELECT * FROM _csv_df) TO {_sql_escape_literal(norm_path)} "
                f"(FORMAT CSV, HEADER true{comp_clause})"
            )
            cnt = int(con.execute("SELECT COUNT(*) FROM _csv_df").fetchone()[0])
            return cnt, None
        finally:
            con.close()

    # In-memory bytes via temporary file using DuckDB COPY when large, or fast UTF-8 buffer
    import tempfile
    suffix = ".csv.gz" if gzip_compress else ".csv"
    with tempfile.NamedTemporaryFile(suffix=suffix, delete=False) as tf:
        tmp_path = tf.name
    try:
        cnt, _ = export_csv_duckdb(df, out_path=tmp_path, gzip_compress=gzip_compress)
        with open(tmp_path, "rb") as fh:
            return cnt, fh.read()
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass


def export_parquet_query_to_file(
    parquet_path: str,
    out_path: str,
    where_sql: str = "",
    params: Optional[List[Any]] = None,
    select_cols: Optional[List[str]] = None,
    export_format: str = "auto",
    sheet_name: str = "Details",
    highlight_totals: bool = False,
    progress_callback: Optional[Callable[[int], None]] = None,
) -> Dict[str, Any]:
    """
    Exports a filtered DuckDB query directly from Parquet to disk with:
    - Auto-format threshold selection (Rule #13.9)
    - Native multi-threaded DuckDB COPY for .csv / .csv.gz
    - Tiered styled vs streaming write_only=True for .xlsx
    - Programmatic SQL COUNT(*) 1:1 parity check ([PARITY OK] / [PARITY MISMATCH])
    - Elapsed export timing transparency
    """
    t0 = time.perf_counter()
    norm_pq = parquet_path.replace("\\", "/")
    bound = list(params or [])
    col_sql = ", ".join(_sql_quote_ident(c) for c in select_cols) if select_cols else "*"
    sql_body = f"SELECT {col_sql} FROM read_parquet({_sql_escape_literal(norm_pq)}) {where_sql}"

    con = create_duckdb_connection()
    try:
        expected_rows = int(
            con.execute(
                f"SELECT COUNT(*) FROM read_parquet({_sql_escape_literal(norm_pq)}) {where_sql}",
                bound,
            ).fetchone()[0]
        )
        col_count = len(select_cols) if select_cols else len(
            con.execute(f"DESCRIBE {sql_body} LIMIT 0", bound).df()
        )
        chosen_fmt, notice = decide_export_format(expected_rows, col_count, export_format)

        # Ensure output filename extension matches chosen format
        base, _ext = os.path.splitext(out_path)
        if base.endswith(".csv") and _ext == ".gz":
            base = base[:-4]
        final_path = f"{base}.{chosen_fmt}"
        os.makedirs(os.path.dirname(os.path.abspath(final_path)), exist_ok=True)
        norm_out = final_path.replace("\\", "/")

        if chosen_fmt in ("csv", "csv.gz"):
            comp_clause = ", COMPRESSION GZIP" if chosen_fmt == "csv.gz" else ""
            raw_sql = _escape_sql_params_single_pass(sql_body, bound)
            try:
                con.execute(
                    f"COPY ({raw_sql}) TO {_sql_escape_literal(norm_out)} "
                    f"(FORMAT CSV, HEADER true{comp_clause})"
                )
                exported_rows = int(
                    con.execute(
                        f"SELECT COUNT(*) FROM read_csv_auto({_sql_escape_literal(norm_out)}, all_varchar=true)"
                    ).fetchone()[0]
                )
            except Exception as copy_err:
                print(f"DuckDB COPY fallback triggered ({copy_err}); streaming via cursor.")
                df_fb = con.execute(sql_body, bound).df()
                exported_rows, _ = export_csv_duckdb(df_fb, out_path=final_path, gzip_compress=(chosen_fmt == "csv.gz"))
        else:
            if expected_rows <= STYLED_EXCEL_MAX_ROWS:
                df_out = con.execute(sql_body, bound).df()
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = sanitize_sheet_name(sheet_name)
                _style_excel_worksheet(ws, df_out, highlight_totals=highlight_totals)
                wb.save(final_path)
                exported_rows = len(df_out)
            else:
                cur = con.execute(sql_body, bound)
                exported_rows, _ = export_excel_streaming_from_cursor(
                    cur,
                    out_path=final_path,
                    sheet_name=sheet_name,
                    progress_callback=progress_callback,
                )
    finally:
        con.close()

    elapsed = time.perf_counter() - t0
    parity_ok = (exported_rows == expected_rows)
    return {
        "path": final_path,
        "format": chosen_fmt,
        "notice": notice,
        "expected_rows": expected_rows,
        "exported_rows": exported_rows,
        "col_count": col_count,
        "parity_ok": parity_ok,
        "elapsed_s": round(elapsed, 3),
    }
