r"""
Automated Compliance & Regression Test Suite (Universal Agent Rules #10).
Validates Rules #4, #6, #7, #8, #9, #12, #13, and #14 across core modules and standalone script.
Run via:
    python -m unittest discover -s tests -v
"""

import os
import subprocess
import sys
import tempfile
import unittest

import openpyxl
import pandas as pd

PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

from config import (
    AUTO_EXCEL_MAX_CELLS,
    AUTO_EXCEL_MAX_ROWS,
    FILTER_DEFINITIONS,
    STYLED_EXCEL_MAX_ROWS,
)
from duckdb_oa_engine import (
    build_billed_flag_sql,
    calculate_admin_hierarchy_summary,
    calculate_kpi_summary,
    compute_omnidirectional_options_duckdb,
    create_duckdb_connection,
    decide_export_format,
    export_csv_duckdb,
    export_parquet_query_to_file,
    filter_dataframe_duckdb,
    generate_excel_export,
    sanitize_excel_value,
    validate_count_parity,
    write_dataframe_to_parquet_duckdb,
)
from open_access_schema import (
    convert_load_kw_and_range,
    derive_billed_flag,
    derive_composite_consumer_key,
    derive_oa_config,
    derive_paid_flag,
    derive_smart_meter_flag,
    derive_tariff_category,
    format_currency_dual,
    format_in,
)


class TestSchemaAndFormatting(unittest.TestCase):
    def test_indian_number_formatting_rule8(self):
        self.assertEqual(format_in(0), "0")
        self.assertEqual(format_in(999), "999")
        self.assertEqual(format_in(1000), "1,000")
        self.assertEqual(format_in(10000), "10,000")
        self.assertEqual(format_in(100000), "1,00,000")
        self.assertEqual(format_in(1000000), "10,00,000")
        self.assertEqual(format_in(100000000), "10,00,00,000")
        self.assertEqual(format_in(-123456.78, decimals=2, prefix="₹ "), "-₹ 1,23,456.78")
        self.assertEqual(format_in(None), "-")
        self.assertEqual(format_in(float("nan")), "-")
        self.assertEqual(format_in(float("inf")), "-")
        self.assertEqual(format_in(True), "-")

    def test_currency_dual_indian_crores(self):
        self.assertIn("1,571.12 Cr", format_currency_dual(15711160000.0))
        self.assertEqual(format_currency_dual(50000), "₹ 50,000.00")

    def test_composite_key_discom_acct_id(self):
        self.assertEqual(derive_composite_consumer_key("mvvnl", "12345"), "MVVNL_12345")
        self.assertEqual(derive_composite_consumer_key("PVVNL", "12345"), "PVVNL_12345")
        self.assertEqual(derive_composite_consumer_key("MVVNL", ""), "")
        self.assertEqual(derive_composite_consumer_key("MVVNL", None), "")
        self.assertEqual(derive_composite_consumer_key("MVVNL", "NAN"), "")

    def test_derived_flags_and_edge_cases(self):
        self.assertEqual(derive_billed_flag("21-OCT-2026", "10", "2026"), "Billed")
        self.assertEqual(derive_billed_flag("05-OCT-26", "10", "2026"), "Billed")
        self.assertEqual(derive_billed_flag("2026-10-15", "10", "2026"), "Billed")
        self.assertEqual(derive_billed_flag("15/10/2026", "10", "2026"), "Billed")
        self.assertEqual(derive_billed_flag("19-AUG-2026", "10", "2026"), "Unbilled")
        self.assertEqual(derive_billed_flag(None, "10", "2026"), "Unbilled")

        self.assertEqual(derive_paid_flag(1.0), "Paid")
        self.assertEqual(derive_paid_flag(0.0), "Unpaid")
        self.assertEqual(derive_paid_flag(None), "Unpaid")

        # Precedence rule: LMV-10 / LMV-11 before LMV-1
        self.assertEqual(derive_tariff_category("100"), "LMV-10")
        self.assertEqual(derive_tariff_category("110"), "LMV-11")
        self.assertEqual(derive_tariff_category("10"), "LMV-1")
        self.assertEqual(derive_tariff_category("H2A"), "HV-2")
        self.assertEqual(derive_tariff_category("XYZ"), "Unknown")

        self.assertEqual(derive_oa_config("OA-HTNEW-TOD"), "YES")
        self.assertEqual(derive_oa_config("STANDARD"), "NO")
        self.assertEqual(derive_smart_meter_flag("MDAS01"), "YES")
        self.assertEqual(derive_smart_meter_flag("MV01"), "NO")

        # Ceiling load conversion rules
        self.assertEqual(convert_load_kw_and_range(5.2, "KVA"), (6, "5-9 KW"))
        self.assertEqual(convert_load_kw_and_range(10.5, "BHP"), (9, "5-9 KW"))
        self.assertEqual(convert_load_kw_and_range(0, "KW"), (None, "Unknown/Invalid"))
        self.assertEqual(convert_load_kw_and_range(10, ""), (None, "Unknown/Invalid"))


class TestDuckDBEngineAndParity(unittest.TestCase):
    def setUp(self):
        # Test dataframe with deliberately identical ACCT_ID across two DISCOMs
        self.sample_df = pd.DataFrame([
            {
                "DISCOM": "MVVNL", "ZONE_NAME": "AYODHYA", "CIRCLE_NAME": "EDC AYODHYA",
                "DIVISION_NAME": "EDD AYODHYA", "ACCT_ID": "1001", "OPR_FLG": "Y",
                "TARIFF_CATEGORY": "HV-2", "BILLED_FLAG": "Billed", "PAID_FLAG": "Paid",
                "OA_CONFIG": "YES", "SMART_METER_FLAG": "NO", "LOAD_RANGE": "Above 50 KW",
                "CONSUMPTION_CURR_MNTH": 1_000_000.0, "CURRENT_ASSESSMENT": 5_000_000.0,
                "CA_EX_SUBS": 4_500_000.0, "TOTAL_PAY_AMT": 5_000_000.0, "TOTAL_OUTSTANDING": 0.0,
            },
            {
                "DISCOM": "PVVNL", "ZONE_NAME": "NOIDA", "CIRCLE_NAME": "EDC NOIDA",
                "DIVISION_NAME": "EDD NOIDA", "ACCT_ID": "1001", "OPR_FLG": "Y",
                "TARIFF_CATEGORY": "HV-1", "BILLED_FLAG": "Unbilled", "PAID_FLAG": "Unpaid",
                "OA_CONFIG": "YES", "SMART_METER_FLAG": "YES", "LOAD_RANGE": "25-50 KW",
                "CONSUMPTION_CURR_MNTH": 500_000.0, "CURRENT_ASSESSMENT": 2_000_000.0,
                "CA_EX_SUBS": 1_800_000.0, "TOTAL_PAY_AMT": 0.0, "TOTAL_OUTSTANDING": 2_000_000.0,
            },
            {
                "DISCOM": "MVVNL", "ZONE_NAME": "LUCKNOW", "CIRCLE_NAME": "EDC LKO",
                "DIVISION_NAME": "EDD LKO", "ACCT_ID": "2002", "OPR_FLG": "N",
                "TARIFF_CATEGORY": "HV-2", "BILLED_FLAG": "Unbilled", "PAID_FLAG": "Unpaid",
                "OA_CONFIG": "YES", "SMART_METER_FLAG": "NO", "LOAD_RANGE": "Above 50 KW",
                "CONSUMPTION_CURR_MNTH": 0.0, "CURRENT_ASSESSMENT": 0.0,
                "CA_EX_SUBS": 0.0, "TOTAL_PAY_AMT": 0.0, "TOTAL_OUTSTANDING": 100_000.0,
            },
        ])

    def test_empty_dataset_boundary(self):
        empty = pd.DataFrame()
        kpi = calculate_kpi_summary(empty)
        self.assertEqual(kpi["total_consumers"], 0)
        self.assertTrue(calculate_admin_hierarchy_summary(empty, "DISCOM").empty)
        self.assertTrue(validate_count_parity(0, empty)["ok"])

    def test_distinct_discom_plus_acct_id(self):
        kpi = calculate_kpi_summary(self.sample_df)
        self.assertEqual(kpi["total_consumers"], 3)
        self.assertEqual(kpi["billed_consumers"], 1)
        self.assertEqual(kpi["unbilled_consumers"], 2)
        self.assertEqual(kpi["payment_count"], 1)
        self.assertTrue(validate_count_parity(kpi["total_consumers"], self.sample_df)["ok"])

    def test_omnidirectional_cascading_rule7_rule12(self):
        specs = [s for s in FILTER_DEFINITIONS if s["column"] in self.sample_df.columns]
        col_map = {s["key"]: s["column"] for s in specs}

        # Selecting EDD AYODHYA narrows upstream Circle/Zone/DISCOM AND attributes
        opts = compute_omnidirectional_options_duckdb(
            self.sample_df, specs, {"af_division": ["EDD AYODHYA"]}
        )
        self.assertEqual(opts["af_circle"], ["EDC AYODHYA"])
        self.assertEqual(opts["af_zone"], ["AYODHYA"])
        self.assertEqual(opts["af_discom"], ["MVVNL"])
        self.assertEqual(opts["af_tariff"], ["HV-2"])
        # Independent exclusion: division dropdown still offers all divisions
        self.assertEqual(sorted(opts["af_division"]), ["EDD AYODHYA", "EDD LKO", "EDD NOIDA"])

        # Attribute -> Admin cascading: selecting HV-1 isolates strictly to PVVNL/NOIDA
        opts2 = compute_omnidirectional_options_duckdb(
            self.sample_df, specs, {"af_tariff": ["HV-1"]}
        )
        self.assertEqual(opts2["af_discom"], ["PVVNL"])
        self.assertEqual(opts2["af_division"], ["EDD NOIDA"])

        # DuckDB filter execution
        filtered = filter_dataframe_duckdb(self.sample_df, {"af_division": ["EDD AYODHYA"]}, column_map=col_map)
        self.assertEqual(len(filtered), 1)
        self.assertEqual(filtered.iloc[0]["DISCOM"], "MVVNL")

    def test_subtotals_and_grand_total_parity(self):
        kpi = calculate_kpi_summary(self.sample_df)
        for level in ("DISCOM", "ZONE_NAME", "CIRCLE_NAME", "DIVISION_NAME"):
            sdf = calculate_admin_hierarchy_summary(self.sample_df, group_col=level, include_subtotals=True)
            self.assertFalse(sdf.empty)
            self.assertIn("GRAND TOTAL", str(sdf.iloc[-1]["DISCOM"]))
            self.assertEqual(int(sdf.iloc[-1]["Total Consumers"]), kpi["total_consumers"])

    def test_billed_flag_sql_matches_all_uppcl_formats(self):
        con = create_duckdb_connection()
        try:
            expr = build_billed_flag_sql("dt", "10", "2026")
            df_dates = pd.DataFrame({"dt": ["21-OCT-2026", "05-OCT-26", "2026-10-01", "15/10/2026", "19-AUG-2026", None, ""]})
            con.register("t", df_dates)
            res = con.execute(f"SELECT dt, CASE WHEN {expr} THEN 1 ELSE 0 END AS b FROM t").fetchall()
            self.assertEqual([r[1] for r in res], [1, 1, 1, 1, 0, 0, 0])
        finally:
            con.close()

    def test_export_auto_format_thresholds_and_xml_sanitization(self):
        self.assertEqual(decide_export_format(100, 10, "auto")[0], "xlsx")
        self.assertEqual(decide_export_format(AUTO_EXCEL_MAX_ROWS + 1, 10, "auto")[0], "csv")
        self.assertEqual(decide_export_format(50_000, 120, "auto")[0], "csv")  # > AUTO_EXCEL_MAX_CELLS
        self.assertEqual(decide_export_format(50_000, 120, "xlsx")[0], "xlsx")
        self.assertEqual(sanitize_excel_value("ABC\x00\x07DEF"), "ABCDEF")

    def test_tiered_excel_and_duckdb_csv_exports(self):
        dirty = self.sample_df.copy()
        dirty.loc[0, "DIVISION_NAME"] = "EDD\x00AYODHYA"
        xlsx_bytes = generate_excel_export(dirty, title="TestSheet")
        self.assertGreater(len(xlsx_bytes), 0)

        with tempfile.TemporaryDirectory() as tmp:
            csv_path = os.path.join(tmp, "out.csv")
            rows, _ = export_csv_duckdb(self.sample_df, out_path=csv_path)
            self.assertEqual(rows, 3)
            self.assertTrue(os.path.exists(csv_path))

            pq_path = os.path.join(tmp, "src.parquet")
            write_dataframe_to_parquet_duckdb(dirty, pq_path)
            res_csv = export_parquet_query_to_file(
                pq_path, os.path.join(tmp, "exp_csv"), export_format="csv"
            )
            self.assertTrue(res_csv["parity_ok"])
            self.assertEqual(res_csv["exported_rows"], 3)

            res_gz = export_parquet_query_to_file(
                pq_path, os.path.join(tmp, "exp_gz"), export_format="csv.gz"
            )
            self.assertTrue(res_gz["parity_ok"])
            self.assertTrue(res_gz["path"].endswith(".csv.gz"))

            res_xlsx = export_parquet_query_to_file(
                pq_path, os.path.join(tmp, "exp_xlsx"), export_format="xlsx", sheet_name="MyDetails"
            )
            self.assertTrue(res_xlsx["parity_ok"])
            wb = openpyxl.load_workbook(res_xlsx["path"])
            self.assertEqual(wb.sheetnames, ["MyDetails"])
            wb.close()


class TestStandaloneScriptAndRealCache(unittest.TestCase):
    def test_no_hardcoded_default_master_dir(self):
        # Without env override, config.DEFAULT_MASTER_DATA_DIR is empty so user is prompted
        if "OA_MASTER_DATA_DIR" not in os.environ:
            from config import DEFAULT_MASTER_DATA_DIR
            self.assertEqual(DEFAULT_MASTER_DATA_DIR, "")

    def test_standalone_prompts_and_cancels_cleanly(self):
        script = os.path.join(PROJECT_ROOT, "open_access_analysis_standalone.py")
        env = dict(os.environ)
        env.pop("OA_MASTER_DATA_DIR", None)
        proc = subprocess.run(
            [sys.executable, script, "--no-gui"],
            input="q\n",
            capture_output=True,
            text=True,
            env=env,
            timeout=30,
        )
        self.assertEqual(proc.returncode, 0, msg=proc.stderr + "\n" + proc.stdout)
        self.assertIn("Enter Master Data folder path", proc.stdout)
        self.assertIn("[CANCELLED]", proc.stdout)

    def test_whitespace_trim_and_null_safety_in_duckdb_filter(self):
        df_ws = pd.DataFrame([
            {"DISCOM": "MVVNL", "OPR_FLG": "Y", "METER_READ_REMARK": "OK ", "CMPRESYS_CODE": None},
            {"DISCOM": "MVVNL", "OPR_FLG": "Y", "METER_READ_REMARK": " BR", "CMPRESYS_CODE": "MV01 "},
            {"DISCOM": "PVVNL", "OPR_FLG": "N", "METER_READ_REMARK": "ADF", "CMPRESYS_CODE": "PV01"},
        ])
        out = filter_dataframe_duckdb(
            df_ws,
            {"OPR_FLG": ["Y"], "METER_READ_REMARK": ["OK", "BR"]},
        )
        self.assertEqual(len(out), 2)
        out_cm = filter_dataframe_duckdb(df_ws, {"CMPRESYS_CODE": ["MV01"]})
        self.assertEqual(len(out_cm), 1)
        # Unfiltered None selection preserves NULL rows
        out_all = filter_dataframe_duckdb(df_ws, {"OPR_FLG": ["Y"], "CMPRESYS_CODE": None})
        self.assertEqual(len(out_all), 2)

    def test_real_oa_parquet_parity_and_standalone_cli(self):
        pq = os.path.join(PROJECT_ROOT, "data_cache", "102026_oa_dataset.parquet")
        if not os.path.exists(pq):
            self.skipTest("102026_oa_dataset.parquet not present")
        with tempfile.TemporaryDirectory() as tmp:
            script = os.path.join(PROJECT_ROOT, "open_access_analysis_standalone.py")
            # Default run applies Option B (OPR_FLG=Y) matching dashboard (526 consumers for 102026)
            proc = subprocess.run(
                [
                    sys.executable, script,
                    "--parquet", pq,
                    "--mode", "oa",
                    "--admin-level", "circle",
                    "--format", "auto",
                    "--output-dir", tmp,
                ],
                capture_output=True,
                text=True,
                timeout=60,
            )
            self.assertEqual(proc.returncode, 0, msg=proc.stderr + "\n" + proc.stdout)
            self.assertIn("[DEFAULT FILTER] OPR_FLG=Y", proc.stdout)
            self.assertIn("526/526 rows", proc.stdout)
            self.assertIn("[PARITY OK]", proc.stdout)
            files = os.listdir(tmp)
            self.assertTrue(any(f.startswith("OA_Summary_") and f.endswith(".xlsx") for f in files))
            self.assertTrue(any(f.startswith("OA_Detail_List_") and f.endswith(".xlsx") for f in files))

        # Verify --opr-flag ALL overrides default and returns all 534 rows
        with tempfile.TemporaryDirectory() as tmp_all:
            proc_all = subprocess.run(
                [
                    sys.executable, script,
                    "--parquet", pq,
                    "--mode", "oa",
                    "--opr-flag", "ALL",
                    "--format", "csv",
                    "--output-dir", tmp_all,
                ],
                capture_output=True,
                text=True,
                timeout=60,
            )
            self.assertEqual(proc_all.returncode, 0, msg=proc_all.stderr + "\n" + proc_all.stdout)
            self.assertIn("534/534 rows", proc_all.stdout)
            self.assertIn("[PARITY OK]", proc_all.stdout)

    def test_real_112026_trim_regression_parity(self):
        pq = os.path.join(PROJECT_ROOT, "data_cache", "112026_oa_dataset.parquet")
        if not os.path.exists(pq):
            self.skipTest("112026_oa_dataset.parquet not present")
        from duckdb_oa_engine import read_parquet_duckdb
        df = read_parquet_duckdb(pq)
        out = filter_dataframe_duckdb(
            df,
            {"OPR_FLG": ["Y"], "METER_READ_REMARK": ["A", "BR", "OK", "RDF"]},
        )
        # Previously collapsed to 81 due to trailing spaces; must preserve all 538 active rows!
        self.assertEqual(len(out), 538)
        self.assertEqual(calculate_kpi_summary(out)["billed_consumers"], 458)


class TestRules1412And15(unittest.TestCase):
    def test_host_aware_duckdb_resource_sizing_and_overrides(self):
        from config import compute_duckdb_resource_limits, detect_host_resources
        host = detect_host_resources()
        self.assertGreaterEqual(host["cpu_cores"], 1)
        self.assertGreater(host["total_ram_bytes"], 0)
        self.assertGreater(host["avail_ram_bytes"], 0)
        self.assertGreater(host["free_disk_bytes"], 0)

        with tempfile.TemporaryDirectory() as tmp:
            limits = compute_duckdb_resource_limits(
                threads_override=2,
                memory_limit_override="1GiB",
                temp_dir_override=tmp,
                max_temp_size_override="2GiB",
            )
            self.assertEqual(limits["threads"], 2)
            self.assertEqual(limits["memory_limit"], "1GiB")
            self.assertEqual(limits["temp_directory"], tmp)
            self.assertEqual(limits["max_temp_directory_size"], "2GiB")
            self.assertFalse(limits["enable_external_file_cache"])

            con = create_duckdb_connection(
                threads=2, memory_limit="1GiB", temp_dir=tmp, max_temp_size="2GiB"
            )
            try:
                ext_cache = con.execute("SELECT current_setting('enable_external_file_cache')").fetchone()[0]
                pres_order = con.execute("SELECT current_setting('preserve_insertion_order')").fetchone()[0]
                self.assertFalse(bool(ext_cache))
                self.assertFalse(bool(pres_order))
            finally:
                con.close()

    def test_single_pass_vs_batched_aggregation_parity(self):
        from duckdb_oa_engine import aggregate_files_batched_duckdb
        import gzip
        with tempfile.TemporaryDirectory() as tmp:
            file_rows = []
            for idx in range(3):
                p = os.path.join(tmp, f"DIV30000{idx+1}_OCT_2026.csv.gz")
                rows = [
                    "DIV_CODE,LAST_BILL_DATE,CONSUMPTION_CURR_MNTH,CURRENT_ASSESSMENT,CA_EX_SUBS,TOTAL_PAY_AMT,TOTAL_OUTSTANDING,MTR_CONFIG_TY_CD,CMPRESYS_CODE",
                    f"DIV300001,15-OCT-2026,{100*(idx+1)},{500*(idx+1)},{450*(idx+1)},{200*(idx+1)},{50*(idx+1)},OA-HTNEW-TOD,MD01",
                    f"DIV300002,10-AUG-2026,{50*(idx+1)},{300*(idx+1)},{280*(idx+1)},0,{300*(idx+1)},STANDARD,MV01",
                ]
                with gzip.open(p, "wt", encoding="utf-8") as gz:
                    gz.write("\n".join(rows) + "\n")
                file_rows.append({"filepath": p.replace("\\", "/"), "size_bytes": os.path.getsize(p)})

            single = aggregate_files_batched_duckdb(file_rows, "10", "2026", discom="MVVNL", max_files_per_batch=10)
            batched = aggregate_files_batched_duckdb(file_rows, "10", "2026", discom="MVVNL", max_files_per_batch=1)
            pd.testing.assert_frame_equal(
                single.sort_values("DIV_CODE").reset_index(drop=True),
                batched.sort_values("DIV_CODE").reset_index(drop=True),
            )
            self.assertEqual(int(batched["total_consumers"].sum()), 6)
            self.assertEqual(int(batched["billed_consumers"].sum()), 3)
            self.assertEqual(int(batched["oa_consumers"].sum()), 3)
            self.assertEqual(int(batched["smart_meter_consumers"].sum()), 3)

    def test_no_hardcoded_default_mapping_path_and_import_inspectors(self):
        from duckdb_oa_engine import inspect_import_folder, inspect_mapping_file
        if "OA_DIVISION_MAPPING_PATH" not in os.environ:
            from config import DEFAULT_MAPPING_PATH
            self.assertEqual(DEFAULT_MAPPING_PATH, "")
        self.assertFalse(inspect_import_folder("")["ok"])
        self.assertFalse(inspect_mapping_file("")["ok"])
        with tempfile.TemporaryDirectory() as tmp:
            bad_ext = os.path.join(tmp, "notes.txt")
            with open(bad_ext, "w", encoding="utf-8") as fh:
                fh.write("x")
            self.assertFalse(inspect_mapping_file(bad_ext)["ok"])

    def test_standalone_prompts_mapping_and_prints_duckdb_limits(self):
        script = os.path.join(PROJECT_ROOT, "open_access_analysis_standalone.py")
        env = dict(os.environ)
        env.pop("OA_MASTER_DATA_DIR", None)
        env.pop("OA_DIVISION_MAPPING_PATH", None)
        with tempfile.TemporaryDirectory() as tmp:
            # Valid data dir supplied, missing mapping file -> must prompt and cancel cleanly on 'q'
            proc = subprocess.run(
                [sys.executable, script, "--no-gui", "--data-dir", tmp],
                input="q\n",
                capture_output=True,
                text=True,
                env=env,
                timeout=30,
            )
            self.assertEqual(proc.returncode, 0, msg=proc.stderr + "\n" + proc.stdout)
            self.assertIn("Enter Division Mapping Excel path", proc.stdout)
            self.assertIn("[CANCELLED]", proc.stdout)

        pq = os.path.join(PROJECT_ROOT, "data_cache", "102026_oa_dataset.parquet")
        if os.path.exists(pq):
            with tempfile.TemporaryDirectory() as tmp_out:
                proc2 = subprocess.run(
                    [
                        sys.executable, script,
                        "--parquet", pq, "--mode", "oa",
                        "--duckdb-threads", "2", "--duckdb-memory-limit", "1GiB",
                        "--format", "csv", "--output-dir", tmp_out,
                    ],
                    capture_output=True,
                    text=True,
                    env=env,
                    timeout=60,
                )
                self.assertEqual(proc2.returncode, 0, msg=proc2.stderr + "\n" + proc2.stdout)
                self.assertIn("DuckDB Limits: RAM=1GiB | Threads=2", proc2.stdout)
                self.assertIn("ExtCache=OFF", proc2.stdout)
                self.assertIn("Audit Info", proc2.stdout)
                self.assertIn("[PARITY OK]", proc2.stdout)


if __name__ == "__main__":
    unittest.main()
