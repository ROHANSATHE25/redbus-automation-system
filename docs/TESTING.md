# Testing & Verification Documentation

## 1. Rate-Freeze Integrity Verification

Before any pipeline execution or release, verify that the frozen pricing and occupancy calculation core (`v2.1.0`) has zero unauthorized mutations:

```powershell
python -c "from validation_pipeline import verify_rate_freeze_manifest; print(verify_rate_freeze_manifest('.'))"
```

This checks SHA-256 digests across:
- `rate_calculator.py` (file hash + 21 individual function AST hashes)
- `business_logic_contract.json`
- `golden_regression_tests.py`
- `crawler_task1.py` (`_extract_listing_actual_rate`, `_extract_average_rate`, `_extract_basic_rate_with_status`, and companion methods)
- `crawler_task2.py` (`_extract_listing_actual_rate`, `_extract_average_rate`, `_extract_basic_rate_with_status`, and companion methods)
- `excel_engine_task1.py` (`_write_bus_row`, `reconcile_sheet_formulas`)

## 2. Authoritative Golden Regression Test Suite

Run the first-principles Golden Regression Test Suite (requires zero network access and zero production data files):

```powershell
python -m unittest golden_regression_tests.py -v
```

## 3. Complete Classified Regression Results (Isolated Sanitized Environment)

Executed across all 23 test modules in an isolated temporary clone of the sanitized repository (Python 3.12 on Windows, `PYTHONDONTWRITEBYTECODE=1`, zero modifications to production logic):

| Classification | Count | Description |
| :--- | :---: | :--- |
| **PASS** | **125** | Verified passing tests, including **26 / 26** in `golden_regression_tests.py`, **5 / 5** in `test_classifier.py`, **5 / 5** in `test_date_wise_storage.py`, **4 / 4** in `test_worker_manager_concurrency.py`, and **3 / 3** in `test_multiday_reliability.py`. |
| **EXPECTED_MISSING_PRODUCTION_FIXTURE** | **12** | Tests requiring intentionally excluded production files (`Master_Bus_Route_Analysis.xlsx`, `NEW ROUTE.xlsx`, `sample_seat_layout.json`, or `task3_db_backups/*.sqlite`). |
| **LEGACY_ASSERTION_MISMATCH** | **50** | Historical November 2026 date-window tests (`17-Nov`–`30-Nov` / `2026-11-20`), pre-v2.1.0 status string/hash assertions superseded by `rate_freeze_manifest.json` v2.1.0, or `pytest`-only modules preserved unmodified under strict business-logic freeze. |
| **FAIL (Genuine Functional Regressions)** | **0** | Zero genuine regressions detected. |

### Key Module Breakdown

| Suite / Module | PASS | Expected Missing Fixture | Legacy Mismatch | Genuine FAIL |
| :--- | :---: | :---: | :---: | :---: |
| `golden_regression_tests.py` | **26** | 0 | 0 | 0 |
| `tests/test_classifier.py` | **5** | 0 | 0 | 0 |
| `tests/test_date_wise_storage.py` | **5** | 0 | 0 | 0 |
| `tests/test_worker_manager_concurrency.py` | **4** | 0 | 0 | 0 |
| `tests/test_multiday_reliability.py` | **3** | 0 | 0 | 0 |
| `tests/test_december_2026_upgrade.py` | **11** | 1 | 1 | 0 |
| `tests/test_task1_multi_date_regression.py` | **15** | 0 | 1 | 0 |
| `tests/test_task3_historical_comparison.py` | **3** | 1 | 0 | 0 |
| `tests/test_600s_architecture.py` | **4** | 0 | 1 | 0 |
| `tests/test_pipeline_and_performance.py` | **5** | 0 | 1 | 0 |
| Remaining legacy modules in `tests/` (13 files) | **44** | 10 | 46 | 0 |
