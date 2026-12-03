# Changelog

All notable verified changes to the **RedBus Automation System** are documented in this file.

## [2.1.0] — December 2026 Production Release

### Verified Architecture & Business Logic
- **Calculation Core (`rate_calculator.py`, v2.1.0)**: Shared protected calculation core for Task 1 and Task 2 implementing:
  - **Actual Rate** (`_extract_listing_actual_rate`): Exact final consumer-facing listing card fare with strict field priority and `ACTUAL_RATE_UNVERIFIED` / `SOURCE_SCHEMA_CHANGED` guardrails.
  - **Average Rate** (`_extract_average_rate`): Statistical mode of deduplicated eligible current seat fares with deterministic lowest-tied-fare tie-breaking.
  - **Basic Rate** (`_extract_basic_rate_with_status`): Maximum eligible original/base seat fare across the complete seat layout with consistent explicit-tax handling.
  - **Booked Seats & Occupancy**: Deduplicated passenger-seat classification excluding non-passenger elements (`RB_*`, aisles, exits, driver) and explicitly blocked/reserved seats.
- **Rate-Freeze Integrity (`rate_freeze_manifest.json`, `validation_pipeline.py`)**: Automated SHA-256 verification of `rate_calculator.py`, `business_logic_contract.json`, `golden_regression_tests.py`, and all protected rate-extraction methods before pipeline execution.
- **Centralized December 2026 Date Resolution (`config.py`)**: Timezone-aware (`Asia/Kolkata`) immutable `DateResolution` snapshot preventing midnight-rollover drift across Task 1 (`01-Dec-2026` to `30-Dec-2026`), Task 2 (`max(today_ist, 01-Dec-2026)` to `15-Dec-2026`), and Task 3 (`01-Dec-2026` to `15-Dec-2026`).
- **40 Directional Routes (`config.py`, `config_task3.py`)**: Full coverage of 20 ONWARD and 20 RETURN intercity corridors.
- **Versioned SQLite Data Store (`redbus_store.py`)**: WAL-mode single-writer SQLite store with schema migrations, idempotent upserts, and non-destructive checkpoint import.
- **Unified Pipeline Orchestrator (`pipeline_orchestrator.py`)**: Single-launch coordination for `Task 1 -> Task 2 -> Task 3` supporting Mode A (`fast-report`, zero network calls from SQLite store) and Mode B (`full-fresh`, live isolated concurrent browser workers), instance locking, and structured performance profiling.
- **Replacement Task 3 Historical Comparison Engine (`config_task3.py`, `excel_engine_task3.py`, `runner_task3.py`)**: Zero-network historical comparison workbook mapping fixed horizontal Journey Dates against dynamic vertical Collection Dates across all 40 route worksheets.
- **Desktop Control Panel (`control_panel.py`)**: Native Windows Tkinter GUI integrating Task 1, Task 2, Task 3, route selection, date window clamping, live execution logs, and portable workbook path resolution.
- **Golden Regression Test Suite (`golden_regression_tests.py`)**: 26 first-principles tests covering Actual/Average/Basic Rate, Booked Seats, Excel formulas, row-shift reconciliation, and Task 1/Task 2 synchronization.

### Repository Publication Preparation
- Staged sanitized production source code into an independent GitHub repository without modifying the live production installation.
- Excluded all production Excel reports, SQLite databases, checkpoints, backups, logs, scraped JSON payloads, and machine-specific configuration files.
- Added comprehensive documentation (`README.md`, `SECURITY.md`, `CHANGELOG.md`, `docs/*`), `requirements.txt`, `.gitignore`, `control_panel_config.example.json`, sanitized GUI screenshot, and synthetic demonstration datasets (`sample_data/`).
