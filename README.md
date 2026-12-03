# RedBus Automation System

Automated bus market intelligence and MIS reporting system featuring route-wise fare analytics, occupancy tracking, historical data comparison, and automated Excel reporting across **40 directional intercity routes** (20 ONWARD + 20 RETURN).

> **Repository Classification**: Private / Proprietary. All production datasets, real operator reports, SQLite databases, checkpoints, logs, and machine-specific configurations are excluded. No open-source license is applied without explicit owner authorization.

---

## 1. Project Overview

The **RedBus Automation System** is a Python-based market intelligence, data-validation, and Excel MIS reporting platform designed to collect, verify, store, and analyze intercity bus fares and seat occupancy across 40 configured corridors in India.

It combines:
- A **frozen, contract-enforced calculation core (`rate_calculator.py`, v2.1.0)** verified via SHA-256 digests prior to every pipeline run.
- **Three specialized reporting engines (Task 1, Task 2, and Task 3)** coordinated by a **Unified End-to-End Pipeline Orchestrator (`pipeline_orchestrator.py`)**.
- A **versioned SQLite WAL master store (`redbus_store.py`)** enabling zero-network historical reporting and fast report regeneration.
- A **native Windows Desktop Control Panel (`control_panel.py`)** alongside a full **Command Line Interface (`cli.py`)**.

![RedBus Automation Control Panel — Sanitized Preview](docs/screenshots/control_panel_sanitized.png)

---

## 2. Business Problem

Manual tracking of intercity bus pricing and seat utilization across 40 directional routes (20 ONWARD and 20 RETURN) over multi-week travel horizons creates severe operational bottlenecks:

- **Fare Ambiguity**: Consumer-facing listing fares (post-campaign discount), modal seat-layout fares, and maximum original/base seat fares are frequently conflated when compiled manually.
- **Seat-Count Distortion**: Raw seat layouts contain non-passenger elements (aisles, exits, driver placeholders, `RB_*` markers), duplicate records, and blocked/reserved seats that skew occupancy metrics if not rigorously deduplicated and classified.
- **Formula Drift & Workbook Corruption**: Inserting or deleting bus rows in multi-sheet Excel workbooks easily breaks cell references (`Book %`, `Basic % High`, `Discount %`, `Total Running Hrs`) or corrupts files during interrupted writes.
- **Lack of Historical Traceability**: Without date-isolated snapshots (`collection_date` vs. `travel_date`), analysts cannot reliably compare how fares and bookings evolve day-by-day for a fixed journey date.

---

## 3. Automated Solution

The **RedBus Automation System** automates the complete lifecycle from data acquisition to formatted MIS workbook delivery:

1. **Centralized Date Resolution (`Asia/Kolkata`)**: Freezes an immutable `DateResolution` snapshot at run start to prevent midnight-rollover drift across all tasks.
2. **Contract-Driven Rate & Seat Extraction**: Enforces exact, audited definitions for **Actual Rate**, **Average Rate (mode)**, **Basic Rate (max original/base)**, **Booked Seats**, **Total Seats**, and **Occupancy (`Book %`)**.
3. **Crash-Resilient Storage**: Persists observations to SQLite WAL checkpoints and a versioned master store (`redbus_store.py`) with single-writer serialization and idempotent upserts.
4. **Atomic Excel MIS Reporting**: Generates formatted multi-sheet Excel workbooks with automated formula reconciliation and pre-save backups.
5. **Zero-Network Historical Comparison**: Builds a 40-worksheet horizontal Journey Date vs. vertical Collection Date matrix directly from verified SQLite observations.

---

## 4. Key Features

- **40 Directional Routes**: Complete coverage of 20 ONWARD and 20 RETURN corridors configured centrally in `config.py` and mapped alphabetically for Task 3 in `config_task3.py`.
- **Frozen Pricing & Occupancy Core (`v2.1.0`)**: Protected functions `_extract_listing_actual_rate`, `_extract_average_rate`, and `_extract_basic_rate_with_status` audited against `rate_freeze_manifest.json` before execution.
- **Dual Pipeline Modes**:
  - **Mode B (`full-fresh`)**: Live Playwright-based collection using isolated concurrent workers and token-bucket request pacing.
  - **Mode A (`fast-report`)**: Zero-network report regeneration directly from verified observations in `redbus_master_store.db`.
- **Bus Model & Amenity Classification (`classifier.py`)**: Standardizes operator bus models and amenity indicators (e.g., washroom/toilet availability).
- **Native Desktop GUI & CLI**: Full control via `control_panel.py` (Tkinter) or `cli.py` for single tasks, route subsets, or unified `--all` runs.
- **Strict Data-Quality Guardrails**: Missing or incomplete data is never coerced to `0`; explicit status codes (`ACTUAL_RATE_UNVERIFIED`, `AVERAGE_RATE_UNVERIFIED`, `BASIC_RATE_UNVERIFIED`, `BOOKED_SEATS_UNVERIFIED`, `PARTIAL_SEAT_LAYOUT_MISSING`, `SOURCE_SCHEMA_CHANGED`) are recorded.

---

## 5. Technology Stack

| Component | Technology |
| :--- | :--- |
| **Language** | Python 3.12+ (compatible with Python 3.14 via Windows launcher) |
| **Browser Automation** | Playwright (Chromium / Chrome channel) |
| **Excel Engine** | `openpyxl` (formula preservation, styling, atomic temp-file writes) |
| **Data Persistence** | SQLite 3 (WAL mode, `synchronous=FULL`, versioned migrations) |
| **Desktop GUI** | Tkinter (`tkinter`, `ttk`) |
| **Concurrency & Pacing** | `asyncio`, isolated browser worker pools, token-bucket `RequestCoordinator` |
| **Verification & Testing** | `unittest`, AST-level SHA-256 rate-freeze verification (`validation_pipeline.py`) |

---

## 6. System Architecture Diagram

```mermaid
flowchart LR
    UI["Desktop Control Panel (Tkinter)<br/>& CLI (cli.py)"] --> ORCH["PipelineOrchestrator<br/>(InstanceLock + Rate-Freeze Gate)"]
    ORCH --> COORD["RequestCoordinator<br/>(Token-Bucket & Circuit Breaker)"]
    COORD --> WORKERS["Isolated Browser Workers<br/>(crawler_task1 / crawler_task2)"]
    WORKERS --> CORE["Frozen Calculation Core v2.1.0<br/>(rate_calculator.py + classifier.py)"]
    CORE --> STORE["SQLite WAL Master Store<br/>(redbus_store.py + Checkpoints)"]
    STORE --> T1E["Task 1 Excel Engine<br/>(Single-Date Bus Listing)"]
    STORE --> T2E["Task 2 Excel Engine<br/>(Multi-Date Rates & Bookings)"]
    STORE --> T3E["Task 3 Historical Engine<br/>(0-Network 40-Sheet Matrix)"]
```

For full component details and module inventory, see [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md).

---

## 7. Task-Wise Workflow

> **Audit Note**: The production codebase implements **Task 1**, **Task 2**, **Task 3**, and the **Unified End-to-End Pipeline (`--all` / `PipelineOrchestrator`)**. No separate Task 4 module or cloud deployment configuration exists in the production project.

| Task | Module(s) | Purpose | Active Date Window (IST) |
| :--- | :--- | :--- | :--- |
| **Task 1 — Bus Listing & Rate Intelligence** | `config_task1.py`, `crawler_task1.py`, `runner_task1.py`, `excel_engine_task1.py` | Extracts full bus listings, bus models, Actual/Average/Basic Rates, Booked/Total Seats, and Occupancy for a single target travel date across 40 routes. | `01-Dec-2026` to `30-Dec-2026` |
| **Task 2 — Multi-Date Booking & Rate Tracking** | `config_task2.py`, `crawler_task2.py`, `runner_task2.py`, `excel_engine_task2.py` | Tracks Actual Rate and Booked Seats across consecutive future travel dates, synchronized with Task 1's calculation core (`TASK1_ACTUAL_RATE == TASK2_RATE`). | `max(today_ist, 01-Dec-2026)` to `15-Dec-2026` (fixed cap) |
| **Task 3 — Historical Comparison Engine** | `config_task3.py`, `runner_task3.py`, `excel_engine_task3.py` | Consumes verified Task 2 observations from SQLite (zero network calls) to build a 40-sheet horizontal Journey Date vs. vertical Collection Date comparison workbook. | Journey Axis: `01-Dec` to `15-Dec-2026`; Collection Axis: `01-Dec` to `min(today_ist, 15-Dec-2026)` |
| **Unified Pipeline (`--all`)** | `pipeline_orchestrator.py`, `report_adapters.py` | Orchestrates `Task 1 -> Task 2 -> Task 3` under a single `InstanceLock` with pre-flight rate-freeze checks and performance profiling. | Aligned with Tasks 1–3 |

---

## 8. Data Processing Pipeline

1. **Pre-Flight Verification**: `verify_rate_freeze_manifest()` validates SHA-256 digests of `rate_calculator.py`, `business_logic_contract.json`, `golden_regression_tests.py`, and all protected extraction methods.
2. **Date & Route Resolution**: `resolve_date_config()` produces a frozen `DateResolution` snapshot in `Asia/Kolkata` and loads the selected subset of `ROUTES_40`.
3. **Paced Acquisition**: `RequestCoordinator` enforces token-bucket rate pacing and circuit-breaker limits across isolated browser workers.
4. **Canonical Calculation**:
   - **Actual Rate**: Final consumer-facing listing card fare (campaign discount > seat-type discounted price > direct discounted fare > card/base fare); never uses crossed-out `OriginalPrices`.
   - **Average Rate**: Statistical mode of eligible current seat fares across deduplicated physical passenger seats (deterministic lowest-tied-fare tie-break).
   - **Basic Rate**: Maximum eligible original/base seat fare across the complete seat layout with consistent explicit-tax subtraction (`BusOperatorGST`, `GST`, `gst`, `tax`, `taxAmount`).
   - **Booked Seats & Book %**: Unique passenger seats classified as booked (excluding `RB_*`, aisles, exits, driver, and blocked/reserved seats), with `Book % = (Booked / Total) * 100`.
5. **Durable Storage & Atomic Reporting**: Observations are upserted into SQLite WAL storage and materialized into formatted Excel workbooks via atomic temp-file replacement.

---

## 9. Excel Reporting Capabilities

- **Enforced Excel Formulas** (defined in `business_logic_contract.json`):
  - Column `I` (`Book %`): `=G{row}/H{row}*100` (`0.00"%"`)
  - Column `L` (`Basic % Rate High`): `=(K{row}-J{row})/K{row}*100` (`0.00"%"`)
  - Column `N` (`Discount %`): `=(K{row}-M{row})/K{row}*100` (`0.00"%"`)
  - Column `S` (`Total Running Hrs`): `=MOD(R{row}-P{row},1*24)` (`[h]:mm`)
- **Mandatory Row-Shift Reconciliation**: `reconcile_sheet_formulas()` automatically recalculates row-indexed formulas after every row insertion or deletion.
- **Atomic Save & Rescue Fallback**: Writes to a temporary file and atomically replaces the destination workbook with pre-save backup protection (`excel_utils.py`).
- **Synthetic Sample Workbooks**: Privacy-safe demonstration workbooks are included under [`sample_data/`](sample_data/) and can be regenerated with `python sample_data/generate_synthetic_datasets.py`.

---

## 10. Historical Data Comparison

Task 3 (`config_task3.py`, `runner_task3.py`, `excel_engine_task3.py`) provides zero-network historical analytics:

- **Fixed Horizontal Axis**: 15 consecutive Journey Dates (`01-Dec-2026` through `15-Dec-2026`).
- **Dynamic Vertical Axis**: Collection Dates from `01-Dec-2026` through `min(current_ist_date, 15-Dec-2026)` — future collection rows are never generated.
- **40 Alphabetical Route Worksheets**: Exact worksheet naming (`Ahmedabad-Pune` through `Vijayawada-Mumbai`) without prefixes.
- **Database Safety**: Refuses to silently overwrite or recreate a missing historical database; directs operators to verified backup recovery.

---

## 11. Installation and Usage

See [docs/INSTALLATION.md](docs/INSTALLATION.md) and [docs/USAGE.md](docs/USAGE.md) for full setup and command-line instructions.

### Quick Start

```powershell
# 1. Install dependencies
pip install -r requirements.txt
python -m playwright install chromium

# 2. Verify frozen calculation core & Golden Regression Suite
python -c "from validation_pipeline import verify_rate_freeze_manifest; print(verify_rate_freeze_manifest('.'))"
python -m unittest golden_regression_tests.py -v

# 3. Launch Desktop Control Panel
python cli.py --gui
```

---

## 12. Performance Benchmarks

Only **verified, measured evidence** is reported below (no live scraping speeds or unverified throughput figures are fabricated):

- **Acceptance Gate Configuration**: `pipeline_orchestrator.py` enforces a configurable 600-second acceptance gate (`evaluate_acceptance_gate`) with structured p50/p95/p99 stage latency profiling via `PerformanceProfiler`.
- **Verified Offline Test Execution Benchmarks (Isolated Staging, Python 3.12 on Windows)**:
  - `golden_regression_tests.py` (26 tests: pricing, occupancy, Excel formulas, concurrency): **3.07s** (PASS)
  - `tests/test_classifier.py` (5 tests): **0.001s** (PASS)
  - `tests/test_worker_manager_concurrency.py` (4 tests): **1.80s** (PASS)
  - `tests/test_date_wise_storage.py` (5 tests): **4.34s** (PASS)

---

## 13. Data Integrity Mechanisms

- **SHA-256 Rate-Freeze Manifest (`rate_freeze_manifest.json`)**: Verifies file and AST-level function hashes of `rate_calculator.py`, `crawler_task1.py`, `crawler_task2.py`, and `excel_engine_task1.py` before pipeline runs.
- **Same-Snapshot Invariant**: Guarantees `TASK1_ACTUAL_RATE == TASK2_RATE` and `TASK1_BOOKED_SEATS == TASK2_BOOKED` for identical `(bus_identity, travel_date, snapshot_id)`.
- **No-Zero-Coercion Policy**: Unverified rates, incomplete seat layouts, or schema changes are explicitly flagged rather than replaced with `0`.
- **Single-Instance & Single-Writer Safety**: `InstanceLock` and SQLite WAL (`synchronous=FULL`) prevent race conditions and partial writes.

---

## 14. Regression Testing

The authoritative **Golden Regression Test Suite** (`golden_regression_tests.py`) validates all pricing, occupancy, formula, and synchronization invariants from first principles:

```powershell
python -m unittest golden_regression_tests.py -v
```

- **Verified Result**: **26 / 26 tests PASSED** in 3.07s in an isolated environment without production data files.
- See [docs/TESTING.md](docs/TESTING.md) for the complete per-module verification breakdown, including notes on legacy/production-asset-dependent tests preserved under `tests/`.

---

## 15. Security and Privacy

- **Zero Production Data Committed**: All real Excel reports, SQLite databases, checkpoints, backups, logs, scraped JSON files, and local machine configs are excluded and blocked via `.gitignore`.
- **Static Security Audit**: All staged files were scanned for local user paths, credentials, API keys, tokens, emails, and private keys with **0 findings**.
- **Responsible Pacing**: Uses token-bucket pacing and circuit breaking (`request_coordinator.py`) without bypassing authentication, CAPTCHAs, or access controls.
- See [SECURITY.md](SECURITY.md) for full security policies and disclosure guidelines.

---

## Documentation Index

- [Architecture Documentation](docs/ARCHITECTURE.md)
- [Installation Guide](docs/INSTALLATION.md)
- [Usage Guide](docs/USAGE.md)
- [Testing & Verification](docs/TESTING.md)
- [Security Policy](SECURITY.md)
- [Changelog](CHANGELOG.md)
- [Synthetic Sample Datasets](sample_data/)

---

## Ownership & License Notice

**All Rights Reserved.** This repository is private and proprietary. No open-source license is granted without explicit authorization from the project owner.
