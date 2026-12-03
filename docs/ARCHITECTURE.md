# System Architecture

## 1. High-Level Overview

The **RedBus Automation System** is a modular Python automation, data-integrity, and Excel MIS reporting platform built around three analytical tasks plus a unified end-to-end pipeline orchestrator:

- **Task 1 — Single-Date Bus Listing & Rate Intelligence**: Extracts full operator listings, bus models, schedules, Actual Rate, Average Rate (mode), Basic Rate (max original/base), Booked Seats, Total Seats, and Occupancy (`Book %`) for a target travel date across all 40 directional routes (20 ONWARD + 20 RETURN).
- **Task 2 — Multi-Date Booking & Fare Tracking**: Tracks Actual Rate and Booked Seats across consecutive travel dates within the active December window (`max(today_ist, 01-Dec-2026)` through fixed `15-Dec-2026`), synchronized against Task 1's shared calculation core.
- **Task 3 — Historical Comparison Engine**: Consumes verified Task 2 observations directly from the local SQLite data store (zero network requests) to generate a 40-worksheet horizontal Journey Date vs. vertical Collection Date comparison matrix.
- **Unified End-to-End Pipeline (`PipelineOrchestrator`)**: Coordinates `Task 1 -> Task 2 -> Task 3` from a single CLI or GUI invocation in either **Mode A (`fast-report`)** from the SQLite store or **Mode B (`full-fresh`)** live collection.

## 2. Component Architecture

```mermaid
flowchart TD
    subgraph UI["User Interfaces"]
        GUI["control_panel.py<br/>(Tkinter Desktop Control Panel)"]
        CLI["cli.py<br/>(Command Line Interface)"]
    end

    subgraph ORCH["Orchestration & Governance"]
        PIPE["pipeline_orchestrator.py<br/>(Mode A Fast Report / Mode B Full Fresh)"]
        LOCK["instance_lock.py<br/>(Single-Instance Lock)"]
        VAL["validation_pipeline.py<br/>(SHA-256 Rate-Freeze & Provenance)"]
        PROF["performance_profiler.py & run_manifest.py"]
    end

    subgraph CFG["Centralized Configuration"]
        CONF["config.py<br/>(40 Routes, Asia/Kolkata DateResolution)"]
        CFGT["config_task1.py / config_task2.py / config_task3.py"]
        PATHS["paths.py<br/>(Portable Output Paths)"]
    end

    subgraph EXEC["Execution & Crawling Layer"]
        COORD["request_coordinator.py<br/>(Token-Bucket Pacing & Circuit Breaker)"]
        WORK["worker_manager.py & isolated_worker_pool.py<br/>(Isolated Concurrent Browser Workers)"]
        T1C["crawler_task1.py & runner_task1.py"]
        T2C["crawler_task2.py & runner_task2.py"]
        T3R["runner_task3.py<br/>(Zero-Network Historical Engine)"]
    end

    subgraph CORE["Frozen Business Logic Core (v2.1.0)"]
        RC["rate_calculator.py<br/>(Actual / Average / Basic Rate & Booked Seats)"]
        CLS["classifier.py<br/>(Bus Model & Amenity Classification)"]
        CONTRACT["business_logic_contract.json & rate_freeze_manifest.json"]
    end

    subgraph STORE["Durable Storage & Checkpoints"]
        DB["redbus_store.py<br/>(Versioned SQLite WAL Master Store)"]
        CP1["task1_checkpoint_store.py"]
        CP2["task2_checkpoint_store.py"]
        SYNC["incremental_sync.py"]
    end

    subgraph EXCEL["Excel Reporting & Adapters"]
        ADP["report_adapters.py"]
        E1["excel_engine_task1.py"]
        E2["excel_engine_task2.py"]
        E3["excel_engine_task3.py"]
        EU["excel_utils.py<br/>(Atomic Writes & Formula Reconciliation)"]
    end

    GUI --> PIPE
    CLI --> PIPE
    GUI --> T1C
    GUI --> T2C
    GUI --> T3R
    PIPE --> LOCK
    PIPE --> VAL
    PIPE --> PROF
    VAL --> CONTRACT
    CONF --> CFGT
    PIPE --> COORD
    COORD --> WORK
    WORK --> T1C
    WORK --> T2C
    T1C --> RC
    T2C --> RC
    T1C --> CLS
    T1C --> CP1
    T2C --> CP2
    CP1 --> DB
    CP2 --> DB
    SYNC --> DB
    DB --> T3R
    DB --> ADP
    ADP --> E1
    ADP --> E2
    T3R --> E3
    E1 --> EU
    E2 --> EU
    E3 --> EU
```

## 3. Core Module Inventory

| Layer | Module(s) | Responsibility |
| :--- | :--- | :--- |
| **Entrypoints** | `control_panel.py`, `cli.py`, `Run_Control_Panel.bat` | Native Windows GUI and CLI entrypoints for individual tasks or full pipeline runs. |
| **Configuration** | `config.py`, `config_task1.py`, `config_task2.py`, `config_task3.py`, `paths.py` | Authoritative 40-route catalog (20 ONWARD, 20 RETURN), IST (`Asia/Kolkata`) date resolution, and portable path helpers. |
| **Frozen Rate Core** | `rate_calculator.py`, `business_logic_contract.json`, `rate_freeze_manifest.json` | Single source of truth for Actual Rate, Average Rate (mode), Basic Rate (max original/base), Booked Seats, Total Seats, and Excel formula templates. |
| **Validation** | `validation_pipeline.py`, `golden_regression_tests.py` | Pre-flight SHA-256 verification of frozen rate functions, pagination completeness, and first-principles regression tests. |
| **Crawlers & Runners** | `browser_crawler.py`, `crawler_task1.py`, `crawler_task2.py`, `runner.py`, `runner_task1.py`, `runner_task2.py`, `runner_task3.py`, `classifier.py` | Playwright-based route and seat-layout extraction, bus model classification, and Task 3 zero-network historical aggregation. |
| **Concurrency & Pacing** | `request_coordinator.py`, `worker_manager.py`, `isolated_worker_pool.py`, `instance_lock.py` | Provider-aware token-bucket pacing, circuit breaking, isolated browser worker lifecycle, and process-level single-instance locking. |
| **Storage & Sync** | `redbus_store.py`, `task1_checkpoint_store.py`, `task2_checkpoint_store.py`, `incremental_sync.py` | SQLite WAL-mode master database with schema migrations, idempotent upserts, and crash-resilient task checkpoints. |
| **Excel Engines** | `excel_engine.py`, `excel_engine_task1.py`, `excel_engine_task2.py`, `excel_engine_task3.py`, `excel_utils.py`, `report_adapters.py` | Formatted multi-sheet Excel generation, atomic temp-file-and-replace saves, dynamic formula reconciliation after row shifts, and rescue fallbacks. |
| **Observability** | `pipeline_orchestrator.py`, `performance_profiler.py`, `run_manifest.py` | Unified orchestration, stage latency metrics (p50/p95/p99), and structured JSON run manifests. |

## 4. Data Integrity & Concurrency Guarantees

- **Immutable Date Snapshots**: `resolve_date_config()` freezes `collection_date`, `snapshot_timestamp`, and active date windows at run start to prevent midnight-rollover drift mid-run.
- **Strict Identity & Isolation**: Observations are keyed by `route_id + direction + operator_id + service_id + bus_id` and isolated per `travel_date` and `collection_date`.
- **Single-Writer Serialization**: SQLite WAL mode with `synchronous=FULL` and `InstanceLock` prevents concurrent database or workbook corruption.
- **Atomic Excel Commits**: Workbooks are written to temporary files and atomically replaced with pre-save backup protection, followed by mandatory formula reconciliation whenever rows are inserted or deleted.
