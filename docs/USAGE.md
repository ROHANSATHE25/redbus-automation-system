# Usage Guide

## 1. Desktop Control Panel (GUI)

Launch the native Windows Tkinter Control Panel using either the batch launcher or CLI:

```powershell
.\Run_Control_Panel.bat
```

or:

```powershell
python cli.py --gui
```

The Control Panel provides dedicated tabs for:
- **Overview / Unified Pipeline** (`Task 1 -> Task 2 -> Task 3`)
- **Task 1 (Bus Listing)**: Single target travel date within the active December window (`01-Dec-2026` to `30-Dec-2026`).
- **Task 2 (Booking & Rates)**: Multi-date range (`max(today_ist, 01-Dec-2026)` to fixed `15-Dec-2026`).
- **Task 3 (Historical Route Analysis)**: Zero-network historical comparison workbook generation across all 40 route worksheets.

## 2. Command Line Interface (`cli.py`)

### Run Task 1 (Single Travel Date)
```powershell
python cli.py --task1 --date 2026-12-03
```
Run a subset of routes (e.g., route IDs 1 and 2) with 2 workers:
```powershell
python cli.py --task1 --date 2026-12-03 --routes 1,2 --workers 2
```

### Run Task 2 (Multi-Date Booking & Rates)
```powershell
python cli.py --task2 --start-date 2026-12-03 --end-date 2026-12-15
```

### Run Task 3 (Historical Comparison Engine — Zero Network Calls)
```powershell
python cli.py --task3
```

### Run Unified End-to-End Pipeline (`Task 1 -> Task 2 -> Task 3`)
- **Mode B — Full Fresh Live Run**:
  ```powershell
  python cli.py --all --mode full-fresh --date 2026-12-03 --start-date 2026-12-03 --end-date 2026-12-15 --workers 3
  ```
- **Mode A — Fast Verified Report (Zero Network Calls from SQLite Store)**:
  ```powershell
  python cli.py --all --mode fast-report --date 2026-12-03 --start-date 2026-12-03 --end-date 2026-12-15
  ```

### Additional CLI Flags
- `--no-headless`: Run Chromium in visible (headful) mode for debugging.
- `--test`: Discover and run unit tests under `tests/`.

## 3. Generating Synthetic Demonstration Datasets

To inspect sample workbook layouts without connecting to live sources or exposing production data, run:

```powershell
python sample_data/generate_synthetic_datasets.py
```

This regenerates the synthetic Excel workbooks and synthetic seat-layout JSON under `sample_data/`.
