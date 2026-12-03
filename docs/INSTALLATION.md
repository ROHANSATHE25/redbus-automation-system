# Installation Guide

## Prerequisites

- **Operating System**: Windows 10 / 11 (native desktop Control Panel uses Tkinter; CLI and core engines are standard Python).
- **Python**: Python 3.12+ (tested on Python 3.12; launcher batch files also support Python 3.14 via `py -3.14`).
- **Browser Engine**: Chromium (installed via Playwright) or local Google Chrome channel.

## Step 1 — Clone the Private Repository

```powershell
git clone https://github.com/<your-username>/redbus-automation-system.git
cd redbus-automation-system
```

## Step 2 — Create and Activate a Virtual Environment

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

## Step 3 — Install Python Dependencies & Playwright Browser

```powershell
pip install -r requirements.txt
python -m playwright install chromium
```

Alternatively, on Windows you can run the included dependency script:

```bat
INSTALL_DEPENDENCIES.bat
```

## Step 4 — Configure Local Settings (Optional)

Copy the sanitized example configuration to create your local runtime config (ignored by Git):

```powershell
Copy-Item control_panel_config.example.json control_panel_config.json
```

Update `master_workbook`, `template_workbook`, and `backup_dir` in `control_panel_config.json` as needed for your local environment. Never commit `control_panel_config.json` or production `.xlsx` / `.db` files to version control.

## Step 5 — Verify Installation

Run the rate-freeze verification and Golden Regression Test Suite:

```powershell
python -c "from validation_pipeline import verify_rate_freeze_manifest; print(verify_rate_freeze_manifest('.'))"
python -m unittest golden_regression_tests.py -v
```

Expected output: `(True, [])` for rate-freeze verification and `26 tests ... OK` for the golden regression suite.
