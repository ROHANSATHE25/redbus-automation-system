# Security & Privacy Policy

## Scope of This Repository

This is a **private** repository containing the sanitized application source code, business-logic contract, regression test suite, documentation, and synthetic demonstration datasets for the **RedBus Automation System**.

## Data Exclusion & Sanitization Controls

To prevent exposure of confidential operational data, credentials, or machine-specific artifacts, the following categories are **strictly excluded** from version control (and enforced via `.gitignore`):

1. **Production Excel Reports & Templates** (`*.xlsx`, `*.xls`, `*.xlsm`, except synthetic demonstration workbooks under `sample_data/`).
2. **Production SQLite Databases & Backups** (`redbus_master_store.db`, `task1_checkpoint_*.db`, `task2_checkpoint_*.db`, `task3_db_backups/*.sqlite`).
3. **Checkpoint & Scraped Payload Snapshots** (`task2_checkpoint_*.json`, `sample_seat_layout.json`, `run_manifest.json`, `pipeline_benchmark_report.json`).
4. **Local Machine Configuration & Runtime Logs** (`control_panel_config.json`, `*.log`, `*.lock`, `RESCUE_*.xlsx`).
5. **Secrets, Credentials & Environment Files** (`.env`, `*.pem`, `*.key`, cookies, tokens, passwords).

## Responsible Data Collection & Access Controls

- The system uses a token-bucket `RequestCoordinator` (`request_coordinator.py`) to pace requests and respect provider limits; it does **not** bypass authentication, CAPTCHAs, rate limits, or access controls.
- Operators and users are responsible for ensuring all data collection complies with applicable website terms of service, organizational policies, and legal permissions.
- No credentials, API keys, cookies, or personal data are stored in source code.

## Reporting a Vulnerability or Sensitive Data Exposure

If you identify a security vulnerability or accidental exposure of sensitive data in this repository:

1. Do **not** disclose it publicly or share sensitive payloads in issue comments.
2. Contact the repository owner directly through private organizational channels.
3. Rotate any potentially affected credentials immediately and purge affected artifacts from local environments before remediation.
