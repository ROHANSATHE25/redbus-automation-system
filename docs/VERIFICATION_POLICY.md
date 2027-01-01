# INDEPENDENT VERIFICATION POLICY

- **Approved Rate Verification Tolerance (₹30.00, Decimal arithmetic):**
  - `|source_rate - excel_rate| == ₹0.00`: `EXACT WEBSITE MATCH`.
  - `₹0.01 <= |source_rate - excel_rate| <= ₹30.00`: `ACCEPTABLE_RATE_DIFFERENCE`.
  - `|source_rate - excel_rate| > ₹30.00` (e.g., `₹30.01+`, or Website ₹580 vs Excel ₹631 → `+₹51.00`): `PRICING MISMATCH`.
  - **Task 3 Historical Reconciliation:** Strictly **`₹0.00` tolerance** against stored Task 2 observations.
  - **Booked Seats / Total Seats / Identity / Date / Formulas:** Strictly **`0` tolerance**.
  - Tolerance NEVER excuses wrong bus identity, wrong date, wrong route, stale data, or missing values.
- **No Circular Validation:** `validation_pipeline.py` and `website_verifier.py` must never validate production output by calling the same production extraction function.
- **Approved Website-to-Excel Statuses:** `EXACT WEBSITE MATCH`, `PRICING MISMATCH`, `BOOKED SEATS MISMATCH`, `PRICE CHANGED DURING VERIFICATION`, `WEBSITE VERIFICATION UNAVAILABLE`, `PARTIALLY VERIFIED`.
- **No False Verification:** Never report `EXACT WEBSITE MATCH` based solely on API-to-DB, DB-to-Excel, or structural Excel checks.
- **Pre-Publication Quality Gate (`publication_gate.py`):** Stage candidate workbook, reopen from disk, audit formulas/datetimes/expired-date blanks/source truth, and atomically publish only after passing.
