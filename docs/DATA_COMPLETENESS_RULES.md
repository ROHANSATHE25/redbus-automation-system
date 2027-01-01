# DATA COMPLETENESS & RECOVERY RULES

- **Scope:** All 40 directional routes (20 ONWARD, 20 RETURN) and all active travel dates (effective IST RUN date through 15-Dec-2026).
- **Task 2 Independence:** Future journey dates must independently discover all available bus services. New future-date services are preserved in `TASK2_BOOKED_RATE` rather than silently discarded.
- **Coverage Ledger (`coverage_ledger.py`):** Every route-date combination must carry an explicit status: `COMPLETE_VERIFIED`, `VERIFIED_NO_SERVICES`, `PARTIAL_PAGINATION`, `PARTIAL_SEAT_LAYOUT_MISSING`, `RATE_MISSING`, `RATE_MISMATCH`, `SERVICE_IDENTITY_MISMATCH`, `RETRYABLE_FAILURE`, `SOURCE_UNAVAILABLE`, `EVIDENCE_MISSING`, or `NOT_VERIFIED`.
- **Targeted Recovery:** Retry only incomplete/recoverable combinations under bounded retries without rerunning verified routes or overwriting verified values with blanks.
