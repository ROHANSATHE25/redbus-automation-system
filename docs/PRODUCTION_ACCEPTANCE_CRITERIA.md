# PRODUCTION ACCEPTANCE CRITERIA

A production run may be marked **FULLY VERIFIED** ONLY when:
1. All 40 configured directional routes are accounted for.
2. All applicable route-date combinations are accounted for in the Coverage Ledger.
3. Zero confirmed rate mismatches exceeding approved `₹30.00` tolerance (`₹0.00` for Task 3 historical reconciliation) and zero booked-seat mismatches (`0` tolerance) remain.
4. Zero cross-service, cross-route, cross-date, or mixed-snapshot contaminations exist.
5. Zero formula, format, row-reference, datetime, or expired-date cell errors exist in saved workbooks.
6. Zero historical Task 3 records are lost (`PRAGMA integrity_check = ok`).
7. All claimed verified records have independent source/website evidence.
8. All mandatory regression, concurrency, and mutation tests pass.
