# PERMANENT DATA CONTRACT — REDBUS AUTOMATION SYSTEM

## Permanent Business Priority Order
1. **Data accuracy** (never sacrificed for execution speed)
2. **Data completeness** (all 40 directional routes, all active travel dates, all eligible bus services)
3. **Correct bus service identification** (strict verified identity; zero 30-minute heuristic or first-available-row matching)
4. **Correct date-wise mapping** (permanent 01–15 Dec 2026 fixed columns `V..AY`, 51 total columns; expired dates blank)
5. **Historical data preservation** (append-only cumulative Task 3 history; zero destructive overwrites)
6. **Execution performance** (target 15 min under normal upstream conditions, never at the expense of accuracy)
7. **Excel presentation** (exact dynamic formulas in Cols `I`, `L`, `N`, `S` and approved number formats)

## Non-Negotiable Rules
- A fast execution producing incorrect data is a **failed execution**.
- A structurally valid Excel workbook containing incorrect source data is a **failed execution**.
- Task 2 must independently discover future-date services; a missing Task 1 reference must NEVER skip future dates or silently discard new future-date buses.
- Frozen rate definitions (`CALCULATION_VERSION = 2.2.0`) must NEVER be silently altered without explicit approval and website evidence.
- See also: `docs/RATE_DEFINITIONS.md`, `docs/DATA_COMPLETENESS_RULES.md`, `docs/VERIFICATION_POLICY.md`, `docs/PRODUCTION_ACCEPTANCE_CRITERIA.md`.
