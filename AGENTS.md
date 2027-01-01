# AGENTS.md — RedBus Automation Permanent Engineering Contract

Before modifying any code in `RedBus_Automation/`, every developer and AI coding agent MUST read and enforce:
1. `docs/PERMANENT_DATA_CONTRACT.md`
2. `docs/RATE_DEFINITIONS.md`
3. `docs/DATA_COMPLETENESS_RULES.md`
4. `docs/VERIFICATION_POLICY.md`
5. `docs/PRODUCTION_ACCEPTANCE_CRITERIA.md`

## Mandatory Verification Commands
Run after any change to extraction, identity, storage, Excel, or validation code:
- `python RedBus_Automation\golden_regression_tests.py`
- `python RedBus_Automation\tests\test_production_remediation.py`
- `python RedBus_Automation\tests\test_website_verifier.py`
- `python RedBus_Automation\tests\test_coverage_and_contract.py`
