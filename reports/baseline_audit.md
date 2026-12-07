# Baseline Audit

Audit date: 2026-12-07. This is the fresh pre-implementation baseline; later edits and verification are recorded separately in `docs/audit/PRODUCTION_GAP_ANALYSIS.md`.

| Item | Baseline |
|---|---|
| Commit | `cca358f7b96961d35387f300712fa474fc0a2cec` |
| Branch | `main` |
| Working tree | Clean before implementation |
| Checkout history | Shallow; historical audit incomplete |
| Python tests | 50 passed in isolated Python 3.12 with `tests/requirements-excel.txt` |
| Authoritative VBA SHA-256 | `23a4ee875fde4bfce1e87efdbd89ce25dfe7afe211d6aa7b5f5a0e5b3eaa2dca` |
| Control workbook SHA-256 | `b8558de543e4549a68fac99d125354957e36723bf3d511ddb5871955af18e413` |
| Campaign fixture SHA-256 | `125fcef8b1d92537f16223d815f9fc259b916940e61c430756e6ab358309b409` |
| Embedded VBA project SHA-256 | `457bd3da1f15f0f38814a3217ef61baad4fcfcba754a1ec4c21a9c3aa1a61d19` |
| Remote refs | `main` only; no tags or releases |
| Pull requests | Six merged; disposable probe closed unmerged; none open |
| Main protection | Ruleset reported with enforcement disabled; `main` unprotected |
| Baseline hosted checks | Gitleaks passed; CodeQL, Scorecard, and workbook consistency `action_required` |

Targeted OOXML inspection found 13 control-workbook members and 10 campaign-fixture members, with no external relationships or obvious embedded/ActiveX/macro-sheet parts. This is not a complete workbook security scan or provenance review.

**Desktop Excel and P-code status: NOT_VERIFIED.** No production compilation/runtime, physical button acceptance, recovery test, or desktop oracle run is established by this baseline.
