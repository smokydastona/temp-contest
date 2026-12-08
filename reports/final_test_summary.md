# Final Test Summary

Audit date: 2026-12-08
Commit: `1f0bbee9cc38dd13967f841699bbd4a3bdaa19ef`

## Python verification

- **70 tests passed**
- 0 failures
- 0 errors

## Automated checks

| Check | Status |
|---|---|
| Workbook ZIP integrity | PASS |
| Authoritative `.bas` equals embedded VBA source | PASS |
| Readable-file secret marker scan | PASS |
| Selected OOXML risk/privacy indicators | PASS |
| LibreOffice Calc formula/cell round trip | PASS |
| Original campaign and control workbook immutability | PASS |
| Python reference benchmarks | PASS |
| Licensed Windows desktop Excel | NOT_VERIFIED |

## Performance reference

The independent Python reference model measured median/worst times for 162, 5,000, 10,000, 25,000, 50,000, and 100,000 synthetic rows. These are reference-model benchmarks, not VBA or desktop Excel performance measurements.

| Rows | Median seconds | Worst seconds |
|---:|---:|---:|
| 162 | 0.002038870 | 0.002617851 |
| 5,000 | 0.065846874 | 0.068527918 |
| 10,000 | 0.127430972 | 0.136283619 |
| 25,000 | 0.321890826 | 0.339970593 |
| 50,000 | 0.642656269 | 0.674869891 |
| 100,000 | 1.357331975 | 1.383886236 |

## Evidence limits

The selected OOXML scanner checks limited static risk indicators and email/key-like XML markers; it does not detect names reliably and is not a complete security/privacy audit. Source synchronization and P-code are separate requirements. This environment cannot compile or execute the VBA project in licensed desktop Excel. Desktop and physical-button gates remain unverified.
