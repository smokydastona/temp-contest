# Final Test Summary

Audit date: 2026-12-07

## Python verification

- **62 tests passed**
- 0 failures
- 0 errors

## Automated checks

| Check | Status |
|---|---|
| Workbook ZIP integrity | PASS |
| Authoritative `.bas` equals embedded VBA source | PASS |
| Readable-file secret marker scan | PASS |
| Selected OOXML risk/privacy indicators | PASS |
| Python reference benchmarks | PASS |
| Licensed Windows desktop Excel | NOT_VERIFIED |

## Performance reference

The independent Python reference model measured median/worst times for 162, 5,000, 10,000, 25,000, 50,000, and 100,000 synthetic rows. These are reference-model benchmarks, not VBA or desktop Excel performance measurements.

| Rows | Median seconds | Worst seconds |
|---:|---:|---:|
| 162 | 0.002184977 | 0.002421719 |
| 5,000 | 0.066753982 | 0.069065086 |
| 10,000 | 0.125278224 | 0.139124871 |
| 25,000 | 0.316941360 | 0.337875259 |
| 50,000 | 0.639775618 | 0.671006158 |
| 100,000 | 1.290630631 | 1.350167238 |

## Evidence limits

The selected OOXML scanner checks limited static risk indicators and email/key-like XML markers; it does not detect names reliably and is not a complete security/privacy audit. Source synchronization and P-code are separate requirements. This environment cannot compile or execute the VBA project in licensed desktop Excel. Desktop and physical-button gates remain unverified.
