# Final Test Summary

Audit date: 2026-12-07

## Python verification

- **36 tests passed**
- 0 failures
- 0 errors

## Automated checks

| Check | Status |
|---|---|
| Workbook ZIP integrity | PASS |
| Authoritative `.bas` equals embedded VBA source | PASS |
| Secret/private-key marker scan | PASS |
| Python reference benchmarks | PASS |
| Licensed Windows desktop Excel | NOT_VERIFIED |

## Performance reference

The independent Python reference model measured median/worst times for 162, 5,000, 10,000, 25,000, 50,000, and 100,000 synthetic rows. These are reference-model benchmarks, not VBA or desktop Excel performance measurements.

| Rows | Median seconds | Worst seconds |
|---:|---:|---:|
| 162 | 0.002072137 | 0.002441398 |
| 5,000 | 0.064991114 | 0.066003141 |
| 10,000 | 0.130409122 | 0.131996923 |
| 25,000 | 0.324171858 | 0.340238907 |
| 50,000 | 0.640477365 | 0.662056055 |
| 100,000 | 1.294466125 | 1.352191594 |

## Evidence limits

Source synchronization and P-code are separate requirements. This environment cannot compile or execute the VBA project in licensed desktop Excel. Desktop and physical-button gates remain unverified.
