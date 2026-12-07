# Baseline Audit

Audit date: 2026-12-07

| Item | Baseline |
|---|---|
| Commit | `5ab3226d3fa346a2bbd31c79d81fde524583c6a7` |
| Branch | `main` |
| Working tree | Clean |
| Python tests | 32 passed |
| Authoritative VBA SHA-256 | `c2f8ecdacf1e37855525beb331c3a78acfc35c03f8504720fbd59d08379dfd66` |
| Control workbook SHA-256 | `b3f33f9f6475ad7a2f02aefd09cf5329e85da71e67d6d18e67e7141fe22b277f` |
| Campaign fixture SHA-256 | `125fcef8b1d92537f16223d815f9fc259b916940e61c430756e6ab358309b409` |
| Embedded VBA project SHA-256 | `dab873b868358bb422d15432f6e6180b7a5c295b838f47cbdbc00463e52fe5e0` |

The baseline control workbook had one visible `Dashboard` worksheet and no defined names. It contains one VBA project and one assigned update button.

**Desktop Excel status: NOT_VERIFIED.** Linux and source/package tests do not prove VBA compilation, P-code integrity, physical button interaction, or runtime recovery behavior.
