# Security policy

## Supported scope

Security reports should concern the Excel/VBA donation counter, its workbook synchronization and test tooling, or repository automation. This project does not provide a hosted application or store campaign data.

## Reporting a vulnerability

Do not report vulnerabilities or disclose secrets in a public issue. Use GitHub's private vulnerability reporting for this repository if it is enabled. If it is unavailable, contact the repository owner through the GitHub profile and include only the minimum information needed to reproduce the issue; do not attach real campaign data.

The availability of private vulnerability reporting and repository security settings has not been verified by this session.

## Data handling

Checked-in campaign workbooks must contain synthetic test data only. Keep real campaign, employee, cashier, and transaction data on authorized local systems. If sensitive data is suspected in a commit or artifact, do not copy it into an issue or report; notify the owner privately and follow the organization's incident and credential-rotation process.

## Release status

Static checks and workbook package tests do not establish that VBA compiles or that the macro safely operates in desktop Excel. Production status is governed by `docs/RELEASE_CHECKLIST.md`.
