# AST Reports sandbox penetration-test findings log

## Baseline and constraints
- Application commit: `0670495ddc2f1e8b64e79e0fc24203355046a1c6` (reported baseline).
- Worker version: `5196f30e-be90-48d0-bb6a-3698e9aed881` (reported baseline; not independently checked during these runs).
- Sandbox-only testing; no production modifications, secrets, or raw signed URLs recorded.
- Test source: `security-tests/authorization.test.mjs` and `security-tests/finalapproval-diagnostic.mjs` on non-deployed `tests` branch.

## Automated execution (user-provided Node.js output, 2026-12-15)
- Initial baseline: **9 tests; 1 pass; 8 failures; 0 skipped; 0 cancelled; 12,808.43 ms**.
- Authentication succeeded for `pt-none@international260.onmicrosoft.com` and `pt-vp@international260.onmicrosoft.com` using local device-code helper. Earlier URL parsing failures were resolved before this run.
- Expanded suite after six test identities were verified: **29 tests; 20 passes; 9 failures; 23,871.93 ms**.
- Latest run after correcting diagnostic URL locally: **30 tests; 20 passes; 10 failures; 0 skipped; 0 cancelled; 22,132.79 ms**.
- The nine authorization failures in the 29-test suite were F-01 (1), F-02 (7), and FinalApproval enumeration (1). The 30th diagnostic independently failed its secure assertion after obtaining valid HTTP responses.

| Finding | Identity | Request | Expected | Actual | Outcome |
|---|---|---|---|---|---|
| F-01 | pt-none | `GET /reports` | 403 | 200 | Fails secure assertion |
| F-02 | pt-none | `GET /reports/1/photos` | 403 | 200 | Fails secure assertion |
| F-02 | pt-none | `GET /reports/4/photos` | 403 | 200 | Fails secure assertion |
| F-02 | pt-none | `GET /reports/5/photos` | 403 | 200 | Fails secure assertion |
| F-02 | pt-none | `GET /reports/13/photos` | 403 | 200 | Fails secure assertion |
| F-02 | pt-vp | `GET /reports/4/photos` | 403 | 200 | Fails secure assertion |
| F-02 | pt-vp | `GET /reports/5/photos` | 403 | 200 | Fails secure assertion |
| F-02 | pt-vp | `GET /reports/13/photos` | 403 | 200 | Fails secure assertion |
| F-01 / F-04 cross-reference | pt-final | `GET /reports` | 403 or empty list | 200, 22 records | Fails secure assertion |
| Control | pt-final | `GET /reports/13` | 403 | 403 | Passed |
| Control | pt-vp | `GET /reports/1` and `GET /reports/1/photos` | 200 each | 200 each | Passed |

### FinalApproval diagnostic (user-provided sanitized output)
`{"listStatus":200,"reportCount":22,"includesReport13":true,"restricted":null,"detail13Status":403}`

This confirms the same report-list authorization gap under FinalApproval, even though single-report detail access is denied. Track as **F-01 additional affected role**; retain **F-04** as a cross-reference, not a separate root-cause count, pending remediation analysis.

### Other passing checks
ReadOnly, ReadWrite and SuperAdmin each passed five read-only checks for report listing, cross-area detail, project requests, area budgets and role-appropriate recycle-bin access (15 passes). FinalApproval passed report detail denial, workflow-scoped project request listing, unrestricted area-budget denial, and recycle-bin denial (4 passes). VP positive control passed (1 pass).

Prerequisite report-detail access assertions for F-02 passed: restricted details returned 403. Earlier manual tests reported two synthetic photo records on each tested photos endpoint. Automated tests assert HTTP status, not photo counts or image bytes. Photo proxy previously returned 500 `Photo proxy not configured`; image content exposure is unconfirmed.

## Findings status
- **F-01, High:** Confirmed and reproduced automatically for both no-role and FinalApproval identities. Each can enumerate 22 reports.
- **F-02, High (provisional):** Confirmed and reproduced automatically. Photos endpoint lacks object-level authorization for no-role and out-of-area VP identities.
- **F-03, candidate:** Source inspection confirms production default group IDs remain trusted by sandbox role resolution; runtime reproduction with a production-group-only identity pending.
- **F-04, cross-reference to F-01:** FinalApproval report enumeration, demonstrated by sanitized diagnostic; no distinct root cause established.

No fixes authorized or applied. Do not merge or deploy this branch.
