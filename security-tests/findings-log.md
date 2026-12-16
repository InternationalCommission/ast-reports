# AST Reports sandbox penetration-test findings log

## Baseline and constraints
- Application commit: `0670495ddc2f1e8b64e79e0fc24203355046a1c6` (reported baseline).
- Worker version: `5196f30e-be90-48d0-bb6a-3698e9aed881` (reported baseline; not independently checked during these runs).
- Sandbox-only testing; no production modifications, secrets, or raw signed URLs recorded.
- Tests run against sandbox with synthetic identities; test code is on the non-deployed `tests` branch.

## Automated execution (user-provided Node.js output)
- Initial baseline (2026-12-15): **9 tests; 1 pass; 8 failures; 0 skipped; 0 cancelled; 12,808.43 ms**.
- Authentication succeeded for sandbox no-role and VP accounts using a local device-code helper. Earlier URL parsing failures were resolved before this run.
- Expanded suite after six test identities were verified: **29 tests; 20 passes; 9 failures; 23,871.93 ms**.
- Diagnostic URL corrected: **30 tests; 20 passes; 10 failures; 0 skipped; 0 cancelled; 22,132.79 ms**.
- Subsequent F-05 baseline: **36 tests; 24 passes; 12 failures; 23,273.5063 ms**.
- First expanded F-05 run: **40 tests; 24 passes; 16 failures**, but four new tests failed locally with `ERR_INVALID_URL` before contacting the Worker; not evidence of a vulnerability.
- **Latest user-provided run (2026-12-16): 40 tests; 24 passes; 16 failures; 0 skipped; 0 cancelled; 21,928.7943 ms.** All four expanded F-05 requests reached the Worker and failed their security assertions.

| Finding | Identity | Request | Expected | Actual | Outcome |
|---|---|---|---|---|---|
| F-01 | pt-none | `GET /reports` | 403 | 200, 22 records | Fails secure assertion |
| F-02 | pt-none | `GET /reports/1/photos` | 403 | 200 | Fails secure assertion |
| F-02 | pt-none | `GET /reports/4/photos` | 403 | 200, 2 photo records | Fails secure assertion |
| F-02 | pt-none | `GET /reports/5/photos` | 403 | 200, 2 photo records | Fails secure assertion |
| F-02 | pt-none | `GET /reports/13/photos` | 403 | 200, 2 photo records | Fails secure assertion |
| F-02 | pt-vp | `GET /reports/4/photos` | 403 | 200, 2 photo records | Fails secure assertion |
| F-02 | pt-vp | `GET /reports/5/photos` | 403 | 200, 2 photo records | Fails secure assertion |
| F-02 | pt-vp | `GET /reports/13/photos` | 403 | 200, 2 photo records | Fails secure assertion |
| F-01 / F-04 cross-reference | pt-final | `GET /reports` | 403 or empty list | 200, 22 records | Fails secure assertion |
| Control | pt-final | `GET /reports/13` | 403 | 403 | Passed |
| Control | pt-vp | `GET /reports/1` and `GET /reports/1/photos` | 200 each | 200 each | Passed |

### FinalApproval diagnostic (user-provided sanitized output)
`{"listStatus":200,"reportCount":22,"includesReport13":true,"restricted":null,"detail13Status":403}`

This confirms the same report-list authorization gap under FinalApproval, even though single-report detail access is denied. Track as **F-01 additional affected role**; retain **F-04** as a cross-reference, not a separate root-cause count, pending remediation analysis.

### F-05: unauthorized user simulation (2026-12-16)
Read-only sandbox tests: `security-tests/simulate-user.test.mjs` and `security-tests/simulate-user-elevated.test.mjs`. The expected security boundary is that only SuperAdmin may activate `simulateUser`.

| Actor | Simulated target | Normal status/count | Attempt status/count | Simulation applied | Report set changed | Other sanitized fields |
|---|---|---|---|---|---|---|
| ReadOnly | pt-none | 200 / 22 | 200 / 0 | true | yes | `restricted: true` |
| ReadWrite | pt-none | 200 / 22 | 200 / 0 | true | yes | `restricted: true` |
| ReadOnly | pt-super | 200 / 22 | 200 / 0 | true | yes | `restrictedAreaCount: null`, `editableAreaCount: null` |
| ReadOnly | pt-vp | 200 / 22 | 200 / 22 | true | no | `restrictedAreaCount: null`, `editableAreaCount: 0` |
| ReadWrite | pt-super | 200 / 22 | 200 / 0 | true | yes | `restrictedAreaCount: null`, `editableAreaCount: null` |
| ReadWrite | pt-vp | 200 / 22 | 200 / 22 | true | no | `restrictedAreaCount: null`, `editableAreaCount: 0` |

The server response identifies the simulated target for both non-SuperAdmin actors. Control checks: no-role, VP, and FinalApproval did not activate simulation; SuperAdmin did activate simulation to pt-none. The four new cross-role assertions failed because the simulated identity was present, not because of URL parsing or transport errors.

**Assessment:** F-05 confirmed, **Medium (provisional)**, CWE-863 Incorrect Authorization. Unauthorized invocation of simulation is proven. **Privilege escalation, expanded report visibility, administrative actions, and data modification are not demonstrated.** Direct SuperAdmin can list 22 reports while simulation targeting pt-super returns zero; investigate target identity/group resolution and effective authorization context before inferring the reason. VP simulation returned 22 records, unchanged from the actor baseline, so the simulated identity marker alone does not prove target-role permissions were applied.

### Other passing checks
ReadOnly, ReadWrite and SuperAdmin each passed five read-only checks for report listing, cross-area detail, project requests, area budgets and role-appropriate recycle-bin access (15 passes). FinalApproval passed report detail denial, workflow-scoped project request listing, unrestricted area-budget denial, and recycle-bin denial (4 passes). VP positive control passed (1 pass). Existing role simulation controls passed for no-role, VP, FinalApproval, and SuperAdmin.

Prerequisite report-detail access assertions for F-02 passed: restricted details returned 403. The latest automated logs report two synthetic photo records for each tested report 4, 5, and 13 endpoint. Photo proxy previously returned 500 `Photo proxy not configured`; image bytes exposure remains unconfirmed.

## Findings status
- **F-01, High:** Confirmed and reproduced automatically for both no-role and FinalApproval identities. Each can enumerate 22 reports.
- **F-02, High (provisional):** Confirmed and reproduced automatically. Photos endpoint lacks object-level authorization for no-role and out-of-area VP identities; image bytes exposure not established.
- **F-03, candidate:** Source inspection confirms production default group IDs remain trusted by sandbox role resolution; runtime reproduction with a production-group-only identity pending.
- **F-04, cross-reference to F-01:** FinalApproval report enumeration, demonstrated by sanitized diagnostic; no distinct root cause established.
- **F-05, Medium (provisional):** Confirmed unauthorized `simulateUser` activation by ReadOnly and ReadWrite targeting none, VP, and SuperAdmin. No proven privilege escalation; simulated SuperAdmin report count discrepancy requires investigation.

## Next investigation
- Compare direct pt-super and simulated pt-super response context using sanitized, read-only diagnostics (status, report IDs/count, effective role if exposed, restricted/editable area counts).
- Determine whether simulation changes backend authorization or only response metadata; do not log tokens, secrets, signed URLs, or raw report contents.
- Keep the sandbox Worker URL centralized in test configuration to avoid invalid-URL failures.

No fixes authorized or applied. Do not merge or deploy this branch.
