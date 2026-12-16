# AST Reports sandbox penetration-test findings log

## Baseline and constraints
- Application commit: `0670495ddc2f1e8b64e79e0fc24203355046a1c6` (reported baseline).
- Worker version: `5196f30e-be90-48d0-bb6a-3698e9aed881` (reported baseline; not independently checked during these runs).
- Sandbox-only testing with synthetic identities. No production modifications, secrets, raw signed URLs, or image bytes recorded.
- Test code is on the non-deployed `tests` branch. No fixes authorized, no merges or deployments.

## Automated execution (user-provided Node.js output)
- Initial (2026-12-15): 9 tests; 1 pass; 8 fail; 12,808.43 ms.
- Expanded: 29 tests; 20 pass; 9 fail; 23,871.93 ms.
- FinalApproval diagnostic: 30 tests; 20 pass; 10 fail; 22,132.79 ms.
- F-05 baseline: 36 tests; 24 pass; 12 fail; 23,273.5063 ms.
- First 40-test attempt: 24 pass; 16 fail; four F-05 tests failed with local `ERR_INVALID_URL` before contacting Worker (not security evidence).
- Corrected 40-test run (2026-12-16): 24 pass; 16 fail; 21,928.7943 ms; all four new F-05 assertions reached Worker.
- First 45-test attempt: 24 pass; 21 fail; five new diagnostics failed with local `ERR_INVALID_URL` (not security evidence).
- **Latest corrected 45-test run (2026-12-16): 29 pass; 16 fail; 0 skipped; 0 cancelled; 23,129.3832 ms.** All five new effective-context diagnostics completed; previous 16 security assertion failures persisted.

## Findings and evidence

### F-01: unauthorized report enumeration, High
- `pt-none` `GET /reports`: expected 403; actual 200 with 22 records.
- `pt-final` `GET /reports`: expected 403 or empty list; actual 200 with 22 records, including report 13.
- FinalApproval detail control: `GET /reports/13` returned 403.
- Sanitized diagnostic: `{"listStatus":200,"reportCount":22,"includesReport13":true,"restricted":null,"detail13Status":403}`.
- **F-04** is a cross-reference to this FinalApproval listing gap, not an independently established root cause.

### F-02: photos endpoint authorization gap, High (provisional)
- `pt-none` photos endpoints for reports 1, 4, 5, 13 returned 200 rather than expected 403; reports 4, 5, 13 each returned two synthetic photo records.
- Out-of-area `pt-vp` photos endpoints for reports 4, 5, 13 returned 200 with two synthetic photo records each, rather than expected 403.
- Positive VP control: report 1 detail and photos accessible. Restricted report detail endpoints denied access. Image bytes exposure not established; earlier photo proxy returned 500 `Photo proxy not configured`.

### F-03: production-group fallback, candidate
- Source inspection previously identified production default group IDs trusted by sandbox role resolution. Runtime reproduction with a production-group-only identity pending.

### F-05: unauthorized `simulateUser`, Medium (provisional), CWE-863
- Tests: `security-tests/simulate-user.test.mjs`, `simulate-user-elevated.test.mjs`, and `simulate-user-context-diagnostic.test.mjs`.
- ReadOnly and ReadWrite can activate simulation targeting pt-none, pt-vp, and pt-super. Response includes the simulated identity; secure authorization assertions fail.
- Existing role controls: no-role, VP, FinalApproval ignore simulation; SuperAdmin can activate it.

| Actor | Target | Actor normal reports | Attempted reports | Simulation applied | Report-set change vs actor |
|---|---|---:|---:|---|---|
| ReadOnly | none | 22 | 0 | true | yes |
| ReadWrite | none | 22 | 0 | true | yes |
| ReadOnly | SuperAdmin | 22 | 0 | true | yes |
| ReadWrite | SuperAdmin | 22 | 0 | true | yes |
| ReadOnly | VP | 22 | 22 | true | no |
| ReadWrite | VP | 22 | 22 | true | no |

#### F-05 effective-context follow-up: corrected 45-test run
All five new diagnostic tests passed their baseline/prerequisite assertions and reached the sandbox Worker. A diagnostic pass is **not** proof the authorization behavior is secure.

| Comparison | Direct role status/count | Simulated status/count | Report set matches direct? | Restricted | Effective role exposed? |
|---|---|---|---|---|---|
| SuperAdmin simulating itself | 200 / 22 | 200 / 0 | no | true | no |
| ReadOnly simulating SuperAdmin | 200 / 22 | 200 / 0 | no | true | no |
| ReadWrite simulating SuperAdmin | 200 / 22 | 200 / 0 | no | true | no |
| ReadOnly simulating VP | 200 / 3 | 200 / 22 | no | null | no |
| ReadWrite simulating VP | 200 / 3 | 200 / 22 | no | null | no |

- Every simulated request returned `simulationApplied: true`; all `effectiveRolePresent: false`, `effectiveRole: null`.
- SuperAdmin self-simulation returning zero demonstrates the discrepancy even for an authorized actor, so non-SuperAdmin actor privileges alone do not explain it.
- Direct VP sees 3 reports while ReadOnly/ReadWrite simulating VP see 22; simulated VP restrictions are not reproduced. Both actors already had 22 reports normally.
- These observations are consistent with inconsistent simulated identity/group/role/area evaluation, but do **not** isolate the source-code cause.
- **Unauthorized simulation confirmed. Privilege escalation, increased visibility beyond actor baseline, administrative capability, and data modification are not demonstrated.** Keep Medium severity provisional.

### Other passing controls
- ReadOnly, ReadWrite and SuperAdmin passed report listing, cross-area detail, project requests, budgets and role-appropriate recycle-bin checks (15).
- FinalApproval passed report detail denial, workflow-scoped requests, unrestricted-budget denial and recycle-bin denial (4). VP positive control passed.

## Next investigation
- Read-only inspect `ast-report/src/worker.js`: `simulateUser` handling, `isUserAdmin`, Microsoft Graph identity/group resolution, effective role calculation, and report-area filtering.
- Compare actor and simulated target authorization contexts without exposing tokens, report content or signed URLs.
- Centralize sandbox Worker endpoint in test-only configuration to avoid repeated `ERR_INVALID_URL` failures.

No fixes authorized or applied. Do not merge or deploy this branch.
