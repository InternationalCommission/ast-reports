# AST Reports sandbox penetration-test findings log

## Baseline and constraints
- Application commit: `0670495ddc2f1e8b64e79e0fc24203355046a1c6` (reported baseline).
- Worker version: `5196f30e-be90-48d0-bb6a-3698e9aed881` (reported baseline; not independently checked during this run).
- Sandbox-only testing; no production modifications, secrets, or raw signed URLs recorded.
- Test source: `security-tests/authorization.test.mjs` on non-deployed `tests` branch.

## Automated execution (user-provided Node.js output, 2026-12-15)
- Runner: Node.js built-in test runner, Windows local path `security-tests\\authorization.test.mjs`.
- Total: **9 tests; 1 pass; 8 failures; 0 skipped; 0 cancelled; duration 12,808.43 ms**.
- Authentication succeeded for `pt-none@international260.onmicrosoft.com` and `pt-vp@international260.onmicrosoft.com` using local device-code helper. Earlier URL parsing failures were resolved before this run.
- Failures below are HTTP authorization assertion mismatches (`actual 200`, `expected 403`), not transport or token errors.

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
| Control | pt-vp | `GET /reports/1` and `GET /reports/1/photos` | 200 each | 200 each | Passed |

Prerequisite report-detail access assertions for F-02 passed: restricted details returned 403. Earlier manual tests reported two synthetic photo records on each tested photos endpoint. Automated tests assert HTTP status, not counts or image bytes. Photo proxy previously returned 500 `Photo proxy not configured`; image content exposure is unconfirmed.

## Findings status
- **F-01, High:** Confirmed and reproduced automatically. No-role user can enumerate reports.
- **F-02, High (provisional):** Confirmed and reproduced automatically. Photos endpoint lacks object-level authorization for no-role and out-of-area VP identities.
- **F-03, candidate:** Production default Entra group IDs may grant sandbox roles. Code review and safe reproduction pending.

No fixes authorized or applied. Do not merge or deploy this branch.
