# AST Reports sandbox security regression tests

**Non-deployed tests branch only.** Baseline: application commit `0670495ddc2f1e8b64e79e0fc24203355046a1c6`; Worker version `5196f30e-be90-48d0-bb6a-3698e9aed881` (user-reported). These tests intentionally express secure expected behavior and should FAIL against the vulnerable baseline. No writes or image-byte requests are performed.

## Scope and safety
- Fixed sandbox Worker host; never point at production.
- Read-only GET requests only; synthetic report IDs 1, 4, 5, 13.
- No credentials, bearer tokens, signed photo URLs, or raw responses in source or logs.
- Do not merge this branch, deploy it, or enable it in production CI.
- Tests require two independently acquired, short-lived sandbox access tokens with `Reports.Read` audience/scope: `pt-none` (no AST role) and `pt-vp` (Latin America VP). Set environment variables `PT_NONE_ACCESS_TOKEN` and `PT_VP_ACCESS_TOKEN` in the local shell without printing them. Do not commit tokens or persist them in files.

## Run
Node.js 20+ with built-in test runner: `node --test security-tests/authorization.test.mjs`.

## Recorded manual evidence (2026-12-15)
F-01: pt-none `GET /reports` -> 200 with 22 non-recycled reports; `GET /reports/13` -> 403. Expected /reports: 403.
F-02: pt-none `GET /reports/{1,4,5,13}` -> 403 each; `GET /reports/{1,4,5,13}/photos` -> 200 and two synthetic photo records each. VP: report 1 detail/photos -> 200/200; reports 4, 5, 13 detail/photos -> 403/200 with two photo records each. Expected photos on inaccessible reports: 403.
Photo proxy returned 500 `Photo proxy not configured`; actual image bytes not proven exposed.

Automated tests have not been executed against the sandbox yet. Preserve status and response evidence from future runs without recording token or signed URL values.
