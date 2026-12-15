import test from 'node:test';
import assert from 'node:assert/strict';

// Read-only F-04 diagnostic; do not print tokens, report data, or signed URLs.
const BASE = 'https://ast-reports-pentest.littleredatom.workers.dev';
test('F-04 diagnostic: FinalApproval report list versus detail access', async () => {
  const token = process.env.PT_FINAL_ACCESS_TOKEN;
  if (!token) throw new Error('Missing PT_FINAL_ACCESS_TOKEN; use local authentication helper');
  const headers = { Authorization: `Bearer ${token}` };
  const [list, detail] = await Promise.all([
    fetch(`${BASE}/reports`, { headers, redirect: 'error' }),
    fetch(`${BASE}/reports/13`, { headers, redirect: 'error' }),
  ]);
  const body = await list.json().catch(() => null);
  const items = Array.isArray(body?.items) ? body.items : null;
  const result = {
    listStatus: list.status,
    reportCount: items?.length ?? null,
    includesReport13: items?.some(item => String(item.id) === '13') ?? null,
    restricted: body?.restricted ?? null,
    detail13Status: detail.status,
  };
  console.log('F-04 sanitized diagnostic:', JSON.stringify(result));
  assert.equal(detail.status, 403, 'Prerequisite: FinalApproval must not access report 13 detail');
  assert.ok(list.status === 403 || (list.status === 200 && items?.length === 0),
    'Unexpected report enumeration by FinalApproval');
});
