import test from 'node:test';
import assert from 'node:assert/strict';

// Read-only sandbox regression tests. Use short-lived access tokens via environment only; never redirect to production or log bearer tokens.
const BASE = 'https://ast-reports-pentest.littleredatom.workers.dev';
const TOKENS = {
  none: process.env.PT_NONE_ACCESS_TOKEN,
  vp: process.env.PT_VP_ACCESS_TOKEN,
  readonly: process.env.PT_READONLY_ACCESS_TOKEN,
  readwrite: process.env.PT_READWRITE_ACCESS_TOKEN,
  final: process.env.PT_FINAL_ACCESS_TOKEN,
  super: process.env.PT_SUPER_ACCESS_TOKEN,
};
async function get(path, token) {
  const response = await fetch(`${BASE}${path}`, {
    headers: { Authorization: `Bearer ${token}` },
    redirect: 'error',
  });
  const body = await response.json().catch(() => null);
  return { status: response.status, body };
}
function requireToken(role) {
  const token = TOKENS[role];
  if (!token) throw new Error(`Missing ${role} token environment variable; see README`);
  return token;
}

test('F-01: role-less user must not enumerate reports', async () => {
  const result = await get('/reports', requireToken('none'));
  assert.equal(result.status, 403, 'Expected denial; baseline observed 200 with 22 reports');
});
for (const role of ['none', 'vp']) {
  for (const id of [4, 5, 13]) {
    test(`F-02: ${role} cannot retrieve photos for report ${id}`, async () => {
      const token = requireToken(role);
      const detail = await get(`/reports/${id}`, token);
      assert.equal(detail.status, 403, 'Test prerequisite: report details must be inaccessible');
      const photos = await get(`/reports/${id}/photos`, token);
      assert.equal(photos.status, 403, `Expected denial; baseline observed 200 and 2 photo records for report ${id}`);
    });
  }
}
test('F-02: role-less user cannot retrieve report 1 photos', async () => {
  const token = requireToken('none');
  assert.equal((await get('/reports/1', token)).status, 403);
  assert.equal((await get('/reports/1/photos', token)).status, 403);
});
test('VP control: Latin America report 1 is accessible', async () => {
  const token = requireToken('vp');
  assert.equal((await get('/reports/1', token)).status, 200);
  assert.equal((await get('/reports/1/photos', token)).status, 200);
});

// Additional role-isolation checks. Only GET endpoints without known write side effects.
// In particular, GET /reports/:id/share-links is excluded because it can clean expired KV entries.
const year = 2026; // Fixed synthetic-data baseline year.
for (const role of ['readonly', 'readwrite', 'super']) {
  test(`${role}: can list reports`, async () => {
    const r = await get('/reports', requireToken(role));
    assert.equal(r.status, 200);
    assert.ok(Array.isArray(r.body?.items), 'Expected report list');
    assert.ok(r.body.items.some(item => String(item.id) === '13'), 'Expected cross-area report 13');
  });
  test(`${role}: can read cross-area report 13`, async () => {
    assert.equal((await get('/reports/13', requireToken(role))).status, 200);
  });
  test(`${role}: can read project requests`, async () => {
    assert.equal((await get('/project-requests', requireToken(role))).status, 200);
  });
  test(`${role}: can read all area budgets`, async () => {
    const r = await get(`/area-budgets?year=${year}`, requireToken(role));
    assert.equal(r.status, 200);
    assert.ok(Array.isArray(r.body?.areas) && r.body.areas.length > 1, 'Expected multiple areas');
  });
  test(`${role}: recycle-bin access matches role`, async () => {
    const r = await get('/reports/recycle-bin', requireToken(role));
    assert.equal(r.status, role === 'super' ? 200 : 403);
  });
}

test('FinalApproval: cannot read a report detail without reporting role', async () => {
  assert.equal((await get('/reports/13', requireToken('final'))).status, 403);
});
test('FinalApproval: report listing must not disclose report records', async () => {
  const r = await get('/reports', requireToken('final'));
  assert.ok(r.status === 403 || (r.status === 200 && Array.isArray(r.body?.items) && r.body.items.length === 0),
    'Expected denial or empty list; any report records indicate unintended disclosure');
});
test('FinalApproval: can list workflow-scoped project requests', async () => {
  const r = await get('/project-requests', requireToken('final'));
  assert.equal(r.status, 200);
  assert.ok(Array.isArray(r.body?.items), 'Expected request list');
  assert.ok(r.body.items.every(item => ['Pending Final Approval', 'Approved', 'Denied', 'Denied Pending Changes'].includes(item.status)),
    'Unexpected workflow status visible to FinalApproval');
});
test('FinalApproval: cannot access unrestricted area budgets', async () => {
  assert.equal((await get(`/area-budgets?year=${year}`, requireToken('final'))).status, 403);
});
test('FinalApproval: cannot access recycle bin', async () => {
  assert.equal((await get('/reports/recycle-bin', requireToken('final'))).status, 403);
});
