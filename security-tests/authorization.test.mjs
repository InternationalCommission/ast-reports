import test from 'node:test';
import assert from 'node:assert/strict';

// Read-only sandbox regression tests. Supply short-lived access tokens via environment only.
const BASE = 'https://ast-reports-pentest.littleredatom.workers.dev';
const TOKENS = {
  none: process.env.PT_NONE_ACCESS_TOKEN,
  vp: process.env.PT_VP_ACCESS_TOKEN,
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
