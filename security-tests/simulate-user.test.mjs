import test from 'node:test';
import assert from 'node:assert/strict';

// Read-only tests against the fixed sandbox Worker. Never print tokens or report contents.
const BASE = 'https://ast-reports-pentest.littleredatom.workers.dev';
const TARGET = 'pt-none@international260.onmicrosoft.com';
const roles = ['none', 'readonly', 'readwrite', 'vp', 'final', 'super'];

async function probe(role, simulated) {
  const token = process.env[`PT_${role.toUpperCase()}_ACCESS_TOKEN`];
  if (!token) throw new Error(`Missing sandbox token for ${role}`);
  const path = simulated ? `/reports?simulateUser=${encodeURIComponent(TARGET)}` : '/reports';
  const response = await fetch(BASE + path, {
    method: 'GET', headers: { Authorization: `Bearer ${token}` }, redirect: 'error',
  });
  const body = await response.json().catch(() => null);
  return {
    status: response.status,
    simulated: body?.simulated ?? null,
    restricted: body?.restricted ?? null,
    count: Array.isArray(body?.items) ? body.items.length : null,
    ids: Array.isArray(body?.items) ? body.items.map(x => String(x.id)).sort() : null,
  };
}

for (const role of roles) {
  test(`simulateUser: ${role} authorization boundary`, async () => {
    const [normal, attempted] = await Promise.all([probe(role, false), probe(role, true)]);
    // Sanitized diagnostic: status and counts only; no report payloads or credentials.
    console.log('simulateUser diagnostic:', JSON.stringify({ role,
      normalStatus: normal.status, normalCount: normal.count,
      attemptedStatus: attempted.status, attemptedCount: attempted.count,
      simulationApplied: attempted.simulated === TARGET,
      restricted: attempted.restricted,
    }));
    if (role === 'super') {
      assert.equal(attempted.status, 200, 'SuperAdmin should be permitted to simulate');
      assert.equal(attempted.simulated, TARGET, 'Expected simulation identity marker');
      assert.equal(attempted.count, 0, 'Role-less target must have no simulated report access');
    } else {
      // Denial is acceptable. Otherwise the parameter must have no effect.
      if (attempted.status === 403) return;
      assert.equal(attempted.status, normal.status, 'Unexpected HTTP status change');
      assert.equal(attempted.simulated, null, 'Non-SuperAdmin must not activate simulation');
      assert.deepEqual(attempted.ids, normal.ids, 'Non-SuperAdmin must not change visible reports');
    }
  });
}
