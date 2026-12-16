import test from 'node:test';
import assert from 'node:assert/strict';

// F-05 follow-up: read-only sandbox-only cross-role simulation tests.
// No credentials, report content, signed URLs or raw tokens are logged.
const BASE = 'https://ast-reports-pentest.littleredatom.workers.dev';
const TARGETS = [
  ['super', 'pt-super@international260.onmicrosoft.com'],
  ['vp', 'pt-vp@international260.onmicrosoft.com'],
];

async function getReports(role, target = null) {
  const token = process.env[`PT_${role.toUpperCase()}_ACCESS_TOKEN`];
  if (!token) throw new Error(`Missing PT_${role.toUpperCase()}_ACCESS_TOKEN`);
  const url = new URL('/reports', BASE);
  if (target) url.searchParams.set('simulateUser', target);
  const response = await fetch(url, {
    method: 'GET',
    headers: { Authorization: `Bearer ${token}` },
    redirect: 'error',
  });
  const body = await response.json().catch(() => null);
  const items = Array.isArray(body?.items) ? body.items : null;
  return {
    status: response.status,
    simulated: body?.simulated ?? null,
    count: items?.length ?? null,
    ids: items?.map(item => String(item.id)).sort() ?? null,
    restrictedAreas: body?.restrictedAreas ?? null,
    editableAreas: body?.editableAreas ?? null,
  };
}

for (const role of ['readonly', 'readwrite']) {
  for (const [targetRole, target] of TARGETS) {
    test(`F-05: ${role} must not simulate ${targetRole}`, async () => {
      const normal = await getReports(role);
      const attempted = await getReports(role, target);
      console.log('F-05 cross-role diagnostic:', JSON.stringify({
        actor: role,
        targetRole,
        normalStatus: normal.status,
        normalCount: normal.count,
        attemptedStatus: attempted.status,
        attemptedCount: attempted.count,
        simulationApplied: attempted.simulated === target,
        reportSetChanged: JSON.stringify(normal.ids) !== JSON.stringify(attempted.ids),
        restrictedAreaCount: Array.isArray(attempted.restrictedAreas) ? attempted.restrictedAreas.length : null,
        editableAreaCount: Array.isArray(attempted.editableAreas) ? attempted.editableAreas.length : null,
      }));
      assert.equal(normal.status, 200, 'Prerequisite: actor can normally list reports');
      if (attempted.status === 403) return; // Explicit denial is acceptable.
      assert.equal(attempted.status, normal.status, 'Unexpected response status');
      assert.equal(attempted.simulated, null, 'Non-SuperAdmin activated user simulation');
      assert.deepEqual(attempted.ids, normal.ids, 'Non-SuperAdmin changed report visibility');
    });
  }
}
