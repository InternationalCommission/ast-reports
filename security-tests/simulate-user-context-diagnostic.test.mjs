import test from 'node:test';
import assert from 'node:assert/strict';

// F-05 diagnostic only: GET requests to the fixed sandbox Worker.
// Uses short-lived tokens already supplied by the local in-memory test session.
// Never print tokens, response bodies, report IDs, or signed URLs.
const BASE = 'https://ast-reports-pentest.littleredatom.workers.dev';
const SUPER = 'pt-super@international260.onmicrosoft.com';
const VP = 'pt-vp@international260.onmicrosoft.com';

async function reports(actor, simulated = null) {
  const token = process.env[`PT_${actor.toUpperCase()}_ACCESS_TOKEN`];
  if (!token) throw new Error(`Missing in-memory sandbox token for ${actor}`);
  const url = new URL('/reports', BASE);
  if (simulated) url.searchParams.set('simulateUser', simulated);
  const response = await fetch(url, {
    method: 'GET',
    headers: { Authorization: `Bearer ${token}` },
    redirect: 'error',
    signal: AbortSignal.timeout(15000),
  });
  const body = await response.json().catch(() => null);
  const items = Array.isArray(body?.items) ? body.items : null;
  const ids = items?.map(x => String(x.id)).sort() ?? null;
  return {
    status: response.status,
    ids,
    count: ids?.length ?? null,
    simulated: body?.simulated ?? null,
    restricted: typeof body?.restricted === 'boolean' ? body.restricted : null,
    restrictedAreaCount: Array.isArray(body?.restrictedAreas) ? body.restrictedAreas.length : null,
    editableAreaCount: Array.isArray(body?.editableAreas) ? body.editableAreas.length : null,
    // Only use an explicit role field if the endpoint exposes it. Never infer role from marker.
    effectiveRolePresent: typeof body?.effectiveRole === 'string',
    effectiveRole: typeof body?.effectiveRole === 'string' &&
      ['none', 'readonly', 'readwrite', 'vp', 'super', 'final'].includes(body.effectiveRole.toLowerCase())
      ? body.effectiveRole.toLowerCase() : null,
  };
}

function diagnostic(label, direct, simulated, target) {
  const directIds = direct.ids;
  const simulatedIds = simulated.ids;
  const comparable = Array.isArray(directIds) && Array.isArray(simulatedIds);
  console.log('F-05 effective-context diagnostic:', JSON.stringify({
    case: label,
    directStatus: direct.status,
    directCount: direct.count,
    attemptedStatus: simulated.status,
    attemptedCount: simulated.count,
    simulationApplied: simulated.simulated === target,
    reportSetMatchesDirect: comparable ? JSON.stringify(directIds) === JSON.stringify(simulatedIds) : null,
    restricted: simulated.restricted,
    restrictedAreaCount: simulated.restrictedAreaCount,
    editableAreaCount: simulated.editableAreaCount,
    effectiveRolePresent: simulated.effectiveRolePresent,
    effectiveRole: simulated.effectiveRole,
  }));
}

// These are observations, not assertions that an existing vulnerability has been fixed.
// A mismatch or unauthorized simulation is logged, not misclassified as a test harness failure.
test('F-05 diagnostic: direct SuperAdmin versus authorized SuperAdmin simulation of SuperAdmin', async () => {
  const [direct, simulated] = await Promise.all([
    reports('super'), reports('super', SUPER),
  ]);
  diagnostic('super->super', direct, simulated, SUPER);
  assert.equal(direct.status, 200, 'Direct SuperAdmin baseline unavailable');
  assert.ok(Array.isArray(direct.ids), 'Direct SuperAdmin report list missing');
});

for (const actor of ['readonly', 'readwrite']) {
  test(`F-05 diagnostic: ${actor} simulating SuperAdmin compared with direct SuperAdmin`, async () => {
    const [direct, simulated] = await Promise.all([
      reports('super'), reports(actor, SUPER),
    ]);
    diagnostic(`${actor}->super`, direct, simulated, SUPER);
    assert.equal(direct.status, 200, 'Direct SuperAdmin baseline unavailable');
    assert.ok(Array.isArray(direct.ids), 'Direct SuperAdmin report list missing');
  });
  test(`F-05 diagnostic: ${actor} simulating VP compared with direct VP`, async () => {
    const [direct, simulated] = await Promise.all([
      reports('vp'), reports(actor, VP),
    ]);
    diagnostic(`${actor}->vp`, direct, simulated, VP);
    assert.equal(direct.status, 200, 'Direct VP baseline unavailable');
    assert.ok(Array.isArray(direct.ids), 'Direct VP report list missing');
  });
}
