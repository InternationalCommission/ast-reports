// Local-only, never commit. MSAL device-code authentication for six sandbox identities.
import { createRequire } from 'node:module';
import { spawn } from 'node:child_process';
import { resolve } from 'node:path';
const require = createRequire(import.meta.url);
let msal;
try { msal = require('@azure/msal-node'); }
catch { console.error('Install locally: npm install --no-save --package-lock=false @azure/msal-node'); process.exit(2); }
const tenant = '3e34eb62-b83a-4aa8-8ba8-d0959d15e612';
const clientId = '5a417fa7-86ce-4fe7-acc8-e3980336c556';
const scope = `api://${clientId}/Reports.Read`;
const domain = 'international260.onmicrosoft.com';
const accounts = [
  ['none', null],
  ['readonly', 'fa7ae3e8-a530-47db-a46e-409c1a0017a4'],
  ['readwrite', 'c2cc3e12-4c02-4410-81cc-9cad52f6b4f3'],
  ['vp', '94d94c1f-c1fc-41e8-9773-c118d0f6cd08'],
  ['final', '689956b2-c21a-4650-85b1-b827a5eac565'],
  ['super', '65dac612-e715-4e05-bf12-14acb8588455'],
];
const sandboxIds = new Set(accounts.map(([, id]) => id).filter(Boolean));
const productionIds = new Set([
  'a21edf30-1be1-4a2c-b13b-411e130d41e2',
  '2a94d6d7-85d8-482b-92a1-7dda91f3daba',
  'ba1c0013-5cbb-4b5a-b625-19ae165953e5',
  '2577bd66-1710-4b98-9b56-89255c743830',
  'd4776ceb-4ac7-4822-a4f8-e455d96b4328',
]);
function decodeClaims(token) {
  const part = token.split('.')[1];
  if (!part) throw new Error('Access token is not a JWT');
  return JSON.parse(Buffer.from(part, 'base64url').toString('utf8'));
}
const client = new msal.PublicClientApplication({
  auth: { clientId, authority: `https://login.microsoftonline.com/${tenant}` },
  cache: { cachePlugin: { beforeCacheAccess: async () => {}, afterCacheAccess: async () => {} } },
});
const tokens = {};
for (const [role, expectedGroup] of accounts) {
  const username = `pt-${role}@${domain}`;
  console.log(`\nAuthenticate as ${username}; verify the identity on the Microsoft sign-in page.`);
  let result;
  try {
    result = await client.acquireTokenByDeviceCode({
      scopes: [scope],
      deviceCodeCallback: (response) => console.log(response.message),
    });
  } catch (error) {
    console.error(`Authentication failed for ${username}: ${error.errorCode || error.name || 'unknown error'}`);
    process.exit(2);
  }
  const actual = result?.account?.username?.toLowerCase();
  if (actual !== username) {
    console.error(`Account mismatch for ${role}; expected ${username}, received ${actual || 'unknown'}. Aborting.`);
    process.exit(2);
  }
  let claims;
  try { claims = decodeClaims(result.accessToken); }
  catch { console.error(`Unable to inspect JWT claims for ${role}. Aborting.`); process.exit(2); }
  const groups = Array.isArray(claims.groups) ? claims.groups.map(x => String(x).toLowerCase()) : null;
  if (!groups) {
    console.error(`No complete groups claim for ${role}; group overage or token configuration may apply. Aborting.`);
    process.exit(2);
  }
  const matchedSandbox = groups.filter(id => sandboxIds.has(id));
  const matchedProduction = groups.filter(id => productionIds.has(id));
  const correct = expectedGroup ? matchedSandbox.length === 1 && matchedSandbox[0] === expectedGroup : matchedSandbox.length === 0;
  if (!correct || matchedProduction.length) {
    console.error(`Group isolation check failed for ${role}: sandbox group match count=${matchedSandbox.length}; production reporting group match count=${matchedProduction.length}. Aborting.`);
    process.exit(2);
  }
  tokens[`PT_${role.toUpperCase()}_ACCESS_TOKEN`] = result.accessToken;
  console.log(`Verified ${username}: intended sandbox group ${expectedGroup ? 'present' : 'absent'}, production reporting groups absent.`);
}
console.log('\nAll six identities verified. Running existing read-only authorization tests.');
console.log('Note: the current suite exercises only pt-none and pt-vp; the other roles are verified but not yet covered by assertions.');
const child = spawn(process.execPath, [
  '--test',
  resolve('security-tests/authorization.test.mjs'),
  resolve('security-tests/finalapproval-diagnostic.mjs')
], {
  stdio: 'inherit', shell: false, env: { ...process.env, ...tokens },
});
child.on('error', error => { console.error(`Test launch failed: ${error.message}`); process.exitCode = 2; });
child.on('exit', code => { process.exitCode = code ?? 2; });
