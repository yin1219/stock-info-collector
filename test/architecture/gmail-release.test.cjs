const test = require('node:test');
const assert = require('node:assert/strict');
const { readFile } = require('node:fs/promises');
const path = require('node:path');
const root = path.resolve(__dirname, '../..');
test('Gmail release / advances installer beyond 1.0.24 with matching lockfile', async () => {
  const metadata = JSON.parse(await readFile(path.join(root, 'package.json'), 'utf8'));
  const lock = JSON.parse(await readFile(path.join(root, 'package-lock.json'), 'utf8'));
  const [major, minor, patch] = metadata.version.split('.').map(Number);
  assert.ok(major > 1 || major === 1 && (minor > 0 || minor === 0 && patch > 24));
  assert.equal(lock.version, metadata.version);
  assert.equal(lock.packages[''].version, metadata.version);
});
test('Gmail release / packaged smoke clears live Gmail opt-in and verifies the shipped settings', async () => {
  const smoke = await readFile(path.join(root, 'scripts/packaged-windows-smoke.cjs'), 'utf8');
  assert.match(smoke, /delete isolatedEnv.REPORTER_TEST_LIVE_GMAIL/);
  assert.match(smoke, /getEmailNotifications/);
});
