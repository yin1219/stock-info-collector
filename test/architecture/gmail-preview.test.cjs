const test = require('node:test');
const assert = require('node:assert/strict');
const { spawnSync } = require('node:child_process');
const { mkdir, rm } = require('node:fs/promises');
const { randomUUID } = require('node:crypto');
const path = require('node:path');
const os = require('node:os');
test('Gmail preview / reuses only an explicitly selected isolated temporary profile', async () => {
  const profile = path.join(os.tmpdir(), 'stock-reporter-dev-preview-' + randomUUID().replaceAll('-', ''));
  await mkdir(profile);
  const script = path.resolve('scripts/launch-dev-preview.ps1');
  const validate = target => spawnSync('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', script, '-ValidateOnly', '-PreviewDataDirectory', target], { encoding: 'utf8' });
  try {
    const valid = validate(profile); assert.equal(valid.status, 0, valid.stderr);
    assert.match(valid.stdout, /DEV_PREVIEW_LAUNCHER_OK/);
    const invalid = validate(process.cwd()); assert.notEqual(invalid.status, 0);
    assert.match(invalid.stderr, /isolated temporary preview/);
  } finally { await rm(profile, { recursive: true, force: true }); }
});
