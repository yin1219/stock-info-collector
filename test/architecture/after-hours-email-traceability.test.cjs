const { readFile, readdir } = require('node:fs/promises');
const path = require('node:path');
const test = require('node:test');
const assert = require('node:assert/strict');
const root = path.resolve(__dirname, '../..');

test('after-hours email / every Scenario has unique evidence and live acceptance is explicit', async () => {
  const spec = await readFile(path.join(root, 'openspec/changes/add-after-hours-gmail-notifications/specs/after-hours-email/spec.md'), 'utf8');
  const matrix = await readFile(path.join(root, 'docs/after-hours-email-traceability.md'), 'utf8');
  const scenarios = [...spec.matchAll(/^#### Scenario: (.+)$/gm)].map(match => match[1].trim());
  const rows = matrix.split(/\r?\n/).filter(line => line.startsWith('| ')).slice(2).map(line => line.split('|').slice(1, -1).map(cell => cell.trim()));
  assert.equal(rows.length, scenarios.length);
  for (const name of scenarios) {
    const matches = rows.filter(row => row[0] === name);
    assert.equal(matches.length, 1, name);
    assert.ok(matches[0][1].includes('.test.') || matches[0][1].includes('.spec.'), name);
  }
  const files = (await readdir(path.join(root, 'test'), { recursive: true })).map(file => path.basename(file));
  for (const match of matrix.matchAll(/([A-Za-z][A-Za-z-]+\.(?:test\.tsx?|spec\.ts))/g)) {
    assert.ok(files.includes(match[1]), `Evidence file must exist: ${match[1]}`);
  }
  assert.match(rows.find(row => row[0] === '測試寄信與手機確認')[2], /Manual accepted/);
});
