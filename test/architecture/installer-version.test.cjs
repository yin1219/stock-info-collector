const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');

const metadata = { version: '2.3.45', productName: '股市記者小幫手', author: 'Stock Reporter Assistant' };

async function fixture(withVersion = true) {
  const RE = await import('resedit');
  const root = await fs.mkdtemp(path.join(os.tmpdir(), 'reporter-version-test-'));
  const file = path.join(root, 'setup.exe');
  const exe = RE.NtExecutable.createEmpty(false, false);
  const resources = RE.NtExecutableResource.from(exe);
  const payload = Buffer.from('CAB fixture payload \u0000\uffff');
  resources.entries.push({ type: 10, id: 'PAYLOAD', lang: 1033, codepage: 0, bin: Uint8Array.from(payload).buffer });
  if (withVersion) for (const lang of [1033, 1028]) {
    const info = RE.Resource.VersionInfo.createEmpty();
    info.lang = lang;
    info.setFileVersion(11, 0, 26100, 9949, lang);
    info.setProductVersion(11, 0, 26100, 9949, lang);
    info.setStringValues({ lang, codepage: 1200 }, { ProductName: 'Windows', FileDescription: 'Win32 Cabinet Self-Extractor', OriginalFilename: 'WEXTRACT.EXE' });
    info.outputToResourceEntries(resources.entries);
  }
  resources.outputResource(exe);
  exe.setExtraData(Buffer.from('additional overlay bytes'));
  await fs.writeFile(file, Buffer.from(exe.generate()));
  return { RE, root, file, payload };
}

test('windows-distribution / outer installer metadata / updates all languages and fixed versions without changing the payload', async () => {
  const { stampInstallerVersion } = require('../../scripts/installer-version.cjs');
  const { RE, root, file, payload } = await fixture();
  try {
    await stampInstallerVersion(file, metadata);
    const exe = RE.NtExecutable.from(await fs.readFile(file));
    const resources = RE.NtExecutableResource.from(exe);
    const versions = RE.Resource.VersionInfo.fromEntries(resources.entries);
    assert.equal(versions.length, 2);
    for (const info of versions) {
      assert.equal(info.fixedInfo.fileVersionMS, 0x00020003);
      assert.equal(info.fixedInfo.fileVersionLS, 45 * 65536);
      assert.equal(info.fixedInfo.productVersionMS, 0x00020003);
      assert.equal(info.fixedInfo.productVersionLS, 45 * 65536);
      for (const lang of info.getAllLanguagesForStringValues()) {
        const strings = info.getStringValues(lang);
        assert.equal(strings.FileVersion, '2.3.45');
        assert.equal(strings.ProductVersion, '2.3.45');
        assert.equal(strings.ProductName, metadata.productName);
        assert.equal(strings.FileDescription, `${metadata.productName} 安裝程式`);
        assert.equal(strings.OriginalFilename, 'StockReporterAssistantSetup.exe');
      }
    }
    assert.deepEqual(Buffer.from(resources.entries.find(e => e.type === 10).bin), payload);
    assert.equal(Buffer.from(exe.getExtraData()).toString(), 'additional overlay bytes');
    await stampInstallerVersion(file, { ...metadata, version: '3.0.1' });
    const next = RE.Resource.VersionInfo.fromEntries(RE.NtExecutableResource.from(RE.NtExecutable.from(await fs.readFile(file))).entries);
    assert.equal(next[0].fixedInfo.fileVersionMS, 0x00030000);
    assert.equal(next[0].fixedInfo.fileVersionLS, 65536);
  } finally { await fs.rm(root, { recursive: true, force: true }); }
});

test('windows-distribution / outer installer metadata / creates missing version data and rejects invalid metadata without touching the file', async () => {
  const { stampInstallerVersion } = require('../../scripts/installer-version.cjs');
  const { RE, root, file } = await fixture(false);
  try {
    const original = await fs.readFile(file);
    for (const version of ['1.0', '1.2.3-beta', '65536.1.0']) {
      await assert.rejects(stampInstallerVersion(file, { ...metadata, version }), /version/i);
      assert.deepEqual(await fs.readFile(file), original);
    }
    await stampInstallerVersion(file, metadata);
    const infos = RE.Resource.VersionInfo.fromEntries(RE.NtExecutableResource.from(RE.NtExecutable.from(await fs.readFile(file))).entries);
    assert.equal(infos.length, 1);
    assert.equal(infos[0].getStringValues({ lang: 1033, codepage: 1200 }).ProductName, metadata.productName);
  } finally { await fs.rm(root, { recursive: true, force: true }); }
});

test('windows-distribution / outer installer metadata / refuses to publish or report success when stamping rejects', async () => {
  const vm = require('node:vm');
  const scriptDir = path.resolve(__dirname, '../../scripts');
  const source = await fs.readFile(path.join(scriptDir, 'wrap-windows-installer.cjs'), 'utf8');
  const temp = path.join(os.tmpdir(), 'reporter-wrapper-fake-root');
  const stage = path.join(temp, 'reporter-installer-wrap-fake');
  const copied = [];
  const logs = [];
  let cleaned = false;
  const fakeFs = {
    readFileSync: name => name.endsWith('package.json') ? JSON.stringify(metadata) : 'fixture preflight script',
    existsSync: () => true, realpathSync: value => value, mkdtempSync: () => stage,
    copyFileSync: (from, to) => copied.push(to), writeFileSync() {}, rmSync() { cleaned = true; },
  };
  const fakeProcess = { platform: 'win32', argv: ['node', 'wrapper'], env: { SystemRoot: 'C:\\Windows' } };
  await vm.runInNewContext(source, {
    __dirname: scriptDir, process: fakeProcess,
    console: { log: value => logs.push(value), error: value => logs.push(value), warn: value => logs.push(value) },
    require(name) {
      if (name === 'node:fs') return fakeFs;
      if (name === 'node:os') return { tmpdir: () => temp };
      if (name === 'node:path') return path;
      if (name === 'node:child_process') return { execFileSync() {} };
      if (name === './installer-version.cjs') return { async stampInstallerVersion() { throw new Error('resource write failed'); } };
      throw new Error(`Unexpected dependency ${name}`);
    },
  });
  assert.equal(fakeProcess.exitCode, 1);
  assert.equal(cleaned, true);
  assert.equal(copied.length, 1);
  assert.ok(copied[0].startsWith(stage));
  assert.ok(logs.some(message => message.includes('resource write failed')));
  assert.ok(!logs.some(message => message.includes('Interactive installer preflight wrapped')));
});
