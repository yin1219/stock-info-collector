const fs = require('node:fs/promises');

async function stampInstallerVersion(file, metadata) {
  if (!/^\d+\.\d+\.\d+(?:\.\d+)?$/.test(metadata.version ?? '')) throw new Error('Invalid installer version');
  const parts = metadata.version.split('.').map(Number);
  if (parts.some(value => value > 65535)) throw new Error('Installer version exceeds Windows version limits');
  while (parts.length < 4) parts.push(0);
  if (typeof metadata.productName !== 'string' || !metadata.productName.trim()) throw new Error('Installer product name is required');

  const RE = await import('resedit');
  // Default parsing rejects embedded signatures: metadata must be set before signing.
  const executable = RE.NtExecutable.from(await fs.readFile(file));
  const resources = RE.NtExecutableResource.from(executable);
  const versions = RE.Resource.VersionInfo.fromEntries(resources.entries);
  if (!versions.length) versions.push(RE.Resource.VersionInfo.createEmpty());
  for (const info of versions) {
    info.fixedInfo.fileVersionMS = info.fixedInfo.productVersionMS = parts[0] * 65536 + parts[1];
    info.fixedInfo.fileVersionLS = info.fixedInfo.productVersionLS = parts[2] * 65536 + parts[3];
    const languages = new Map([...info.getAvailableLanguages(), ...info.getAllLanguagesForStringValues()]
      .map(language => [`${language.lang}:${language.codepage}`, language]));
    if (!languages.size) languages.set('1033:1200', { lang: 1033, codepage: 1200 });
    for (const language of languages.values()) info.setStringValues(language, {
      FileVersion: metadata.version, ProductVersion: metadata.version,
      ProductName: metadata.productName, FileDescription: `${metadata.productName} 安裝程式`,
      CompanyName: typeof metadata.author === 'string' ? metadata.author : metadata.author?.name ?? metadata.productName,
      InternalName: 'StockReporterAssistantSetup', OriginalFilename: 'StockReporterAssistantSetup.exe',
    });
    info.outputToResourceEntries(resources.entries);
  }
  resources.outputResource(executable);
  await fs.writeFile(file, Buffer.from(executable.generate()));
}

module.exports = { stampInstallerVersion };
