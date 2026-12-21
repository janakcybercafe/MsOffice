import test from 'node:test';
import assert from 'node:assert/strict';
import { DEFAULT_CONFIG } from '../data/officeCatalog';
import {
  buildQueryString,
  buildRepositoryFiles,
  escapePsSingleQuoted,
  escapeXml,
  generateConfigurationXml,
  generateIrmCommand,
  generateOfficePs1,
  normalizeBaseUrl,
  parseQueryParams,
  sanitizeConfig,
  validateConfig,
} from './officeGenerator';
import { buildZipBytes, crc32 } from './zipBuilder';

test('escapeXml encodes special XML characters safely', () => {
  assert.equal(escapeXml(`A&B <"C"> 'D'`), `A&amp;B &lt;&quot;C&quot;&gt; &apos;D&apos;`);
});

test('escapePsSingleQuoted neutralizes quotes and newlines', () => {
  assert.equal(escapePsSingleQuoted("Janak's\r\nCafe"), "Janak''s  Cafe");
});

test('sanitizeConfig locks Volume edition to its required PerpetualVL channel', () => {
  const sanitized = sanitizeConfig({
    edition: 'ProPlus2024Volume',
    channel: 'Current',
    arch: '64',
    language: 'hi-in',
  });
  assert.equal(sanitized.channel, 'PerpetualVL2024');
  assert.equal(sanitized.language, 'hi-in');
});

test('sanitizeConfig drops unknown edition, language, and excluded app IDs', () => {
  const sanitized = sanitizeConfig({
    edition: 'FakeEvilSuite" /><Evil',
    language: 'xx-evil',
    excludeApps: ['Word', 'InjectedApp'],
    addons: ['VisioPro2024Volume', 'BadAddon'],
  });
  assert.equal(sanitized.edition, DEFAULT_CONFIG.edition);
  assert.equal(sanitized.language, DEFAULT_CONFIG.language);
  assert.deepEqual(sanitized.excludeApps, ['Word']);
  assert.deepEqual(sanitized.addons, ['VisioPro2024Volume']);
});

test('generateConfigurationXml includes selected product, channel, language, and exclusions', () => {
  const xml = generateConfigurationXml({
    ...DEFAULT_CONFIG,
    edition: 'ProPlus2021Volume',
    channel: 'PerpetualVL2021',
    arch: '32',
    language: 'en-gb',
    excludeApps: ['Teams', 'Access'],
    addons: ['VisioPro2021Volume'],
    removeMsi: true,
    updatesEnabled: false,
    displayLevel: 'None',
  });
  assert.match(xml, /OfficeClientEdition="32"/);
  assert.match(xml, /Channel="PerpetualVL2021"/);
  assert.match(xml, /<Product ID="ProPlus2021Volume">/);
  assert.match(xml, /<Language ID="en-gb" \/>/);
  assert.match(xml, /<ExcludeApp ID="Teams" \/>/);
  assert.match(xml, /<ExcludeApp ID="Access" \/>/);
  assert.match(xml, /<Product ID="VisioPro2021Volume">/);
  assert.match(xml, /<Updates Enabled="FALSE" \/>/);
  assert.match(xml, /<Display Level="None" AcceptEULA="TRUE" \/>/);
  assert.match(xml, /<RemoveMSI \/>/);
});

test('generateConfigurationXml produces clean uninstall XML in uninstall mode', () => {
  const xml = generateConfigurationXml({ ...DEFAULT_CONFIG, mode: 'uninstall' });
  assert.match(xml, /<Remove All="TRUE" \/>/);
  assert.doesNotMatch(xml, /<Add /);
});

test('validateConfig flags invalid PIDKEY and all-excluded core apps', () => {
  const issues = validateConfig({
    ...DEFAULT_CONFIG,
    excludeApps: ['Word', 'Excel', 'PowerPoint', 'Outlook', 'OneNote', 'Access', 'Publisher'],
    pidKey: 'BAD-KEY',
  });
  assert.ok(issues.some((i) => i.level === 'error' && i.message.includes('core Office')));
  assert.ok(issues.some((i) => i.level === 'error' && i.message.includes('XXXXX-XXXXX')));
});

test('validateConfig warns on Office 2016 EOL and mismatched addon channel', () => {
  const issues = validateConfig({
    ...DEFAULT_CONFIG,
    edition: 'ProPlusRetail',
    channel: 'Current',
    addons: ['VisioPro2024Volume'],
  });
  assert.ok(issues.some((i) => i.level === 'warning' && i.message.includes('Office 2016')));
  assert.ok(issues.some((i) => i.level === 'warning' && i.message.includes('PerpetualVL2024')));
});

test('parseQueryParams and buildQueryString round-trip accurately', () => {
  const config = sanitizeConfig({
    ...DEFAULT_CONFIG,
    edition: 'O365ProPlusRetail',
    channel: 'MonthlyEnterprise',
    arch: '32',
    language: 'hi-in',
    excludeApps: ['Teams', 'Bing'],
    addons: ['ProjectProRetail'],
    displayLevel: 'None',
    removeMsi: false,
  });
  const qs = buildQueryString(config, false);
  const queryObj = Object.fromEntries(new URLSearchParams(qs).entries());
  const parsed = sanitizeConfig({ ...DEFAULT_CONFIG, ...parseQueryParams(queryObj) });
  assert.equal(parsed.edition, 'O365ProPlusRetail');
  assert.equal(parsed.channel, 'MonthlyEnterprise');
  assert.equal(parsed.arch, '32');
  assert.equal(parsed.language, 'hi-in');
  assert.deepEqual(parsed.excludeApps.sort(), ['Bing', 'Teams']);
  assert.deepEqual(parsed.addons, ['ProjectProRetail']);
  assert.equal(parsed.displayLevel, 'None');
  assert.equal(parsed.removeMsi, false);
});

test('generateIrmCommand formats interactive and custom URLs safely', () => {
  assert.equal(
    generateIrmCommand('https://janakcybercafe.com/'),
    'irm https://janakcybercafe.com/office.ps1 | iex',
  );
  const custom = generateIrmCommand('https://janakcybercafe.com', {
    ...DEFAULT_CONFIG,
    edition: 'HomeStudent2021Retail',
    channel: 'Current',
  }, true);
  assert.match(custom, /^irm "https:\/\/janakcybercafe\.com\/office\.ps1\?.*edition=HomeStudent2021Retail.*" \| iex$/);
  assert.equal(normalizeBaseUrl('javascript:alert(1)'), 'https://janakcybercafe.com');
});

test('generateOfficePs1 includes official Microsoft ODT URL and signature verification', () => {
  const ps1 = generateOfficePs1(DEFAULT_CONFIG, 'https://janakcybercafe.com', true);
  assert.match(ps1, /id=49117/);
  assert.match(ps1, /Get-AuthenticodeSignature/);
  assert.match(ps1, /Microsoft Corporation/);
  assert.match(ps1, /\$UsePreset = \$false/);
  assert.match(ps1, /Janak Cyber Cafe/);
});

test('buildRepositoryFiles returns complete recreated repo with raw files', () => {
  const files = buildRepositoryFiles(DEFAULT_CONFIG, 'https://janakcybercafe.com');
  const paths = files.map((f) => f.path);
  assert.ok(paths.includes('README.md'));
  assert.ok(paths.includes('office.ps1'));
  assert.ok(paths.includes('Download-ODT.ps1'));
  assert.ok(paths.includes('Uninstall-Office.ps1'));
  assert.ok(paths.includes('configs/office-2024-ltsc.xml'));
  assert.ok(paths.includes('configs/o365-proplus.xml'));
  assert.ok(paths.includes('LICENSE'));
});

test('buildZipBytes creates valid ZIP signature and accurate CRC32', () => {
  assert.equal(crc32(new TextEncoder().encode('123456789')), 0xcbf43926);
  const zip = buildZipBytes([
    { name: 'test/office.ps1', content: 'Write-Host "Hello"' },
    { name: 'test/config.xml', content: '<Configuration />' },
  ]);
  const view = new DataView(zip.buffer, zip.byteOffset, zip.byteLength);
  assert.equal(view.getUint32(0, true), 0x04034b50); // Local file header magic
  assert.equal(view.getUint32(zip.length - 22, true), 0x06054b50); // EOCD magic
  assert.equal(view.getUint16(zip.length - 12, true), 2); // 2 entries
});
