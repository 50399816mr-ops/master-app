'use strict';
const assert = require('assert');
const fs = require('fs');
const os = require('os');
const path = require('path');
const {
  DEFAULT_EXCEL_NAME, resolveDefaultExcelPath, resolveExcelPathDetailed,
  validateConfiguredPath, validateXlsxBuffer, loadConfig, saveConfig,
  readFileInfo, readFileBase64, atomicWriteFile, hashBuffer
} = require('../fileIO');

const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'ml-exe-test-'));
let passed = 0;
function check(name, fn) { fn(); passed++; console.log('ok -', name); }

check('default path beside portable exe', () => {
  assert.strictEqual(
    resolveDefaultExcelPath({ portableDir: 'C:\\App', isPackaged: true, exePath: 'C:\\Temp\\x.exe' }),
    path.join('C:\\App', DEFAULT_EXCEL_NAME));
});
check('default path beside installed exe', () => {
  assert.strictEqual(
    resolveDefaultExcelPath({ isPackaged: true, exePath: '/opt/app/Master-Leader-Schedule.exe' }),
    path.join('/opt/app', DEFAULT_EXCEL_NAME));
});
const cfgDir = fs.mkdtempSync(path.join(os.tmpdir(), 'ml-exe-cfg-'));
check('valid configured path wins', () => {
  const configured = path.join(cfgDir, 'my.xlsx');
  assert.strictEqual(resolveDefaultExcelPath({ configuredPath: configured, portableDir: '/x' }), configured);
  const d = resolveExcelPathDetailed({ configuredPath: configured, portableDir: '/x' });
  assert.strictEqual(d.source, 'configured');
  assert.strictEqual(d.configuredRejected, false);
});
check('stale configured path is rejected, beside-exe used (QA A3)', () => {
  const stale = path.join(cfgDir, 'moved-away', 'my.xlsx'); // parent missing
  const d = resolveExcelPathDetailed({ configuredPath: stale, portableDir: cfgDir });
  assert.strictEqual(d.configuredRejected, true);
  assert.strictEqual(d.configuredRejectReason, 'parent-missing');
  assert.strictEqual(d.path, path.join(cfgDir, DEFAULT_EXCEL_NAME));
  assert.strictEqual(fs.existsSync(path.join(cfgDir, 'moved-away')), false); // never recreated
});
check('configured path validation: extension / not-a-file / unwritable', () => {
  assert.strictEqual(validateConfiguredPath(path.join(cfgDir, 'my.xls')).reason, 'not-xlsx');
  assert.strictEqual(validateConfiguredPath(cfgDir).reason, 'not-xlsx');
  const dirAsFile = path.join(cfgDir, 'dir.xlsx');
  fs.mkdirSync(dirAsFile);
  assert.strictEqual(validateConfiguredPath(dirAsFile).reason, 'not-a-file');
  assert.strictEqual(
    validateConfiguredPath(path.join(cfgDir, 'my.xlsx'), { isWritableDir: () => false }).reason,
    'parent-not-writable');
  assert.strictEqual(validateConfiguredPath('').reason, 'empty');
});
check('read-only beside-exe: stale Documents fallback warns (QA A4)', () => {
  const besideDir = fs.mkdtempSync(path.join(os.tmpdir(), 'ml-exe-beside-'));
  const fbDir = fs.mkdtempSync(path.join(os.tmpdir(), 'ml-exe-fallback-'));
  const beside = path.join(besideDir, DEFAULT_EXCEL_NAME);
  const fallback = path.join(fbDir, DEFAULT_EXCEL_NAME);
  fs.writeFileSync(fallback, 'older');
  fs.writeFileSync(beside, 'newer');
  const past = new Date(Date.now() - 60000);
  fs.utimesSync(fallback, past, past);
  const writable = (d) => d === fbDir; // beside dir read-only
  const d = resolveExcelPathDetailed({ portableDir: besideDir, fallbackDir: fbDir, isWritableDir: writable });
  assert.strictEqual(d.path, fallback);
  assert.strictEqual(d.source, 'documents-fallback');
  assert.strictEqual(d.staleFallbackWarning, true);
  assert.strictEqual(fs.readFileSync(fallback, 'utf8'), 'older'); // neither copy overwritten
  assert.strictEqual(fs.readFileSync(beside, 'utf8'), 'newer');
  fs.rmSync(besideDir, { recursive: true, force: true });
  fs.rmSync(fbDir, { recursive: true, force: true });
});
check('read-only beside-exe: stranded file rescued to Documents', () => {
  const besideDir = fs.mkdtempSync(path.join(os.tmpdir(), 'ml-exe-beside-'));
  const fbDir = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'ml-exe-fb-')), 'Master-Leader-Schedule');
  fs.writeFileSync(path.join(besideDir, DEFAULT_EXCEL_NAME), 'stranded');
  const writable = (d) => d !== besideDir;
  const d = resolveExcelPathDetailed({ portableDir: besideDir, fallbackDir: fbDir, isWritableDir: writable });
  assert.strictEqual(d.rescuedFromBesideExe, true);
  assert.strictEqual(d.staleFallbackWarning, false);
  assert.strictEqual(fs.readFileSync(d.path, 'utf8'), 'stranded');
  fs.rmSync(besideDir, { recursive: true, force: true });
});
check('xlsx buffer validation: empty and non-PK rejected (QA C1)', () => {
  assert.strictEqual(validateXlsxBuffer(Buffer.alloc(0)).ok, false);
  assert.strictEqual(validateXlsxBuffer(null).ok, false);
  assert.strictEqual(validateXlsxBuffer(Buffer.from('hello-excel')).ok, false);
  assert.strictEqual(validateXlsxBuffer(Buffer.from([0x50, 0x4b, 0x03])).ok, false);
  assert.strictEqual(validateXlsxBuffer(Buffer.from([0x50, 0x4b, 0x03, 0x04, 1, 2])).ok, true);
});
check('dev path is project folder', () => {
  assert.strictEqual(resolveDefaultExcelPath({ devDir: '/proj' }), path.join('/proj', DEFAULT_EXCEL_NAME));
});

const cfgPath = path.join(dir, 'userData', 'config.json');
check('config roundtrip + missing config', () => {
  assert.deepStrictEqual(loadConfig(cfgPath), {});
  saveConfig(cfgPath, { excelPath: '/data/a.xlsx' });
  assert.strictEqual(loadConfig(cfgPath).excelPath, '/data/a.xlsx');
});

const xl = path.join(dir, 'sub', DEFAULT_EXCEL_NAME);
check('read missing file', () => {
  const r = readFileBase64(xl);
  assert.strictEqual(r.exists, false);
  assert.strictEqual(r.base64, '');
});
check('atomic write creates file, no tmp left', () => {
  const res = atomicWriteFile(xl, Buffer.from('hello-excel'));
  assert.strictEqual(fs.readFileSync(xl, 'utf8'), 'hello-excel');
  assert.strictEqual(res.hash, hashBuffer(Buffer.from('hello-excel')));
  assert.strictEqual(res.backupMade, false);
  assert.ok(!fs.readdirSync(path.dirname(xl)).some(f => f.includes('.tmp-')));
});
check('overwrite keeps .bak of previous content', () => {
  const res = atomicWriteFile(xl, Buffer.from('version-2'));
  assert.strictEqual(res.backupMade, true);
  assert.strictEqual(fs.readFileSync(xl, 'utf8'), 'version-2');
  assert.strictEqual(fs.readFileSync(xl + '.bak', 'utf8'), 'hello-excel');
});
check('identical rewrite makes no new backup churn', () => {
  const res = atomicWriteFile(xl, Buffer.from('version-2'));
  assert.strictEqual(res.backupMade, false);
  assert.strictEqual(fs.readFileSync(xl + '.bak', 'utf8'), 'hello-excel');
});
check('read base64 roundtrip + info', () => {
  const r = readFileBase64(xl);
  assert.strictEqual(Buffer.from(r.base64, 'base64').toString(), 'version-2');
  assert.ok(r.mtimeMs > 0 && r.size === 9);
  assert.strictEqual(readFileInfo(xl).exists, true);
});

fs.rmSync(dir, { recursive: true, force: true });
fs.rmSync(cfgDir, { recursive: true, force: true });
console.log('\n' + passed + ' fileIO tests passed');
