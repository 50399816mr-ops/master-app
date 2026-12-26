'use strict';
// Pure file-IO helpers for the EXE shell — no Electron imports, unit-testable in Node.
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const DEFAULT_EXCEL_NAME = 'بيانات_مواعيد_استلام_الشركات.xlsx';

function hashBuffer(buf) {
  return crypto.createHash('sha256').update(buf).digest('hex');
}

// Is a directory actually writable? Probe with a temp file (Windows ACLs can
// make accessSync lie, e.g. Program Files for a standard user).
function isWritableDir(dir) {
  try {
    fs.mkdirSync(dir, { recursive: true });
    const probe = path.join(dir, '.cs-write-probe-' + process.pid);
    fs.writeFileSync(probe, 'x');
    fs.unlinkSync(probe);
    return true;
  } catch (e) { return false; }
}

// Validate a user-configured Excel path before trusting it (QA A3).
// A stale path (moved folder, removed drive, other install) must NOT silently
// override the beside-EXE file, and must NOT be recreated at the old location.
// Rules: .xlsx extension; if the file exists it must be a regular file; the
// parent directory must already exist (we never invent a missing tree for a
// configured path) and must be writable. A missing file inside an existing
// writable folder is fine — it will be created on first save.
function validateConfiguredPath(configuredPath, opts) {
  const o = opts || {};
  const writable = typeof o.isWritableDir === 'function' ? o.isWritableDir : isWritableDir;
  if (typeof configuredPath !== 'string' || !configuredPath.trim()) {
    return { ok: false, reason: 'empty' };
  }
  if (path.extname(configuredPath).toLowerCase() !== '.xlsx') {
    return { ok: false, reason: 'not-xlsx' };
  }
  const dir = path.dirname(path.resolve(configuredPath));
  let dirStat = null;
  try { dirStat = fs.statSync(dir); } catch (e) { /* missing */ }
  if (!dirStat || !dirStat.isDirectory()) {
    return { ok: false, reason: 'parent-missing' };
  }
  try {
    const st = fs.statSync(configuredPath);
    if (!st.isFile()) return { ok: false, reason: 'not-a-file' };
  } catch (e) { /* file does not exist yet — acceptable */ }
  if (!writable(dir)) return { ok: false, reason: 'parent-not-writable' };
  return { ok: true, reason: null };
}

// Detailed resolution so the main process can warn the renderer instead of
// switching data files silently (QA A3/A4). Returns:
// {
//   path, source: 'configured'|'beside-exe'|'documents-fallback'|'dev',
//   configuredPath, configuredRejected, configuredRejectReason,
//   fallbackUsed, fallbackWritable, rescuedFromBesideExe,
//   staleFallbackWarning, besideExePath, fallbackPath
// }
// staleFallbackWarning: beside-EXE folder is read-only, BOTH a beside-EXE
// file and a Documents fallback exist, and the beside-EXE copy is newer —
// the fallback is used but may be older than the stranded copy. We never
// overwrite either copy automatically; the renderer should warn the user.
function resolveExcelPathDetailed(opts) {
  const o = opts || {};
  const writable = typeof o.isWritableDir === 'function' ? o.isWritableDir : isWritableDir;
  const result = {
    path: null,
    source: null,
    configuredPath: o.configuredPath || null,
    configuredRejected: false,
    configuredRejectReason: null,
    fallbackUsed: false,
    fallbackWritable: null,
    rescuedFromBesideExe: false,
    staleFallbackWarning: false,
    besideExePath: null,
    fallbackPath: o.fallbackDir ? path.join(o.fallbackDir, DEFAULT_EXCEL_NAME) : null
  };

  if (o.configuredPath) {
    const v = validateConfiguredPath(o.configuredPath, o);
    if (v.ok) {
      result.path = o.configuredPath;
      result.source = 'configured';
      return result;
    }
    result.configuredRejected = true;
    result.configuredRejectReason = v.reason;
    // fall through to the default beside-EXE / fallback logic below
  }

  let dir;
  let dev = false;
  if (o.portableDir) dir = o.portableDir;
  else if (o.isPackaged && o.exePath) dir = path.dirname(o.exePath);
  else { dir = o.devDir || process.cwd(); dev = true; }
  const beside = path.join(dir, DEFAULT_EXCEL_NAME);
  result.besideExePath = beside;

  if (o.fallbackDir && !writable(dir)) {
    const fallback = result.fallbackPath;
    result.fallbackUsed = true;
    result.source = 'documents-fallback';
    result.path = fallback;
    result.fallbackWritable = writable(o.fallbackDir);
    try {
      const besideExists = fs.existsSync(beside);
      const fallbackExists = fs.existsSync(fallback);
      if (besideExists && !fallbackExists) {
        // Rescue an existing data file stranded in the read-only folder.
        fs.mkdirSync(o.fallbackDir, { recursive: true });
        fs.copyFileSync(beside, fallback);
        result.rescuedFromBesideExe = true;
      } else if (besideExists && fallbackExists) {
        const besideMtime = fs.statSync(beside).mtimeMs;
        const fallbackMtime = fs.statSync(fallback).mtimeMs;
        if (besideMtime > fallbackMtime) result.staleFallbackWarning = true;
      }
    } catch (e) { /* renderer will surface read/write errors */ }
    return result;
  }

  result.path = beside;
  result.source = dev ? 'dev' : 'beside-exe';
  return result;
}

// Default data file: beside the EXE (portable dir wins), project folder in dev.
// Installed into a non-writable folder (e.g. Program Files): fall back to
// Documents/Master-Leader-Schedule so saving never silently fails.
// Kept as a string-returning wrapper for compatibility; prefer the detailed
// variant when warnings need to reach the user.
function resolveDefaultExcelPath(opts) {
  return resolveExcelPathDetailed(opts).path;
}

function loadConfig(configPath) {
  try {
    const raw = fs.readFileSync(configPath, 'utf8');
    const cfg = JSON.parse(raw);
    return (cfg && typeof cfg === 'object') ? cfg : {};
  } catch (e) {
    return {};
  }
}

function saveConfig(configPath, cfg) {
  fs.mkdirSync(path.dirname(configPath), { recursive: true });
  const tmp = configPath + '.tmp-' + process.pid;
  fs.writeFileSync(tmp, JSON.stringify(cfg, null, 2), 'utf8');
  fs.renameSync(tmp, configPath);
}

function readFileInfo(filePath) {
  try {
    const st = fs.statSync(filePath);
    return { exists: true, size: st.size, mtimeMs: st.mtimeMs, path: filePath, name: path.basename(filePath) };
  } catch (e) {
    return { exists: false, size: 0, mtimeMs: null, path: filePath, name: path.basename(filePath) };
  }
}

function readFileBase64(filePath) {
  const info = readFileInfo(filePath);
  if (!info.exists) return { ...info, base64: '', hash: null };
  const buf = fs.readFileSync(filePath);
  return { ...info, size: buf.length, base64: buf.toString('base64'), hash: hashBuffer(buf) };
}

// Binary read for very large workbooks: no base64 inflation (+33% memory/time).
function readFileBytes(filePath) {
  const info = readFileInfo(filePath);
  if (!info.exists) return { ...info, bytes: new Uint8Array(0), hash: null };
  const buf = fs.readFileSync(filePath);
  return { ...info, size: buf.length, bytes: new Uint8Array(buf), hash: hashBuffer(buf) };
}

// An .xlsx is a ZIP archive: it must start with the local-file-header
// signature PK\x03\x04. Reject empty/garbage payloads BEFORE touching the
// data file (QA C1 support: an empty base64 string must fail loudly here,
// never truncate or replace the workbook).
function validateXlsxBuffer(buf) {
  if (!buf || !buf.length) {
    return { ok: false, error: 'بيانات فارغة: لم تصل أي بيانات Excel (base64 فارغ) — لم يُكتب شيء في ملف Excel' };
  }
  if (buf.length < 4 || buf[0] !== 0x50 || buf[1] !== 0x4b || buf[2] !== 0x03 || buf[3] !== 0x04) {
    return { ok: false, error: 'بيانات Excel غير صالحة: لا تبدأ بتوقيع ZIP/XLSX (PK) — لم يُكتب شيء في ملف Excel' };
  }
  return { ok: true, error: null };
}

// Atomic write: temp file in same directory + fsync + rename.
// Keeps a .bak copy of the previous file before overwriting (only if content differs).
function atomicWriteFile(filePath, buf) {
  const dir = path.dirname(filePath);
  fs.mkdirSync(dir, { recursive: true });
  const newHash = hashBuffer(buf);
  let backupMade = false;
  if (fs.existsSync(filePath)) {
    // لا نقرأ الملف القديم كاملاً إن اختلف الحجم أصلاً (بيانات ضخمة)
    const oldSize = fs.statSync(filePath).size;
    if (oldSize !== buf.length || hashBuffer(fs.readFileSync(filePath)) !== newHash) {
      fs.copyFileSync(filePath, filePath + '.bak');
      backupMade = true;
    }
  }
  const tmp = path.join(dir, '.' + path.basename(filePath) + '.tmp-' + process.pid + '-' + Date.now());
  const fd = fs.openSync(tmp, 'w');
  try {
    fs.writeFileSync(fd, buf);
    fs.fsyncSync(fd);
  } finally {
    fs.closeSync(fd);
  }
  try {
    fs.renameSync(tmp, filePath);
  } catch (e) {
    // Windows: rename over an existing/open file can fail; fall back to copy+unlink.
    try { fs.copyFileSync(tmp, filePath); } finally { try { fs.unlinkSync(tmp); } catch (e2) {} }
  }
  const info = readFileInfo(filePath);
  return { ...info, hash: newHash, backupMade };
}

module.exports = {
  DEFAULT_EXCEL_NAME,
  hashBuffer,
  resolveDefaultExcelPath,
  resolveExcelPathDetailed,
  validateConfiguredPath,
  validateXlsxBuffer,
  loadConfig,
  saveConfig,
  readFileInfo,
  readFileBase64,
  readFileBytes,
  atomicWriteFile,
  isWritableDir
};
