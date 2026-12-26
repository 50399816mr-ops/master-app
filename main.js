'use strict';
/*
 * مواعيد استلام الشركات - MASTER LEADER — EXE shell (Electron)
 * - Local HTTP server on 127.0.0.1 (stable origin for localStorage/print/PWA bits)
 * - Native Excel bridge: the .xlsx file beside the EXE is the source of truth.
 *   Every save in the app writes it immediately (atomic + .bak).
 *   On startup the renderer reads it back; external edits are watched.
 */
const { app, BrowserWindow, ipcMain, dialog, shell } = require('electron');
const path = require('path');
const fs = require('fs');
const http = require('http');
const {
  resolveExcelPathDetailed, validateConfiguredPath, validateXlsxBuffer,
  loadConfig, saveConfig,
  readFileInfo, readFileBase64, readFileBytes, atomicWriteFile, hashBuffer
} = require('./fileIO');
const { buildAccessFile } = require('./accessExport');
const { createScheduleServer } = require('./serverCore');
const { readShared, writeShared } = require('./sharedFile');
const os = require('os');
const crypto = require('crypto');

const APP_DIR = path.join(__dirname, 'app');
const BASE_PORT = 17322; // مختلف عن market (17321) ليعمل التطبيقان معاً

let mainWindow = null;
let server = null;
let excelPath = null;        // CONFIRMED data file (persisted in config.json)
let excelPathInfo = null;    // resolution details/warnings for the renderer
let pendingExcelPath = null; // chosen in the dialog, NOT yet confirmed (QA M1)
let lastOwnHash = null;      // hash of our last write/read — suppresses watcher echo
let lastKnownMtimeMs = null;
let watchTimer = null;
let pollTimer = null;
let notifyTimer = null;

function configPath() {
  return path.join(app.getPath('userData'), 'config.json');
}

function computeExcelPath() {
  const cfg = loadConfig(configPath());
  // الملف المشترك يُستخدم كما هو ولو تعذّر الوصول إليه: لا رجوع لملف محلي
  if (cfg.shared && cfg.sharedPath) { excelPathInfo = { source: 'shared' }; return cfg.sharedPath; }
  const detailed = resolveExcelPathDetailed({
    configuredPath: cfg.excelPath || null,
    portableDir: process.env.PORTABLE_EXECUTABLE_DIR || null,
    isPackaged: app.isPackaged,
    exePath: app.getPath('exe'),
    devDir: __dirname,
    fallbackDir: path.join(app.getPath('documents'), 'Master-Leader-Schedule')
  });
  excelPathInfo = detailed;
  if (detailed.configuredRejected) {
    console.warn('[Master-Leader-Schedule] Ignoring stale configured Excel path (' +
      detailed.configuredRejectReason + '): ' + detailed.configuredPath +
      ' — using ' + detailed.path + ' instead. The stale config entry is left ' +
      'untouched until the user links a file again.');
  }
  if (detailed.staleFallbackWarning) {
    console.warn('[Master-Leader-Schedule] Beside-EXE folder is read-only and its Excel copy (' +
      detailed.besideExePath + ') is NEWER than the Documents fallback (' +
      detailed.fallbackPath + '). Using the fallback; neither copy was overwritten.');
  }
  if (detailed.fallbackUsed && detailed.fallbackWritable === false) {
    console.warn('[Master-Leader-Schedule] Documents fallback folder is not writable: ' + detailed.fallbackPath);
  }
  return detailed.path;
}

// Warning/flag fields attached to info/read/write replies so the renderer can
// surface them instead of switching data files silently (QA A3/A4).
function pathFlags() {
  const d = excelPathInfo || {};
  return {
    source: d.source || null,
    configuredRejected: !!d.configuredRejected,
    configuredRejectReason: d.configuredRejectReason || null,
    configuredPath: d.configuredPath || null,
    fallbackUsed: !!d.fallbackUsed,
    fallbackWritable: d.fallbackWritable === undefined ? null : d.fallbackWritable,
    rescuedFromBesideExe: !!d.rescuedFromBesideExe,
    staleFallbackWarning: !!d.staleFallbackWarning,
    besideExePath: d.besideExePath || null,
    fallbackPath: d.fallbackPath || null,
    pendingPath: pendingExcelPath
  };
}

function rememberState(filePath) {
  const info = readFileInfo(filePath);
  lastKnownMtimeMs = info.mtimeMs;
  if (info.exists && info.size > 0) {
    try { lastOwnHash = hashBuffer(fs.readFileSync(filePath)); } catch (e) { /* keep old */ }
  } else {
    lastOwnHash = null;
  }
  return info;
}

// ---- external-edit watcher: fs.watch on the directory + mtime poll fallback ----
function scheduleExternalNotify() {
  if (notifyTimer) return;
  notifyTimer = setTimeout(() => {
    notifyTimer = null;
    if (!excelPath) return;
    // While a link decision is pending, do not fire (and do not update the
    // remembered hash/mtime): the poll will re-detect the change afterwards.
    if (pendingExcelPath) return;
    const info = readFileInfo(excelPath);
    if (!info.exists) return;
    let h = null;
    try { h = hashBuffer(fs.readFileSync(excelPath)); } catch (e) { return; }
    if (h && h !== lastOwnHash) {
      lastOwnHash = h;
      lastKnownMtimeMs = info.mtimeMs;
      if (mainWindow && !mainWindow.isDestroyed()) {
        mainWindow.webContents.send('excel:external-change', { path: excelPath, mtimeMs: info.mtimeMs });
      }
    }
  }, 600);
}

function startWatcher() {
  stopWatcher();
  if (!excelPath) return;
  const dir = path.dirname(excelPath);
  const base = path.basename(excelPath);
  try {
    fs.mkdirSync(dir, { recursive: true });
    watchTimer = fs.watch(dir, (event, filename) => {
      if (!filename || filename === base) scheduleExternalNotify();
    });
    watchTimer.on('error', () => {});
  } catch (e) { /* poll still covers it */ }
  pollTimer = setInterval(() => {
    const info = readFileInfo(excelPath);
    if (info.exists && info.mtimeMs && lastKnownMtimeMs && info.mtimeMs !== lastKnownMtimeMs) {
      scheduleExternalNotify();
    }
  }, 1500);
}

function stopWatcher() {
  if (watchTimer) { try { watchTimer.close(); } catch (e) {} watchTimer = null; }
  if (pollTimer) { clearInterval(pollTimer); pollTimer = null; }
}

// ---- local static server (stable origin) ----
const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.webmanifest': 'application/manifest+json; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.ico': 'image/x-icon'
};

function startServer() {
  return new Promise((resolve, reject) => {
    let port = BASE_PORT;
    let attempts = 0;
    const srv = http.createServer((req, res) => {
      try {
        const urlPath = decodeURIComponent((req.url || '/').split('?')[0]);
        const rel = urlPath === '/' ? 'index.html' : urlPath.replace(/^\/+/, '');
        const filePath = path.normalize(path.join(APP_DIR, rel));
        if (filePath !== APP_DIR && !filePath.startsWith(APP_DIR + path.sep)) { res.writeHead(403); res.end(); return; }
        fs.readFile(filePath, (err, data) => {
          if (err) { res.writeHead(404); res.end('Not found'); return; }
          res.writeHead(200, {
            'Content-Type': MIME[path.extname(filePath).toLowerCase()] || 'application/octet-stream',
            'Cache-Control': 'no-cache'
          });
          res.end(data);
        });
      } catch (e) {
        res.writeHead(500); res.end();
      }
    });
    srv.on('error', (err) => {
      if (err.code === 'EADDRINUSE' && attempts < 20) {
        attempts++;
        port++;
        srv.listen(port, '127.0.0.1');
      } else {
        reject(err);
      }
    });
    srv.listen(port, '127.0.0.1', () => {
      server = srv;
      resolve(port);
    });
  });
}

function createWindow(port) {
  mainWindow = new BrowserWindow({
    width: 1360,
    height: 860,
    minWidth: 800,
    minHeight: 500,
    autoHideMenuBar: true,
    title: 'مواعيد استلام الشركات - MASTER LEADER',
    icon: path.join(__dirname, 'app', 'icon.png'), // packaged via app/**/* (build/ is not in the asar)
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true
    }
  });
  // التعرّف على حجم الشاشة: تكبير النافذة وتصغير الواجهة بنسبة المساحة المتاحة
  const fitZoom = () => {
    if (!mainWindow || mainWindow.isDestroyed()) return;
    const [w, h] = mainWindow.getContentSize();
    mainWindow.webContents.setZoomFactor(Math.max(0.6, Math.min(1, w / 1366, h / 700)));
  };
  mainWindow.maximize();
  mainWindow.on('resize', fitZoom);
  mainWindow.webContents.on('did-finish-load', fitZoom);
  mainWindow.loadURL('http://127.0.0.1:' + port + '/index.html');
  // شبكة أمان لأي تنزيل يبدأ من الصفحة (غير مسارات التصدير الصريحة أدناه):
  // حوار «حفظ باسم» واضح باسم مقترح بدل الهبوط الصامت في مجلد افتراضي،
  // وإشعار الواجهة بالنتيجة (اكتمل/أُلغي/فشل) لتأكيدها للمستخدم.
  mainWindow.webContents.session.on('will-download', (_event, item) => {
    const filename = safeExportFilename(item.getFilename());
    item.setSaveDialogOptions({
      title: 'حفظ الملف المصدَّر',
      defaultPath: exportDefaultPath(filename),
      filters: exportFilters(filename)
    });
    item.once('done', (_e, state) => {
      if (mainWindow && !mainWindow.isDestroyed()) {
        mainWindow.webContents.send('export:download-result', {
          state, filename, path: state === 'completed' ? item.getSavePath() : null
        });
      }
    });
  });
  mainWindow.webContents.setWindowOpenHandler(({ url }) => {
    if (/^https?:\/\//.test(url) && !url.startsWith('http://127.0.0.1')) shell.openExternal(url);
    return { action: 'deny' };
  });
  mainWindow.on('closed', () => { mainWindow = null; });
}

// ---- IPC: Excel bridge ----
// Link flow (QA M1 — cancel must really cancel):
//   1. excel:choose      dialog only. Returns the candidate path + its info
//                        with pending:true. NOTHING is persisted, excelPath
//                        and the watcher stay on the previously confirmed
//                        file. The candidate is remembered as pending.
//   2. excel:read        while a candidate is pending, reads the CANDIDATE
//                        (so the renderer can inspect it before deciding);
//                        otherwise reads the confirmed file. Reply carries
//                        pending:true/false so the renderer can tell.
//   3a. excel:confirm-link  renderer accepted: NOW persist config.json,
//                        switch excelPath + watcher to the candidate.
//   3b. excel:cancel-link   renderer cancelled: drop the candidate; config,
//                        excelPath and watcher are untouched, so reopening
//                        loads the old file and no save writes to the
//                        cancelled one.
//   excel:write ALWAYS writes to the confirmed file only. A write that
//   arrives while a candidate is still pending (renderer saved without
//   confirming, or saved after cancelling without calling cancel-link)
//   discards the pending candidate and writes to the confirmed file —
//   an unconfirmed/cancelled file is never written.
// ---- IPC: manual export save (Save As) ----
// كل تصدير يدوي (Excel موردين/نسخة شاملة/PDF) يمر من هنا: حوار «حفظ باسم»
// واضح باسم مقترح في مجلد التنزيلات، كتابة فعلية للملف، ورد صريح
// بالنجاح مع المسار أو بالإلغاء أو بالخطأ — لا هبوط صامت ولا نجاح كاذب.
function safeExportFilename(name) {
  const base = path.basename(String(name || '').replace(/[\\/:*?"<>|\u0000-\u001f]/g, '_')).trim();
  return base || 'تصدير.xlsx';
}
function exportDefaultPath(filename) {
  try { return path.join(app.getPath('downloads'), filename); } catch (e) { return filename; }
}
function exportFilters(filename) {
  const ext = path.extname(filename).slice(1).toLowerCase();
  const names = { xlsx: 'Excel Workbook', pdf: 'PDF', csv: 'CSV', json: 'JSON', zip: 'ZIP', txt: 'Text', accdb: 'Microsoft Access' };
  const filters = [];
  if (ext) filters.push({ name: names[ext] || ext.toUpperCase(), extensions: [ext] });
  filters.push({ name: 'كل الملفات', extensions: ['*'] });
  return filters;
}
async function chooseExportPath(filename) {
  const result = await dialog.showSaveDialog(mainWindow, {
    title: 'حفظ الملف المصدَّر',
    defaultPath: exportDefaultPath(filename),
    filters: exportFilters(filename)
  });
  if (result.canceled || !result.filePath) return null;
  return result.filePath;
}
function writeExportFile(filePath, buf) {
  const dir = path.dirname(filePath);
  fs.mkdirSync(dir, { recursive: true });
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
  if (!info.exists || info.size !== buf.length) {
    throw new Error('لم يكتمل حفظ الملف المصدَّر على القرص');
  }
  return info;
}
function registerExportIpc() {
  ipcMain.handle('export:save-file', async (event, payload) => {
    try {
      if (!mainWindow || event.sender !== mainWindow.webContents) {
        return { ok: false, canceled: false, error: 'طلب حفظ من مصدر غير معروف' };
      }
      const filename = safeExportFilename(payload && payload.filename);
      const base64 = payload && payload.base64;
      if (typeof base64 !== 'string' || !base64) {
        return { ok: false, canceled: false, filename, error: 'بيانات التصدير فارغة — لم يُحفظ شيء' };
      }
      const buf = Buffer.from(base64, 'base64');
      if (!buf.length || buf.length > 1024 * 1024 * 1024) {
        return { ok: false, canceled: false, filename, error: 'حجم بيانات التصدير غير صالح — لم يُحفظ شيء' };
      }
      const filePath = await chooseExportPath(filename);
      if (!filePath) return { ok: true, canceled: true, filename, path: null };
      const info = writeExportFile(filePath, buf);
      return { ok: true, canceled: false, filename: path.basename(filePath), path: filePath, size: info.size };
    } catch (e) {
      return { ok: false, canceled: false, error: String(e && e.message || e) };
    }
  });

  // تصدير Access حقيقي عبر محرك ACE على ويندوز + تحقق بقراءة راجعة.
  ipcMain.handle('export:save-access', async (event, payload) => {
    try {
      if (!mainWindow || event.sender !== mainWindow.webContents) {
        return { ok: false, canceled: false, error: 'طلب حفظ من مصدر غير معروف' };
      }
      const filename = safeExportFilename((payload && payload.filename) || 'تصدير.accdb');
      const filePath = await chooseExportPath(filename);
      if (!filePath) return { ok: true, canceled: true, filename, path: null };
      // PowerShell لا يقرأ من داخل app.asar: ننسخ السكربت إلى المجلد المؤقت
      const tmpDir = app.getPath('temp');
      const scriptPath = path.join(tmpDir, 'ml-accessExport-' + process.pid + '.ps1');
      fs.writeFileSync(scriptPath, fs.readFileSync(path.join(__dirname, 'accessExport.ps1')));
      const res = await buildAccessFile({ payload, targetPath: filePath, scriptPath, tmpDir });
      return { ok: true, canceled: false, filename: path.basename(filePath), path: filePath, size: res.size };
    } catch (e) {
      return { ok: false, canceled: false, error: String(e && e.message || e) };
    }
  });

  // الطباعة: PDF مؤقت يُفتح في عارض PDF الافتراضي (أسرع من نافذة طباعة ويندوز)
  ipcMain.handle('print:open-pdf', async (event, payload) => {
    try {
      if (!mainWindow || event.sender !== mainWindow.webContents) return { ok: false, error: 'طلب من مصدر غير معروف' };
      const buf = await mainWindow.webContents.printToPDF({
        printBackground: true, preferCSSPageSize: true,
        pageSize: 'A4', landscape: !!(payload && payload.landscape)
      });
      const file = path.join(app.getPath('temp'), 'مواعيد_' + Date.now() + '.pdf');
      fs.writeFileSync(file, buf);
      const err = await shell.openPath(file);
      return err ? { ok: false, error: err } : { ok: true };
    } catch (e) {
      return { ok: false, error: String(e && e.message || e) };
    }
  });

  // PDF الموردين: توليد PDF حقيقي من منطقة الطباعة الحالية ثم «حفظ باسم».
  ipcMain.handle('export:save-pdf', async (event, payload) => {
    try {
      if (!mainWindow || event.sender !== mainWindow.webContents) {
        return { ok: false, canceled: false, error: 'طلب حفظ من مصدر غير معروف' };
      }
      const filename = safeExportFilename((payload && payload.filename) || 'الموردين.pdf');
      const filePath = await chooseExportPath(filename);
      if (!filePath) return { ok: true, canceled: true, filename, path: null };
      const buf = await mainWindow.webContents.printToPDF({
        printBackground: true,
        pageSize: 'A4',
        landscape: !!(payload && payload.landscape),
        margins: { marginType: 'default' }
      });
      if (!buf || !buf.length) throw new Error('تعذّر توليد ملف PDF');
      const info = writeExportFile(filePath, buf);
      return { ok: true, canceled: false, filename: path.basename(filePath), path: filePath, size: info.size };
    } catch (e) {
      return { ok: false, canceled: false, error: String(e && e.message || e) };
    }
  });
}

function registerSharedIpc() {
  ipcMain.handle('shared:choose', async () => {
    const result = await dialog.showOpenDialog(mainWindow, {
      title: 'اختر ملف Excel المشترك على الشبكة',
      properties: ['openFile'],
      filters: [{ name: 'Excel Workbook', extensions: ['xlsx'] }]
    });
    if (result.canceled || !result.filePaths[0]) return { ok: false, canceled: true };
    const cfg = loadConfig(configPath());
    cfg.shared = true;
    cfg.sharedPath = result.filePaths[0];
    saveConfig(configPath(), cfg);
    excelPath = cfg.sharedPath;
    pendingExcelPath = null;
    excelPathInfo = { source: 'shared' };
    rememberState(excelPath);
    startWatcher();
    return { ok: true, path: excelPath };
  });
  ipcMain.handle('shared:off', async () => {
    const cfg = loadConfig(configPath());
    cfg.shared = false;
    saveConfig(configPath(), cfg);
    excelPath = computeExcelPath();
    rememberState(excelPath);
    startWatcher();
    return { ok: true };
  });
  ipcMain.handle('shared:read', async () => {
    try { return { ok: true, path: excelPath, ...(await readShared(excelPath)) }; }
    catch (e) { return { ok: false, error: String(e && e.message || e) }; }
  });
  ipcMain.handle('shared:write', async (_event, bytes, expectedHash) => {
    try { return { ok: true, ...(await writeShared(excelPath, Buffer.from(bytes), expectedHash)) }; }
    catch (e) { return { ok: false, error: String(e && e.message || e) }; }
  });
}

function registerIpc() {
  ipcMain.handle('excel:info', async () => {
    try {
      const info = readFileInfo(excelPath);
      return { ok: true, ...info, ...pathFlags() };
    } catch (e) {
      return { ok: false, error: String(e && e.message || e), path: excelPath, ...pathFlags() };
    }
  });

  ipcMain.handle('excel:read', async () => {
    try {
      const target = pendingExcelPath || excelPath;
      const res = readFileBytes(target);
      if (!pendingExcelPath && res.hash) { lastOwnHash = res.hash; lastKnownMtimeMs = res.mtimeMs; }
      return { ok: true, ...res, pending: !!pendingExcelPath, confirmedPath: excelPath, ...pathFlags() };
    } catch (e) {
      return { ok: false, error: String(e && e.message || e), path: pendingExcelPath || excelPath, pending: !!pendingExcelPath, confirmedPath: excelPath, ...pathFlags() };
    }
  });

  ipcMain.handle('excel:write', async (_event, payload) => {
    try {
      // ثنائي مباشر للبيانات الضخمة، مع قبول base64 القديم توافقاً
      let buf = null;
      if (payload instanceof Uint8Array) buf = Buffer.from(payload.buffer, payload.byteOffset, payload.byteLength);
      else if (payload instanceof ArrayBuffer) buf = Buffer.from(payload);
      else if (typeof payload === 'string' && payload) buf = Buffer.from(payload, 'base64');
      if (!buf || !buf.length) {
        throw new Error('بيانات فارغة: لم تصل أي بيانات Excel — لم يُكتب شيء في ملف Excel');
      }
      const valid = validateXlsxBuffer(buf);
      if (!valid.ok) throw new Error(valid.error);
      if (pendingExcelPath) {
        console.warn('[Master-Leader-Schedule] Discarding unconfirmed Excel link candidate on write: ' + pendingExcelPath);
        pendingExcelPath = null;
      }
      const res = atomicWriteFile(excelPath, buf);
      lastOwnHash = res.hash;
      lastKnownMtimeMs = res.mtimeMs;
      return { ok: true, ...res, ...pathFlags() };
    } catch (e) {
      return { ok: false, error: String(e && e.message || e), path: excelPath, ...pathFlags() };
    }
  });

  ipcMain.handle('excel:choose', async () => {
    try {
      const result = await dialog.showSaveDialog(mainWindow, {
        title: 'اختيار / إنشاء ملف Excel للبيانات',
        defaultPath: excelPath,
        filters: [{ name: 'Excel Workbook', extensions: ['xlsx'] }]
      });
      if (result.canceled || !result.filePath) {
        pendingExcelPath = null;
        return { ok: true, canceled: true, path: excelPath, ...pathFlags() };
      }
      // Do NOT persist or switch yet — wait for excel:confirm-link.
      pendingExcelPath = result.filePath;
      const info = readFileInfo(pendingExcelPath);
      return {
        ok: true, canceled: false, pending: true,
        previousPath: excelPath, confirmedPath: excelPath,
        ...info, ...pathFlags()
      };
    } catch (e) {
      return { ok: false, error: String(e && e.message || e) };
    }
  });

  ipcMain.handle('excel:confirm-link', async (_event, requestedPath) => {
    try {
      const target = pendingExcelPath || requestedPath || null;
      if (!target) return { ok: false, error: 'لا يوجد ملف Excel مختار بانتظار التأكيد', path: excelPath, ...pathFlags() };
      if (pendingExcelPath && requestedPath && requestedPath !== pendingExcelPath) {
        return { ok: false, error: 'مسار التأكيد لا يطابق الملف المختار', path: excelPath, ...pathFlags() };
      }
      const v = validateConfiguredPath(target);
      if (!v.ok) {
        pendingExcelPath = null;
        return { ok: false, error: 'مسار ملف Excel غير صالح (' + v.reason + '): ' + target, path: excelPath, ...pathFlags() };
      }
      excelPath = target;
      pendingExcelPath = null;
      const cfg = loadConfig(configPath());
      cfg.excelPath = excelPath;
      saveConfig(configPath(), cfg);
      excelPathInfo = {
        source: 'configured', configuredPath: excelPath,
        configuredRejected: false, configuredRejectReason: null,
        fallbackUsed: false, fallbackWritable: null,
        rescuedFromBesideExe: false, staleFallbackWarning: false,
        besideExePath: null, fallbackPath: null
      };
      rememberState(excelPath);
      startWatcher();
      const info = readFileInfo(excelPath);
      return { ok: true, canceled: false, pending: false, confirmedPath: excelPath, ...info, ...pathFlags() };
    } catch (e) {
      return { ok: false, error: String(e && e.message || e), path: excelPath, ...pathFlags() };
    }
  });

  ipcMain.handle('excel:cancel-link', async () => {
    const cancelledPath = pendingExcelPath;
    pendingExcelPath = null;
    const info = readFileInfo(excelPath);
    return { ok: true, canceled: true, pending: false, cancelledPath, confirmedPath: excelPath, ...info, ...pathFlags() };
  });
}


// ---- وضع الخادم: نفس البرنامج يعمل خادم شبكة محلية بنافذة حالة ----
// التشغيل: Master-Leader-Schedule-Server.exe أو البرنامج مع --ml-server
// الإعدادات في ml-server-settings.json بجانب ملف Excel (منفذ/رمز/مسار اختياري).
const IS_SERVER_MODE = process.argv.includes('--ml-server') || /server/i.test(app.getName() || '');
let scheduleServer = null;
let serverWindow = null;
const serverLogLines = [];

function serverSettingsPath(excelFile) {
  return path.join(path.dirname(excelFile), 'ml-server-settings.json');
}
function lanAddresses() {
  const out = [];
  const ifaces = os.networkInterfaces();
  Object.keys(ifaces).forEach((name) => {
    (ifaces[name] || []).forEach((a) => {
      if (a.family === 'IPv4' && !a.internal) out.push(a.address);
    });
  });
  return out;
}
function serverStatusHtml(info) {
  const esc = (v) => String(v == null ? '' : v).replace(/[&<>"']/g, (c) => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  return '<!doctype html><html dir="rtl" lang="ar"><head><meta charset="utf-8">' +
    '<title>خادم مواعيد استلام الشركات</title><style>' +
    'body{font-family:Tahoma,Arial,sans-serif;background:#0f172a;color:#e2e8f0;margin:0;padding:24px;line-height:1.9}' +
    'h1{font-size:22px;margin:0 0 6px}.ok{color:#4ade80;font-weight:bold}' +
    '.card{background:#1e293b;border:1px solid #334155;border-radius:14px;padding:16px 20px;margin:14px 0}' +
    'code{background:#0b1220;padding:2px 10px;border-radius:8px;font-size:17px;direction:ltr;display:inline-block}' +
    '#log{white-space:pre-wrap;font-size:13px;color:#94a3b8;max-height:220px;overflow:auto}' +
    '.warn{color:#fbbf24}</style></head><body>' +
    '<h1>🌐 خادم مواعيد استلام الشركات — MASTER LEADER</h1>' +
    '<div class="ok">● الخادم يعمل — اترك هذه النافذة مفتوحة، وإغلاقها يوقف الخادم</div>' +
    '<div class="card"><b>عنوان الخادم (اكتبه في كل جهاز):</b><br>' +
    info.addresses.map((a) => '<code>' + esc(a) + ':' + info.port + '</code>').join(' ') +
    '<br><b>رمز الخادم (اكتبه في كل جهاز):</b><br><code>' + esc(info.token) + '</code>' +
    '<br><b>ملف Excel الذي يملكه الخادم:</b><br>' + esc(info.excelPath) +
    '<br><b>رقم النسخة الحالية:</b> <span id="rev">' + info.revision + '</span></div>' +
    '<div class="card warn">⚠️ الخادم للشبكة المحلية فقط — لا تعرّض هذا المنفذ للإنترنت ولا تفتحه في الراوتر. ' +
    'اسمح له في جدار حماية ويندوز عند أول تشغيل إن طلب ذلك (الشبكات الخاصة فقط).</div>' +
    '<div class="card"><b>سجل الخادم:</b><div id="log"></div></div>' +
    '<script>window.__mlLog=function(line,rev){var el=document.getElementById("log");' +
    'el.textContent+=line+"\\n";el.scrollTop=el.scrollHeight;' +
    'if(rev!=null)document.getElementById("rev").textContent=rev;};</' + 'script></body></html>';
}
async function startServerMode() {
  excelPath = computeExcelPath();
  // مجلد تشغيل الخادم هو مجلد السيرفر: ملف Excel وإعداداته بجانب ملف التشغيل
  // (نسخة Portable تضع Excel بجانبها أصلاً؛ نسخة Setup تُشغَّل من مجلد السيرفر)
  if (!process.env.PORTABLE_EXECUTABLE_DIR) {
    const cwdExcel = path.join(process.cwd(), 'بيانات_مواعيد_استلام_الشركات.xlsx');
    excelPath = cwdExcel;
  }
  let settings = {};
  try { settings = JSON.parse(fs.readFileSync(serverSettingsPath(excelPath), 'utf8')) || {}; } catch (e) {}
  if (settings.excelPath && validateConfiguredPath(settings.excelPath).ok) excelPath = settings.excelPath;
  const port = Number(settings.port) || 17330;
  let token = String(settings.token || '');
  if (token.length < 6) {
    token = crypto.randomBytes(6).toString('hex');
    settings = { ...settings, port, token };
    try { fs.writeFileSync(serverSettingsPath(excelPath), JSON.stringify(settings, null, 2), 'utf8'); } catch (e) {}
  }
  const pushLog = (line) => {
    const stamped = new Date().toLocaleTimeString('ar-EG') + ' — ' + line;
    serverLogLines.push(stamped);
    console.log('[ml-server] ' + line);
    if (serverWindow && !serverWindow.isDestroyed()) {
      const rev = scheduleServer ? scheduleServer.revision : null;
      serverWindow.webContents.executeJavaScript(
        'window.__mlLog && window.__mlLog(' + JSON.stringify(stamped) + ',' + JSON.stringify(rev) + ')'
      ).catch(() => {});
    }
  };
  scheduleServer = createScheduleServer({ excelPath, token, onLog: pushLog });
  const addr = await scheduleServer.listen(port, '0.0.0.0');
  serverWindow = new BrowserWindow({
    width: 760, height: 640, autoHideMenuBar: true,
    title: 'خادم مواعيد استلام الشركات - MASTER LEADER',
    icon: path.join(__dirname, 'app', 'icon.png'),
    webPreferences: { contextIsolation: true, nodeIntegration: false, sandbox: true }
  });
  const html = serverStatusHtml({
    addresses: lanAddresses().length ? lanAddresses() : ['127.0.0.1'],
    port: addr.port, token, excelPath, revision: scheduleServer.revision
  });
  await serverWindow.loadURL('data:text/html;charset=utf-8,' + encodeURIComponent(html));
  serverLogLines.forEach((l) => pushLog(l.replace(/^.*?— /, '')));
  serverWindow.on('closed', () => {
    serverWindow = null;
    if (scheduleServer) scheduleServer.close();
    app.quit();
  });
}

if (IS_SERVER_MODE) {
  try { app.setPath('userData', app.getPath('userData') + '-server'); } catch (e) {}
}
const gotLock = app.requestSingleInstanceLock();
if (!gotLock) {
  app.quit();
} else {
  app.on('second-instance', () => {
    if (mainWindow) {
      if (mainWindow.isMinimized()) mainWindow.restore();
      mainWindow.focus();
    }
  });

  app.whenReady().then(async () => {
    if (IS_SERVER_MODE) { await startServerMode(); return; }
    excelPath = computeExcelPath();
    // أول تشغيل: أنشئ الملف فارغاً (لا يُنشأ أبداً لملف شبكة اختاره المستخدم)
    if (excelPathInfo.source !== 'shared') {
      try { fs.mkdirSync(path.dirname(excelPath), { recursive: true }); fs.writeFileSync(excelPath, '', { flag: 'wx' }); } catch (e) {}
    }
    rememberState(excelPath);
    registerIpc();
    registerExportIpc();
    registerSharedIpc();
    startWatcher();
    const port = await startServer();
    createWindow(port);
    app.on('activate', () => {
      if (BrowserWindow.getAllWindows().length === 0) createWindow(port);
    });
  }).catch((err) => {
    dialog.showErrorBox('مواعيد استلام الشركات - MASTER LEADER', 'تعذّر بدء التطبيق: ' + String(err && err.message || err));
    app.quit();
  });

  app.on('window-all-closed', () => {
    stopWatcher();
    if (server) server.close();
    if (process.platform !== 'darwin') app.quit();
  });
}
