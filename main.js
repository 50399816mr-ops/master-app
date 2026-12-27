'use strict';
/*
 * Master-Leader — EXE shell (Electron)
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
  readFileInfo, readFileBase64, atomicWriteFile, hashBuffer
} = require('./fileIO');
const { readShared, writeShared } = require('./sharedFile');
const { buildAccessFile } = require('./accessExport');

const APP_DIR = path.join(__dirname, 'app');
const BASE_PORT = 17321;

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
  if (cfg.shared && cfg.sharedPath) { excelPathInfo = { source: 'shared' }; return cfg.sharedPath; }
  const detailed = resolveExcelPathDetailed({
    configuredPath: cfg.excelPath || null,
    portableDir: process.env.PORTABLE_EXECUTABLE_DIR || null,
    isPackaged: app.isPackaged,
    exePath: app.getPath('exe'),
    devDir: __dirname,
    fallbackDir: path.join(app.getPath('documents'), 'Master-Leader')
  });
  excelPathInfo = detailed;
  if (detailed.configuredRejected) {
    console.warn('[Master-Leader] Ignoring stale configured Excel path (' +
      detailed.configuredRejectReason + '): ' + detailed.configuredPath +
      ' — using ' + detailed.path + ' instead. The stale config entry is left ' +
      'untouched until the user links a file again.');
  }
  if (detailed.staleFallbackWarning) {
    console.warn('[Master-Leader] Beside-EXE folder is read-only and its Excel copy (' +
      detailed.besideExePath + ') is NEWER than the Documents fallback (' +
      detailed.fallbackPath + '). Using the fallback; neither copy was overwritten.');
  }
  if (detailed.fallbackUsed && detailed.fallbackWritable === false) {
    console.warn('[Master-Leader] Documents fallback folder is not writable: ' + detailed.fallbackPath);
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
    minWidth: 900,
    minHeight: 600,
    autoHideMenuBar: true,
    title: 'Master-Leader — نظام إدارة المخازن والمبيعات والموردين',
    icon: path.join(__dirname, 'app', 'icon.png'), // packaged via app/**/* (build/ is not in the asar)
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true
    }
  });
  mainWindow.loadURL('http://127.0.0.1:' + port + '/index.html');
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
function registerSharedIpc() {
  ipcMain.handle('shared:info', async () => ({ ok: true, shared: !!loadConfig(configPath()).shared, path: excelPath }));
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
    return { ok: true, path: excelPath };
  });
  ipcMain.handle('shared:read', async () => {
    try {
      const r = await readShared(excelPath);
      lastOwnHash = r.hash;
      lastKnownMtimeMs = readFileInfo(excelPath).mtimeMs;
      return { ok: true, path: excelPath, ...r };
    } catch (e) { return { ok: false, error: String(e && e.message || e) }; }
  });
  ipcMain.handle('shared:write', async (_event, base64, expectedHash) => {
    try {
      const r = await writeShared(excelPath, Buffer.from(base64, 'base64'), expectedHash);
      if (!r.conflict) { lastOwnHash = r.hash; lastKnownMtimeMs = readFileInfo(excelPath).mtimeMs; }
      return { ok: true, ...r };
    } catch (e) { return { ok: false, error: String(e && e.message || e) }; }
  });
}

function registerIpc() {
  registerSharedIpc();
  // تصدير Access حقيقي عبر محرك ACE على ويندوز
  ipcMain.handle('export:save-access', async (event, payload) => {
    try {
      if (!mainWindow || event.sender !== mainWindow.webContents) return { ok: false, error: 'طلب من مصدر غير معروف' };
      const name = path.basename(String((payload && payload.filename) || 'تصدير.accdb')).replace(/[<>:"/\\|?*]/g, '_');
      const pick = await dialog.showSaveDialog(mainWindow, { title: 'حفظ ملف Access', defaultPath: name, filters: [{ name: 'Microsoft Access', extensions: ['accdb'] }] });
      if (pick.canceled || !pick.filePath) return { ok: true, canceled: true };
      // PowerShell لا يقرأ من داخل app.asar: ننسخ السكربت إلى المجلد المؤقت
      const tmpDir = app.getPath('temp');
      const scriptPath = path.join(tmpDir, 'ml-accessExport-' + process.pid + '.ps1');
      fs.writeFileSync(scriptPath, fs.readFileSync(path.join(__dirname, 'accessExport.ps1')));
      await buildAccessFile({ payload, targetPath: pick.filePath, scriptPath, tmpDir });
      return { ok: true, canceled: false, filename: path.basename(pick.filePath) };
    } catch (e) {
      return { ok: false, error: String(e && e.message || e) };
    }
  });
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
      const res = readFileBase64(target);
      if (!pendingExcelPath && res.hash) { lastOwnHash = res.hash; lastKnownMtimeMs = res.mtimeMs; }
      return { ok: true, ...res, pending: !!pendingExcelPath, confirmedPath: excelPath, ...pathFlags() };
    } catch (e) {
      return { ok: false, error: String(e && e.message || e), path: pendingExcelPath || excelPath, pending: !!pendingExcelPath, confirmedPath: excelPath, ...pathFlags() };
    }
  });

  ipcMain.handle('excel:write', async (_event, base64) => {
    try {
      // الملف المشترك لا يُكتب إلا عبر القفل وفحص البصمة
      if (loadConfig(configPath()).shared) throw new Error('الملف مشترك: الكتابة عبر المزامنة فقط');
      if (typeof base64 !== 'string' || !base64) {
        throw new Error('بيانات فارغة: لم تصل أي بيانات Excel (base64 فارغ) — لم يُكتب شيء في ملف Excel');
      }
      const buf = Buffer.from(base64, 'base64');
      const valid = validateXlsxBuffer(buf);
      if (!valid.ok) throw new Error(valid.error);
      if (pendingExcelPath) {
        console.warn('[Master-Leader] Discarding unconfirmed Excel link candidate on write: ' + pendingExcelPath);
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
      cfg.shared = false;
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
    excelPath = computeExcelPath();
    rememberState(excelPath);
    registerIpc();
    startWatcher();
    const port = await startServer();
    createWindow(port);
    app.on('activate', () => {
      if (BrowserWindow.getAllWindows().length === 0) createWindow(port);
    });
  }).catch((err) => {
    dialog.showErrorBox('Master-Leader', 'تعذّر بدء التطبيق: ' + String(err && err.message || err));
    app.quit();
  });

  app.on('window-all-closed', () => {
    stopWatcher();
    if (server) server.close();
    if (process.platform !== 'darwin') app.quit();
  });
}
