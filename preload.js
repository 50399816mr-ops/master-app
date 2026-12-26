'use strict';
// Safe bridge: the renderer only sees these Excel functions (no Node access).
//
// Link flow (QA M1): choose() only returns a PENDING candidate — nothing is
// persisted and the confirmed file/watcher do not change. After inspecting
// the candidate via read() (which reads the pending candidate while one is
// pending) the renderer MUST call confirmLink() to persist/switch, or
// cancelLink() to abandon it. write() always writes to the confirmed file;
// a write before confirmLink() discards the pending candidate.
const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('electronExcel', {
  isElectron: true,
  info: () => ipcRenderer.invoke('excel:info'),
  read: () => ipcRenderer.invoke('excel:read'),
  write: (bytes) => ipcRenderer.invoke('excel:write', bytes),
  choose: () => ipcRenderer.invoke('excel:choose'),
  confirmLink: (path) => ipcRenderer.invoke('excel:confirm-link', path),
  cancelLink: () => ipcRenderer.invoke('excel:cancel-link'),
  // الملف المشترك على الشبكة
  sharedChoose: () => ipcRenderer.invoke('shared:choose'),
  sharedOff: () => ipcRenderer.invoke('shared:off'),
  sharedRead: () => ipcRenderer.invoke('shared:read'),
  sharedWrite: (bytes, expectedHash) => ipcRenderer.invoke('shared:write', bytes, expectedHash),
  onExternalChange: (callback) => {
    if (typeof callback !== 'function') return;
    ipcRenderer.on('excel:external-change', (_event, payload) => callback(payload));
  }
});

// Manual export bridge: explicit Save-As dialog in the main process.
// saveFile({filename, base64}) / savePdf({filename}) resolve to
// {ok, canceled, filename, path, size} or {ok:false, error}.
// onDownloadResult reports any other page download's outcome.
contextBridge.exposeInMainWorld('electronExport', {
  isElectron: true,
  saveFile: (payload) => ipcRenderer.invoke('export:save-file', payload),
  savePdf: (payload) => ipcRenderer.invoke('export:save-pdf', payload),
  openPdf: (payload) => ipcRenderer.invoke('print:open-pdf', payload),
  saveAccess: (payload) => ipcRenderer.invoke('export:save-access', payload),
  onDownloadResult: (callback) => {
    if (typeof callback !== 'function') return;
    ipcRenderer.on('export:download-result', (_event, payload) => callback(payload));
  }
});
