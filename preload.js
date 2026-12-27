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
  saveAccess: (payload) => ipcRenderer.invoke('export:save-access', payload),
  sharedInfo: () => ipcRenderer.invoke('shared:info'),
  sharedChoose: () => ipcRenderer.invoke('shared:choose'),
  sharedOff: () => ipcRenderer.invoke('shared:off'),
  sharedRead: () => ipcRenderer.invoke('shared:read'),
  sharedWrite: (base64, expectedHash) => ipcRenderer.invoke('shared:write', base64, expectedHash),
  info: () => ipcRenderer.invoke('excel:info'),
  read: () => ipcRenderer.invoke('excel:read'),
  write: (base64) => ipcRenderer.invoke('excel:write', base64),
  choose: () => ipcRenderer.invoke('excel:choose'),
  confirmLink: (path) => ipcRenderer.invoke('excel:confirm-link', path),
  cancelLink: () => ipcRenderer.invoke('excel:cancel-link'),
  onExternalChange: (callback) => {
    if (typeof callback !== 'function') return;
    ipcRenderer.on('excel:external-change', (_event, payload) => callback(payload));
  }
});
