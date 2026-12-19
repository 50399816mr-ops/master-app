// جسر آمن بين صفحة التطبيق (app.html) والعملية الرئيسية (main.js)
const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('ml', {
  loadData: () => ipcRenderer.invoke('ml:loadData'),
  saveData: (obj) => ipcRenderer.invoke('ml:saveData', obj)
});
