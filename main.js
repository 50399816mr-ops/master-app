// العملية الرئيسية لبرنامج "مواعيد استلام الشركات" (Electron)
const { app, BrowserWindow, ipcMain } = require('electron');
const path = require('path');
const fs = require('fs');

const DATA_FILE = path.join(app.getPath('userData'), 'بيانات_التطبيق.json');
const BACKUP_FILE = path.join(app.getPath('userData'), 'بيانات_التطبيق.backup.json');

function readData() {
  try {
    const raw = fs.readFileSync(DATA_FILE, 'utf8');
    return JSON.parse(raw);
  } catch (e) {
    return {};
  }
}

function writeDataAtomic(obj) {
  try {
    if (fs.existsSync(DATA_FILE)) fs.copyFileSync(DATA_FILE, BACKUP_FILE);
  } catch (e) {}
  const tmp = DATA_FILE + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(obj, null, 2), 'utf8');
  fs.renameSync(tmp, DATA_FILE);
  return true;
}

ipcMain.handle('ml:loadData', () => readData());
ipcMain.handle('ml:saveData', (event, obj) => {
  try { return writeDataAtomic(obj); }
  catch (e) { console.error(e); return false; }
});

function createWindow() {
  const win = new BrowserWindow({
    width: 1400,
    height: 900,
    autoHideMenuBar: true,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false
    }
  });
  win.loadFile('app.html');
}

app.whenReady().then(() => {
  console.log('ملف البيانات محفوظ في: ' + DATA_FILE);
  createWindow();
  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});
