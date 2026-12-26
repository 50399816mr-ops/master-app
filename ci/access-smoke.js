'use strict';
// فحص حقيقي لتصدير Access على ويندوز
const path = require('path');
const os = require('os');
const { buildAccessFile } = require('../accessExport');
const t = (n, type) => ({ name: n, type });
buildAccessFile({
  payload: { tables: [
    { name: 'البيانات', columns: [t('المعرف', 'text'), t('مطلوب لدى', 'memo'), t('عدد الطلبات', 'double')], rows: [['a1', '', 4], ['a2', 'توالف', 1]] },
    { name: 'المطلوب', columns: [t('رقم المورد', 'text')], rows: [] },
    { name: 'الإعدادات', columns: [t('المفتاح', 'text'), t('الجزء', 'double'), t('القيمة', 'memo')], rows: [['designer', 0, 'x'.repeat(30000)]] }
  ] },
  targetPath: path.join(os.tmpdir(), 'smoke.accdb'),
  scriptPath: path.join(__dirname, '..', 'accessExport.ps1'),
  tmpDir: os.tmpdir()
}).then(r => console.log('ACCESS OK', JSON.stringify(r)), e => { console.error(e.message); process.exit(1); });
