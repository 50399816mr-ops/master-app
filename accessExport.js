'use strict';
/* تصدير Access (.accdb) حقيقي على ويندوز عبر محرك Microsoft ACE
   (ADODB/ADOX من PowerShell)، ثم قراءة الملف راجعاً بمكتبة محلية
   للتحقق من الجداول وعدد الصفوف قبل إعلان النجاح.
   إن لم يوجد محرك ACE على الجهاز يفشل التصدير برسالة واضحة ولا
   يُدّعى نجاح، وملف الحفظ الأساسي (Excel) لا يتأثر إطلاقاً. */
const fs = require('fs');
const path = require('path');
const { spawn } = require('child_process');

const MAX_ROWS = 2000000;
const NAME_RE = /^[^\[\];'"]{1,64}$/;

function validateAccessPayload(payload) {
  const tables = payload && payload.tables;
  if (!Array.isArray(tables) || !tables.length || tables.length > 20) {
    throw new Error('بيانات تصدير Access غير صالحة');
  }
  let total = 0;
  tables.forEach(t => {
    if (!t || !NAME_RE.test(String(t.name || ''))) throw new Error('اسم جدول غير صالح في تصدير Access');
    if (!Array.isArray(t.columns) || !t.columns.length || t.columns.length > 64) {
      throw new Error('أعمدة جدول غير صالحة في تصدير Access');
    }
    t.columns.forEach(c => {
      if (!c || !NAME_RE.test(String(c.name || '')) || !['text', 'memo', 'double'].includes(c.type)) {
        throw new Error('عمود غير صالح في تصدير Access');
      }
    });
    if (!Array.isArray(t.rows)) throw new Error('صفوف جدول غير صالحة في تصدير Access');
    total += t.rows.length;
    t.rows.forEach(r => {
      if (!Array.isArray(r) || r.length !== t.columns.length) {
        throw new Error('صف غير مطابق لأعمدة جدوله في تصدير Access');
      }
    });
  });
  if (total > MAX_ROWS) throw new Error('بيانات تصدير Access أكبر من الحد المسموح');
  return tables;
}

function verifyAccessFile(filePath, tables) {
  const MDBReader = require('./accessReader.cjs').default;
  const reader = new MDBReader(fs.readFileSync(filePath));
  const names = reader.getTableNames();
  const counts = {};
  tables.forEach(t => {
    if (!names.includes(t.name)) throw new Error('جدول مفقود في ملف Access المصدَّر: ' + t.name);
    const got = reader.getTable(t.name).rowCount;
    counts[t.name] = got;
    if (got !== t.rows.length) {
      throw new Error(`عدد صفوف جدول ${t.name} في ملف Access (${got}) لا يطابق البيانات (${t.rows.length})`);
    }
  });
  return counts;
}

function runPowerShell(scriptPath, payloadPath, outPath, timeoutMs) {
  return new Promise((resolve, reject) => {
    const proc = spawn('powershell.exe', [
      '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass',
      '-File', scriptPath, '-PayloadPath', payloadPath, '-OutPath', outPath
    ], { windowsHide: true });
    let out = '', err = '';
    const timer = setTimeout(() => {
      try { proc.kill(); } catch (e) {}
      reject(new Error('انتهت مهلة إنشاء ملف Access'));
    }, timeoutMs || 10 * 60 * 1000);
    proc.stdout.on('data', d => { out += d; });
    proc.stderr.on('data', d => { err += d; });
    proc.on('error', e => { clearTimeout(timer); reject(e); });
    proc.on('close', code => {
      clearTimeout(timer);
      if (code === 0 && /ACCESS_EXPORT_OK/.test(out)) resolve(out);
      else reject(new Error((err || out || ('رمز خروج ' + code)).trim().slice(0, 800)));
    });
  });
}

/* يبني ملف Access في مسار مؤقت بجانب الهدف، يتحقق منه قراءةً راجعة،
   ثم ينقله إلى الهدف. أي فشل يزيل المؤقت ويبقي الهدف السابق كما هو. */
async function buildAccessFile({ payload, targetPath, scriptPath, tmpDir }) {
  const tables = validateAccessPayload(payload);
  if (process.platform !== 'win32') {
    throw new Error('تصدير Access يعمل على ويندوز فقط (يحتاج محرك Microsoft Access ACE)');
  }
  const dir = path.dirname(targetPath);
  fs.mkdirSync(dir, { recursive: true });
  const stamp = process.pid + '-' + Date.now();
  const tmpAccdb = path.join(dir, '.access-export-' + stamp + '.accdb');
  const payloadPath = path.join(tmpDir || dir, 'access-export-' + stamp + '.json');
  try {
    fs.writeFileSync(payloadPath, JSON.stringify({ tables }), 'utf8');
    try {
      await runPowerShell(scriptPath, payloadPath, tmpAccdb);
    } catch (e) {
      const msg = String(e && e.message || e);
      if (/provider|ACE|OLEDB|not registered|غير مسجل/i.test(msg)) {
        throw new Error('محرك Microsoft Access (ACE) غير مثبت على هذا الجهاز، فتعذّر إنشاء ملف Access. ثبّت Microsoft Access أو مكوّن Access Database Engine ثم حاول مجدداً، أو صدّر Excel.');
      }
      throw new Error('تعذّر إنشاء ملف Access: ' + msg);
    }
    if (!fs.existsSync(tmpAccdb) || !fs.statSync(tmpAccdb).size) {
      throw new Error('لم يُنشأ ملف Access على القرص');
    }
    const counts = verifyAccessFile(tmpAccdb, tables);
    try { fs.renameSync(tmpAccdb, targetPath); }
    catch (e) { fs.copyFileSync(tmpAccdb, targetPath); fs.unlinkSync(tmpAccdb); }
    return { size: fs.statSync(targetPath).size, counts };
  } finally {
    try { fs.unlinkSync(payloadPath); } catch (e) {}
    try { if (fs.existsSync(tmpAccdb)) fs.unlinkSync(tmpAccdb); } catch (e) {}
  }
}

module.exports = { validateAccessPayload, verifyAccessFile, buildAccessFile };
