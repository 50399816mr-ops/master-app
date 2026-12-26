'use strict';
/*
 * خادم الشبكة المحلية لبرنامج مواعيد استلام الشركات.
 * الخادم وحده يكتب في ملف Excel؛ الأجهزة ترسل نسختها مع رقم النسخة
 * التي بنت عليها تعديلها (baseRevision). الكتابات تُرتَّب في طابور
 * متسلسل، وأي كتابة مبنية على نسخة قديمة تُرفض (409) فلا يُطمس
 * تعديل أحدث. الكتابة ذرية مع نسخة .bak، ورقم النسخة محفوظ في
 * ملف جانبي بجانب Excel فيبقى بعد إعادة تشغيل الخادم.
 * لا اعتماديات خارج مكتبة Node القياسية.
 */
const http = require('http');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { readFileInfo, hashBuffer, validateXlsxBuffer } = require('./fileIO');

const MAX_BODY = 1024 * 1024 * 1024; // 1GB كسقف تصدير البرنامج
const PROTOCOL = 1;

function sidecarPath(excelPath) { return excelPath + '.mlserver.json'; }

function loadSidecar(excelPath) {
  try {
    const j = JSON.parse(fs.readFileSync(sidecarPath(excelPath), 'utf8'));
    if (j && Number.isInteger(j.revision) && j.revision >= 0) return j;
  } catch (e) { /* أول تشغيل */ }
  return { revision: 0, hash: null, updatedAt: null, updatedBy: null };
}

function saveSidecar(excelPath, state) {
  const p = sidecarPath(excelPath);
  const tmp = p + '.tmp-' + process.pid + '-' + Date.now();
  fs.writeFileSync(tmp, JSON.stringify(state, null, 2), 'utf8');
  try { fs.renameSync(tmp, p); }
  catch (e) { try { fs.copyFileSync(tmp, p); } finally { try { fs.unlinkSync(tmp); } catch (e2) {} } }
}

function currentFileState(excelPath) {
  const info = readFileInfo(excelPath);
  let hash = null;
  if (info.exists && info.size > 0) {
    try { hash = hashBuffer(fs.readFileSync(excelPath)); } catch (e) { hash = null; }
  }
  return { ...info, hash };
}

function tokenOk(provided, expected) {
  if (!expected || typeof provided !== 'string' || !provided) return false;
  const a = Buffer.from(provided);
  const b = Buffer.from(String(expected));
  if (a.length !== b.length) return false;
  return crypto.timingSafeEqual(a, b);
}

function createScheduleServer(opts) {
  const o = opts || {};
  const excelPath = o.excelPath;
  const token = String(o.token || '');
  const log = typeof o.onLog === 'function' ? o.onLog : () => {};
  if (!excelPath) throw new Error('مسار ملف Excel مطلوب للخادم');
  if (token.length < 6) throw new Error('رمز الخادم قصير — 6 أحرف على الأقل');

  fs.mkdirSync(path.dirname(excelPath), { recursive: true });
  let state = loadSidecar(excelPath);
  // تعديل خارجي أثناء إيقاف الخادم: بصمة الملف تختلف عن المسجلة => نسخة جديدة
  const boot = currentFileState(excelPath);
  if (boot.hash !== state.hash) {
    state = { revision: state.revision + 1, hash: boot.hash, updatedAt: new Date().toISOString(), updatedBy: 'external' };
    try { saveSidecar(excelPath, state); } catch (e) { log('تعذّر حفظ ملف النسخة الجانبي: ' + e.message); }
    log('رُصد تغيير في ملف Excel أثناء إيقاف الخادم — النسخة الحالية ' + state.revision);
  }

  // تعديل خارجي والخادم يعمل: تاريخ/حجم تغيّرا ثم البصمة
  const statKey = () => { const f = readFileInfo(excelPath); return f.exists ? f.mtimeMs + ':' + f.size : ''; };
  let lastStat = statKey();
  function detectExternal() {
    const k = statKey();
    if (!k || k === lastStat) return;
    const f = currentFileState(excelPath);
    if (!f.hash) return; // الملف مقفل أو يُكتب الآن: نعيد في الطلب التالي
    lastStat = k;
    if (f.hash === state.hash) return;
    state = { revision: state.revision + 1, hash: f.hash, updatedAt: new Date().toISOString(), updatedBy: 'external' };
    try { saveSidecar(excelPath, state); } catch (e) {}
    log('رُصد تعديل خارجي على ملف Excel — النسخة ' + state.revision);
  }

  const clients = new Map(); // clientId -> آخر ظهور
  let queue = Promise.resolve();
  const enqueue = (job) => {
    const run = queue.then(job, job);
    queue = run.then(() => {}, () => {});
    return run;
  };

  function infoPayload() {
    const f = currentFileState(excelPath);
    return {
      ok: true, protocol: PROTOCOL, revision: state.revision, hash: state.hash,
      exists: f.exists, size: f.size, mtimeMs: f.mtimeMs,
      name: path.basename(excelPath), updatedAt: state.updatedAt, updatedBy: state.updatedBy,
      clients: clients.size
    };
  }

  function sendJson(res, code, obj) {
    const body = Buffer.from(JSON.stringify(obj), 'utf8');
    res.writeHead(code, {
      'Content-Type': 'application/json; charset=utf-8',
      'Content-Length': body.length,
      'Access-Control-Allow-Origin': '*',
      'Access-Control-Allow-Headers': 'x-ml-token, x-ml-client, content-type',
      'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
      'Cache-Control': 'no-store'
    });
    res.end(body);
  }

  // كتابة ذرية من ملف مؤقت مُستقبَل: .bak من السابق ثم rename
  function commitTemp(tmpPath, newHash, clientId) {
    const dir = path.dirname(excelPath);
    let backupMade = false;
    if (fs.existsSync(excelPath)) {
      const oldSize = fs.statSync(excelPath).size;
      const tmpSize = fs.statSync(tmpPath).size;
      if (oldSize !== tmpSize || hashBuffer(fs.readFileSync(excelPath)) !== newHash) {
        fs.copyFileSync(excelPath, excelPath + '.bak');
        backupMade = true;
      }
    }
    const fd = fs.openSync(tmpPath, 'r');
    try { fs.fsyncSync(fd); } finally { fs.closeSync(fd); }
    try { fs.renameSync(tmpPath, excelPath); }
    catch (e) {
      try { fs.copyFileSync(tmpPath, excelPath); } finally { try { fs.unlinkSync(tmpPath); } catch (e2) {} }
    }
    state = { revision: state.revision + 1, hash: newHash, updatedAt: new Date().toISOString(), updatedBy: clientId || null };
    saveSidecar(excelPath, state);
    const f = readFileInfo(excelPath);
    return { ...f, hash: newHash, backupMade, revision: state.revision };
  }

  const server = http.createServer((req, res) => {
    const url = new URL(req.url || '/', 'http://localhost');
    if (req.method === 'OPTIONS') { sendJson(res, 204, {}); return; }
    const clientId = String(req.headers['x-ml-client'] || '').slice(0, 64) || null;
    if (!tokenOk(req.headers['x-ml-token'], token)) {
      log('طلب مرفوض: رمز غير صحيح من ' + (req.socket.remoteAddress || '؟'));
      sendJson(res, 401, { ok: false, error: 'رمز الخادم غير صحيح' });
      return;
    }
    if (clientId) clients.set(clientId, Date.now());
    detectExternal();

    if (req.method === 'GET' && url.pathname === '/api/info') {
      sendJson(res, 200, infoPayload());
      return;
    }

    if (req.method === 'GET' && url.pathname === '/api/read') {
      // القراءة عبر الطابور أيضاً: لا قراءة أثناء كتابة جارية
      enqueue(async () => {
        const f = currentFileState(excelPath);
        if (!f.exists || !f.size) {
          sendJson(res, 200, { ok: true, exists: false, revision: state.revision, hash: state.hash, name: path.basename(excelPath) });
          return;
        }
        const data = fs.readFileSync(excelPath);
        res.writeHead(200, {
          'Content-Type': 'application/octet-stream',
          'Content-Length': data.length,
          'x-ml-revision': String(state.revision),
          'x-ml-hash': state.hash || '',
          'x-ml-name': encodeURIComponent(path.basename(excelPath)),
          'Access-Control-Allow-Origin': '*',
          'Access-Control-Expose-Headers': 'x-ml-revision, x-ml-hash, x-ml-name',
          'Cache-Control': 'no-store'
        });
        res.end(data);
      }).catch((e) => { try { sendJson(res, 500, { ok: false, error: String(e && e.message || e) }); } catch (e2) {} });
      return;
    }

    if (req.method === 'POST' && url.pathname === '/api/write') {
      const baseRevision = Number(url.searchParams.get('baseRevision'));
      if (!Number.isInteger(baseRevision) || baseRevision < 0) {
        sendJson(res, 400, { ok: false, error: 'رقم النسخة الأساسي مفقود أو غير صالح' });
        req.resume();
        return;
      }
      const dir = path.dirname(excelPath);
      const tmpPath = path.join(dir, '.' + path.basename(excelPath) + '.upload-' + process.pid + '-' + Date.now() + '-' + Math.random().toString(16).slice(2, 8));
      const hash = crypto.createHash('sha256');
      let size = 0;
      let head = Buffer.alloc(0);
      let failed = null;
      const ws = fs.createWriteStream(tmpPath);
      req.on('data', (chunk) => {
        size += chunk.length;
        if (size > MAX_BODY && !failed) failed = new Error('البيانات أكبر من الحد المسموح (1GB)');
        if (head.length < 4) head = Buffer.concat([head, chunk]).subarray(0, 4);
        hash.update(chunk);
        if (!failed) ws.write(chunk);
      });
      req.on('error', (e) => { failed = failed || e; });
      req.on('end', () => {
        ws.end(async () => {
          const cleanup = () => { try { fs.unlinkSync(tmpPath); } catch (e) {} };
          try {
            if (failed) throw failed;
            if (!size) throw new Error('بيانات فارغة — لم يُكتب شيء');
            const valid = validateXlsxBuffer(head.length === 4 ? Buffer.concat([head, Buffer.alloc(0)]) : head);
            if (!valid.ok || head[0] !== 0x50 || head[1] !== 0x4b) throw new Error('بيانات Excel غير صالحة — لم يُكتب شيء');
            const newHash = hash.digest('hex');
            const result = await enqueue(async () => {
              if (newHash === state.hash) {
                // نفس المحتوى الحالي: نجاح بلا نسخة جديدة (إعادة إرسال آمنة)
                cleanup();
                return { ok: true, unchanged: true, revision: state.revision, hash: state.hash, name: path.basename(excelPath) };
              }
              if (baseRevision !== state.revision) {
                cleanup();
                return {
                  ok: false, conflict: true, revision: state.revision, hash: state.hash,
                  error: 'توجد نسخة أحدث على الخادم (رقم ' + state.revision + ') — لم يُكتب فوقها حمايةً لتعديلات الآخرين. أعد التحميل ثم أعد التعديل.'
                };
              }
              const committed = commitTemp(tmpPath, newHash, clientId);
              log('حفظ جديد من جهاز ' + (clientId || '؟') + ' — النسخة ' + committed.revision);
              return { ok: true, ...committed, name: path.basename(excelPath) };
            });
            sendJson(res, result.conflict ? 409 : 200, result);
          } catch (e) {
            cleanup();
            sendJson(res, 400, { ok: false, error: String(e && e.message || e) });
          }
        });
      });
      return;
    }

    sendJson(res, 404, { ok: false, error: 'طلب غير معروف' });
  });

  return {
    server,
    get revision() { return state.revision; },
    info: infoPayload,
    listen(port, host) {
      return new Promise((resolve, reject) => {
        server.once('error', reject);
        server.listen(port, host || '0.0.0.0', () => {
          server.removeListener('error', reject);
          log('الخادم يعمل على المنفذ ' + server.address().port + ' — ملف Excel: ' + excelPath + ' — النسخة ' + state.revision);
          resolve(server.address());
        });
      });
    },
    close() {
      return new Promise((resolve) => {
        try { server.close(() => resolve()); } catch (e) { resolve(); }
        setTimeout(resolve, 2000).unref();
      });
    }
  };
}

module.exports = { createScheduleServer, sidecarPath, PROTOCOL };
