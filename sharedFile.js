'use strict';
/*
 * ملف Excel مشترك على مجلد شبكة (بلا خادم): قفل يسمح لجهاز واحد بالكتابة،
 * ولا يُكتب إلا إن كان الملف كما قرأه هذا الجهاز آخر مرة (بصمته). وإلا
 * يُعاد «تعارض» فتدمج الواجهة ثم تعيد المحاولة. لا يُنشأ ملف مفقود أبداً،
 * حتى لا يتحول انقطاع الشبكة إلى ملف فارغ أو ملف آخر.
 */
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { hashBuffer, validateXlsxBuffer } = require('./fileIO');

const STALE_MS = 30000; // قفل لم يتغير صاحبه طوال هذه المدة = جهاز انطفأ
const WAIT_MS = 20000;
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const lockPath = (p) => p + '.lock';
const readCache = new Map();
const seenLocks = new Map(); // مسار القفل -> {owner, since} بساعة هذا الجهاز فقط

function readOwner(p) { try { return fs.readFileSync(p, 'utf8'); } catch (e) { return null; } }

async function acquire(filePath, opts) {
  const lock = lockPath(filePath);
  const me = process.pid + '-' + crypto.randomBytes(8).toString('hex');
  const start = Date.now();
  for (;;) {
    try {
      fs.writeFileSync(lock, me, { flag: 'wx' });
      seenLocks.delete(lock);
      return me;
    } catch (e) {
      // EPERM/EACCES/EBUSY يظهر على ويندوز أثناء حذف القفل من جهاز آخر
      if (!['EEXIST', 'EPERM', 'EACCES', 'EBUSY'].includes(e.code)) throw e;
    }
    const owner = readOwner(lock);
    const seen = seenLocks.get(lock);
    if (owner !== null) {
      if (!seen || seen.owner !== owner) seenLocks.set(lock, { owner, since: Date.now() });
      else if (Date.now() - seen.since > ((opts && opts.staleMs) || STALE_MS)) {
        // إعادة التسمية تنجح لجهاز واحد فقط
        const dead = lock + '.dead-' + me;
        try { fs.renameSync(lock, dead); fs.unlinkSync(dead); } catch (e) {}
        seenLocks.delete(lock);
        continue;
      }
    }
    if (Date.now() - start > ((opts && opts.waitMs) || WAIT_MS)) {
      throw new Error('ملف البيانات مشغول من جهاز آخر — ستُعاد المحاولة تلقائياً');
    }
    await sleep(40 + Math.random() * 120);
  }
}

function release(filePath, me) {
  if (readOwner(lockPath(filePath)) === me) { try { fs.unlinkSync(lockPath(filePath)); } catch (e) {} }
}

// القراءة: يرمي إن تعذّر الوصول. محاولات قصيرة لتجاوز لحظة الاستبدال.
async function readShared(filePath) {
  let last;
  // لا نعيد قراءة الملف كاملاً عبر الشبكة كل ثانيتين إن لم يتغير
  try {
    const st = fs.statSync(filePath);
    const c = readCache.get(filePath);
    if (c && c.mtimeMs === st.mtimeMs && c.size === st.size) return c.result;
  } catch (e) { /* تعالجه الحلقة التالية */ }
  for (let i = 0; i < 10; i++) {
    try {
      const st = fs.statSync(filePath);
      const buf = fs.readFileSync(filePath);
      if (buf.length && !validateXlsxBuffer(buf).ok) throw new Error('ملف Excel غير مكتمل أو تالف');
      const result = { bytes: new Uint8Array(buf), hash: hashBuffer(buf), name: path.basename(filePath) };
      readCache.set(filePath, { mtimeMs: st.mtimeMs, size: st.size, result });
      return result;
    } catch (e) { last = e; await sleep(100); }
  }
  throw new Error('تعذّر الوصول إلى الملف المشترك (' + (last.code || last.message) + ')');
}

async function writeShared(filePath, buf, expectedHash, opts) {
  const valid = validateXlsxBuffer(buf);
  if (!valid.ok) throw new Error(valid.error);
  fs.statSync(filePath); // ملف مفقود = الشبكة مقطوعة أو نُقل الملف: لا ننشئه
  const me = await acquire(filePath, opts);
  const tmp = path.join(path.dirname(filePath), '.' + path.basename(filePath) + '.tmp-' + me);
  try {
    const old = fs.readFileSync(filePath);
    const oldHash = hashBuffer(old);
    if (oldHash !== expectedHash) return { conflict: true, hash: oldHash };
    const fd = fs.openSync(tmp, 'w');
    try { fs.writeFileSync(fd, buf); fs.fsyncSync(fd); } finally { fs.closeSync(fd); }
    if (old.length) fs.copyFileSync(filePath, filePath + '.bak');
    if (readOwner(lockPath(filePath)) !== me) return { conflict: true, hash: oldHash };
    // ويندوز يرفض الاستبدال ما دام جهاز آخر يقرأ الملف: نعيد المحاولة
    for (let i = 0; ; i++) {
      try { fs.renameSync(tmp, filePath); break; }
      catch (e) {
        if (i >= 40) throw new Error('تعذّر استبدال الملف المشترك — هل هو مفتوح في Excel؟');
        await sleep(100);
      }
    }
    return { conflict: false, hash: hashBuffer(buf), name: path.basename(filePath) };
  } finally {
    try { fs.unlinkSync(tmp); } catch (e) {}
    release(filePath, me);
  }
}

module.exports = { readShared, writeShared, acquire, release };
