'use strict';
const fs = require('fs');
const os = require('os');
const path = require('path');
const assert = require('assert');
const { createScheduleServer } = require('../serverCore');
const XLSX = require('../app/xlsx.full.min.js');

function wbBytes(marker) {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['marker'], [marker]]), 'البيانات');
  return Buffer.from(XLSX.write(wb, { bookType: 'xlsx', type: 'array', compression: true }));
}

(async () => {
  let passed = 0;
  const check = (name, cond) => { assert(cond, name); passed++; console.log('ok - ' + name); };
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'cs-server-'));
  const excelPath = path.join(tmp, 'بيانات_مواعيد_استلام_الشركات.xlsx');
  fs.writeFileSync(excelPath, wbBytes('initial'));
  const token = 'test-token-123';
  const srv = createScheduleServer({ excelPath, token, onLog: () => {} });
  const addr = await srv.listen(0, '127.0.0.1');
  const base = 'http://127.0.0.1:' + addr.port;
  const H = (id, tok) => ({ 'x-ml-token': tok || token, 'x-ml-client': id });
  try {
    let r = await fetch(base + '/api/info', { headers: H('a', 'wrong-token') });
    check('رمز خاطئ يُرفض 401', r.status === 401);
    r = await fetch(base + '/api/info', { headers: H('a') });
    let info = await r.json();
    check('info يعيد النسخة', info.ok && info.revision >= 1 && info.exists);
    const rev0 = info.revision;

    // عميلان يعدّلان بالتزامن من نفس النسخة: واحد ينجح والآخر تعارض بلا طمس
    const [r1, r2] = await Promise.all([
      fetch(base + '/api/write?baseRevision=' + rev0, { method: 'POST', headers: H('client-a'), body: wbBytes('A') }),
      fetch(base + '/api/write?baseRevision=' + rev0, { method: 'POST', headers: H('client-b'), body: wbBytes('B') })
    ]);
    const bodies = [await r1.json(), await r2.json()];
    check('كتابة متزامنة: نجاح واحد فقط', bodies.filter(b => b.ok).length === 1);
    check('الخاسر تعارض 409 صريح', bodies.some(b => b.conflict));
    info = await (await fetch(base + '/api/info', { headers: H('a') })).json();
    check('النسخة تقدمت خطوة واحدة فقط', info.revision === rev0 + 1);
    check('نسخة .bak موجودة', fs.existsSync(excelPath + '.bak'));

    // إعادة إرسال نفس المحتوى: نجاح بلا نسخة جديدة
    const cur = fs.readFileSync(excelPath);
    r = await fetch(base + '/api/write?baseRevision=' + rev0, { method: 'POST', headers: H('client-a'), body: cur });
    const again = await r.json();
    check('إعادة نفس المحتوى آمنة', again.ok && again.unchanged && again.revision === rev0 + 1);

    // قراءة
    r = await fetch(base + '/api/read', { headers: H('client-c') });
    check('قراءة تعيد النسخة في الترويسة', r.headers.get('x-ml-revision') === String(rev0 + 1));
    const readBuf = Buffer.from(await r.arrayBuffer());
    check('القراءة مطابقة للملف', readBuf.equals(fs.readFileSync(excelPath)));

    // بيانات غير صالحة لا تمس الملف
    const before = fs.readFileSync(excelPath);
    r = await fetch(base + '/api/write?baseRevision=' + (rev0 + 1), { method: 'POST', headers: H('client-a'), body: Buffer.from('garbage') });
    check('بيانات غير صالحة تُرفض', r.status === 400 && fs.readFileSync(excelPath).equals(before));

    // ثلاث كتابات متسلسلة صحيحة النسخة
    let rev = rev0 + 1;
    for (const m of ['C1', 'C2', 'C3']) {
      r = await fetch(base + '/api/write?baseRevision=' + rev, { method: 'POST', headers: H('client-c'), body: wbBytes(m) });
      const j = await r.json();
      assert(j.ok, m);
      rev = j.revision;
    }
    check('كتابات متسلسلة تتقدم بالنسخة', rev === rev0 + 4);
  } finally {
    await srv.close();
  }

  // إعادة تشغيل: النسخة محفوظة، وتعديل خارجي أثناء الإيقاف يرفعها
  fs.writeFileSync(excelPath, wbBytes('external-while-off'));
  const srv2 = createScheduleServer({ excelPath, token, onLog: () => {} });
  const addr2 = await srv2.listen(0, '127.0.0.1');
  try {
    const info = await (await fetch('http://127.0.0.1:' + addr2.port + '/api/info', { headers: { 'x-ml-token': token } })).json();
    check('إعادة التشغيل ترصد التعديل الخارجي وترفع النسخة', info.revision >= 6);
  } finally { await srv2.close(); }

  console.log('serverCore: ' + passed + '/' + passed + ' passed');
})().catch((e) => { console.error(e); process.exit(1); });
