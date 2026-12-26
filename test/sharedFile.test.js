'use strict';
// عشر عمليات منفصلة تكتب في ملف واحد معاً: لا تضيع أي إضافة.
const fs = require('fs'), os = require('os'), path = require('path'), assert = require('assert');
const { fork } = require('child_process');
const S = require('../sharedFile');
const HEAD = Buffer.from([0x50, 0x4b, 0x03, 0x04]);
const pack = (a) => Buffer.concat([HEAD, Buffer.from(JSON.stringify(a))]);
const unpack = (b) => JSON.parse(Buffer.from(b).subarray(4).toString());

async function worker(file, id) {
  for (let i = 0; i < 20; i++) {
    for (;;) {
      const cur = await S.readShared(file);
      const list = unpack(cur.bytes); list.push(id + '-' + i);
      try { if (!(await S.writeShared(file, pack(list), cur.hash)).conflict) break; } catch (e) { /* مشغول */ }
    }
  }
}
async function main() {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'ml-shared-'));
  const file = path.join(dir, 'data.xlsx');
  fs.writeFileSync(file, pack([]));
  await Promise.all(Array.from({ length: 10 }, (_, n) => new Promise((ok, no) =>
    fork(__filename, [file, 'w' + n]).on('exit', (c) => c ? no(new Error('worker ' + c)) : ok()))));
  const list = unpack(fs.readFileSync(file));
  assert.strictEqual(new Set(list).size, 200); assert.strictEqual(list.length, 200);
  console.log('ok - 10 processes x 20 writes: 200/200');
  // قفل متروك من جهاز انطفأ
  fs.writeFileSync(file + '.lock', 'dead');
  const cur = await S.readShared(file);
  assert.strictEqual((await S.writeShared(file, pack(['z']), cur.hash, { staleMs: 500 })).conflict, false);
  console.log('ok - stale lock recovered');
  assert.strictEqual((await S.writeShared(file, pack(['q']), 'old-hash')).conflict, true);
  console.log('ok - stale version refused');
  fs.unlinkSync(file);
  await assert.rejects(S.writeShared(file, pack([]), 'x'));
  assert(!fs.existsSync(file));
  console.log('ok - missing file is never recreated');
  console.log('# sharedFile: 4/4 passed');
}
(process.argv[2] ? worker(process.argv[2], process.argv[3]) : main())
  .then(() => process.exit(0), (e) => { console.error(e); process.exit(1); });
