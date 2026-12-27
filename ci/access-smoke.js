'use strict';
// فحص حقيقي على ويندوز: يصدّر بيانات تجريبية إلى Access ويقرأ نسخة النظام راجعة
const path = require('path');
const fs = require('fs');
const { buildAccessFile } = require('../accessExport');
const tables = require('./access-payload.json');
const out = path.join(__dirname, 'smoke.accdb');
buildAccessFile({ payload: { tables }, targetPath: out, scriptPath: path.join(__dirname, '..', 'accessExport.ps1'), tmpDir: require('os').tmpdir() })
  .then(res => {
    const MDBReader = require('../accessReader.cjs').default;
    const sys = tables[tables.length - 1];
    const rows = new MDBReader(fs.readFileSync(out)).getTable(sys.name).getData();
    const join = list => list.filter(r => r.key === 'unitRecords').sort((a, b) => a.part - b.part).map(r => r.text).join('');
    const want = join(sys.rows.map(r => Object.fromEntries(sys.columns.map((c, i) => [c.name, r[i]]))));
    if (!want || join(rows) !== want) throw new Error('بيانات النظام المقروءة لا تطابق المصدَّرة');
    console.log('ACCESS OK', JSON.stringify(res.counts));
  })
  .catch(e => { console.error(e.message); process.exit(1); });
