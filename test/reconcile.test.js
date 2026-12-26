'use strict';
// اختبارات منطق Excel في الواجهة: بناء المصنف، قراءة ورقة النظام،
// مصالحة الأوراق الظاهرة (تعديل/إضافة/حذف)، والتحقق الصارم.
// تُستخرج الدوال من app/index.html نفسها حتى تختبر الكود المشحون فعلاً.
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');
const XLSX = require('../app/xlsx.full.min.js');

const html = fs.readFileSync(path.join(__dirname, '..', 'app', 'index.html'), 'utf8');
const start = html.indexOf("const SYS_SHEET = 'بيانات_النظام';");
const end = html.indexOf('async function applyExcelData');
assert(start > 0 && end > start, 'تعذّر العثور على قسم Excel في index.html');
const section = html.slice(start, end);

const prelude = `
  const XLSX = __XLSX;
  let appData = {}, suppliers = [], requests = [];
  let designer = { name: 'MASTER LEADER', logo: '', font: '', color: '' };
  function __setState(s) { appData = s.appData; suppliers = s.suppliers; requests = s.requests; designer = s.designer; }
  function cleanName(v) { return String(v == null ? '' : v).replace(/\\s+/g, ' ').trim(); }
  function exactName(v) { return String(v == null ? '' : v).replace(/\\s+/g, ' ').trim(); }
  function normDigits(s) {
    return String(s == null ? '' : s)
      .replace(/[٠-٩]/g, d => String(d.charCodeAt(0) - 0x0660))
      .replace(/[۰-۹]/g, d => String(d.charCodeAt(0) - 0x06F0));
  }
  function getDateKey(y, m, d) { return String(y).padStart(4, '0') + '-' + String(m + 1).padStart(2, '0') + '-' + String(d).padStart(2, '0'); }
  function findSupplier(num) { return suppliers.find(s => s.number === num); }
`;
const ctx = { __XLSX: XLSX, console, btoa, atob, setTimeout };
vm.createContext(ctx);
const api = vm.runInContext(
  prelude + section +
  '\n;({ buildWorkbook, parseExcelWorkbook, bytesToBase64, base64ToBytes, __setState, validateExcelPayload });',
  ctx
);

let passed = 0;
function check(name, fn) {
  fn();
  passed++;
  console.log('ok - ' + name);
}

const state = {
  appData: {
    '2026-12-23': [
      { id: 'a1', supplier: '0001', company: 'شركة ألفا', orders: 5, requiredFrom: '', status: 'received', postponedTo: '', createdBy: 'TESTER' },
      { id: 'a2', supplier: '0002', company: 'شركة بيتا', orders: 3, requiredFrom: 'المخزن', status: '', postponedTo: '', createdBy: '' }
    ],
    '2026-12-24': [
      { id: 'a3', supplier: '0001', company: 'شركة ألفا', orders: 2, requiredFrom: '', status: 'postponed', postponedTo: '2026-12-28', createdBy: 'TESTER' }
    ]
  },
  suppliers: [{ number: '0001', name: 'شركة ألفا' }, { number: '0002', name: 'شركة بيتا' }],
  requests: [{ id: 'r1', supplier: '0001', note: 'عاجل', start: '2026-12-20', end: null }],
  designer: { name: 'مصمم اختبار', logo: '', font: '', color: '#123456' }
};
api.__setState(JSON.parse(JSON.stringify(state)));

function workbookBytes(wb) {
  return new Uint8Array(XLSX.write(wb, { bookType: 'xlsx', type: 'array' }));
}
function sheetAoa(wb, name) {
  return XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: '' });
}
function replaceSheet(wb, name, aoa) {
  wb.Sheets[name] = XLSX.utils.aoa_to_sheet(aoa);
}

check('roundtrip: buildWorkbook -> parseExcelWorkbook يعيد البيانات والمصمم', () => {
  const wb = api.buildWorkbook();
  assert.deepStrictEqual(wb.SheetNames, ['البيانات', 'الموردين', 'المطلوب', 'بيانات_النظام']);
  const parsed = api.parseExcelWorkbook(workbookBytes(wb));
  assert.strictEqual(parsed.hasSystem, true);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(parsed.visibleEdits)), []);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(parsed.data.appData)), state.appData);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(parsed.data.suppliers)), state.suppliers);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(parsed.data.requests)), state.requests);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(parsed.data.designer)), state.designer);
});

check('لا مستخدمين ولا كلمات مرور في ورقة النظام', () => {
  const wb = api.buildWorkbook();
  const sysText = JSON.stringify(sheetAoa(wb, 'بيانات_النظام'));
  assert(!/\busers\b|password/i.test(sysText), 'وجدت بيانات حسابات في Excel');
});

check('تعديل خارجي في الأوراق الظاهرة: تعديل وحذف وإضافة في كل ورقة', () => {
  const wb = api.buildWorkbook();
  // البيانات: تعديل طلبات a1، حذف a2، إضافة صف جديد بلا معرف وبحالة عربية وتاريخ كخلية تاريخ
  const rows = sheetAoa(wb, 'البيانات');
  const head = rows[0];
  const col = n => head.indexOf(n);
  rows[1][col('عدد الطلبات')] = 9;
  const kept = [head, rows[1], rows[3]];
  const newRow = new Array(head.length).fill('');
  newRow[col('التاريخ')] = new Date(Date.UTC(2026, 11, 25));
  newRow[col('رقم المورد')] = 2;
  newRow[col('اسم الشركة')] = 'شركة بيتا';
  newRow[col('عدد الطلبات')] = '٤';
  newRow[col('الحالة')] = 'تم الاستلام';
  kept.push(newRow);
  replaceSheet(wb, 'البيانات', kept);
  // الموردين: إعادة تسمية 0002 وإضافة مورد
  const sup = sheetAoa(wb, 'الموردين');
  sup[2][1] = 'شركة بيتا الجديدة';
  sup.push(['0003', 'شركة غاما']);
  replaceSheet(wb, 'الموردين', sup);
  // المطلوب: تعديل الملاحظة وإضافة سجل منتهٍ
  const req = sheetAoa(wb, 'المطلوب');
  req[1][2] = 'عاجل جداً';
  req.push(['0003', 'شركة غاما', 'متابعة', '2026-12-21', '2026-12-30']);
  replaceSheet(wb, 'المطلوب', req);

  const parsed = api.parseExcelWorkbook(workbookBytes(wb));
  assert.deepStrictEqual(JSON.parse(JSON.stringify(parsed.visibleEdits)).sort(), ['البيانات', 'المطلوب', 'الموردين'].sort());
  const day23 = parsed.data.appData['2026-12-23'];
  assert.strictEqual(day23.length, 1);
  assert.strictEqual(day23[0].orders, 9);
  const added = parsed.data.appData['2026-12-25'][0];
  assert(added.id, 'الصف الجديد بلا معرف');
  assert.strictEqual(added.supplier, '0002');
  assert.strictEqual(added.orders, 4);
  assert.strictEqual(added.status, 'received');
  assert.strictEqual(parsed.data.suppliers.length, 3);
  assert.strictEqual(parsed.data.suppliers[1].name, 'شركة بيتا الجديدة');
  assert.strictEqual(parsed.data.requests.length, 2);
  assert.strictEqual(parsed.data.requests[0].note, 'عاجل جداً');
  assert.strictEqual(parsed.data.requests[1].end, '2026-12-30');
  assert.strictEqual(parsed.data.designer.name, 'مصمم اختبار');
});

check('إعادة ترقيم مورد في ورقة الموردين تنعكس على المطلوب', () => {
  const wb = api.buildWorkbook();
  const sup = sheetAoa(wb, 'الموردين');
  sup[1][0] = '0010';
  replaceSheet(wb, 'الموردين', sup);
  const parsed = api.parseExcelWorkbook(workbookBytes(wb));
  assert.strictEqual(parsed.data.suppliers[0].number, '0010');
  assert.strictEqual(parsed.data.requests[0].supplier, '0010');
  assert.strictEqual(parsed.data.requests[0].id, 'r1');
});

check('حذف كل الصفوف من ورقة ظاهرة يعكس الحذف الكامل', () => {
  const wb = api.buildWorkbook();
  const rows = sheetAoa(wb, 'البيانات');
  replaceSheet(wb, 'البيانات', [rows[0]]);
  const parsed = api.parseExcelWorkbook(workbookBytes(wb));
  assert.deepStrictEqual(JSON.parse(JSON.stringify(parsed.data.appData)), {});
  assert(parsed.visibleEdits.includes('البيانات'));
});

check('ملف بلا ورقة نظام: يُبنى من الأوراق الظاهرة', () => {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet([
    { 'المعرف': 'x1', 'التاريخ': '2026-12-23', 'رقم المورد': '0007', 'اسم الشركة': 'شركة س', 'أضيف بواسطة': '', 'عدد الطلبات': 1, 'مطلوب لدى': '', 'الحالة': '', 'تاريخ الترحيل': '' }
  ]), 'البيانات');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet([{ 'رقم المورد': '0007', 'اسم المورد': 'شركة س' }]), 'الموردين');
  const parsed = api.parseExcelWorkbook(workbookBytes(wb));
  assert.strictEqual(parsed.hasSystem, false);
  assert.strictEqual(parsed.data.appData['2026-12-23'][0].company, 'شركة س');
  assert.strictEqual(parsed.data.designer, null);
});

check('رفض صارم: ورقة ظاهرة مفقودة مع وجود ورقة نظام', () => {
  const wb = api.buildWorkbook();
  delete wb.Sheets['المطلوب'];
  wb.SheetNames = wb.SheetNames.filter(n => n !== 'المطلوب');
  assert.throws(() => api.parseExcelWorkbook(workbookBytes(wb)), /المطلوب/);
});

check('رفض صارم: معرف مكرر / حالة مجهولة / تاريخ فاسد / رقم مورد مكرر', () => {
  let wb = api.buildWorkbook();
  let rows = sheetAoa(wb, 'البيانات');
  rows[2][0] = rows[1][0];
  replaceSheet(wb, 'البيانات', rows);
  assert.throws(() => api.parseExcelWorkbook(workbookBytes(wb)), /مكرر/);

  wb = api.buildWorkbook();
  rows = sheetAoa(wb, 'البيانات');
  rows[1][rows[0].indexOf('الحالة')] = 'حالة غريبة';
  replaceSheet(wb, 'البيانات', rows);
  assert.throws(() => api.parseExcelWorkbook(workbookBytes(wb)), /حالة/);

  wb = api.buildWorkbook();
  rows = sheetAoa(wb, 'البيانات');
  rows[1][rows[0].indexOf('التاريخ')] = 'ليس تاريخاً';
  replaceSheet(wb, 'البيانات', rows);
  assert.throws(() => api.parseExcelWorkbook(workbookBytes(wb)), /تاريخ/);

  wb = api.buildWorkbook();
  const sup = sheetAoa(wb, 'الموردين');
  sup.push(['0001', 'مكرر']);
  replaceSheet(wb, 'الموردين', sup);
  assert.throws(() => api.parseExcelWorkbook(workbookBytes(wb)), /مكرر/);
});

check('رفض صارم: أجزاء ورقة النظام ناقصة أو JSON تالف', () => {
  let wb = api.buildWorkbook();
  let sys = sheetAoa(wb, 'بيانات_النظام');
  sys = sys.filter(r => r[0] !== 'requests');
  replaceSheet(wb, 'بيانات_النظام', sys);
  assert.throws(() => api.parseExcelWorkbook(workbookBytes(wb)), /بيانات_النظام/);

  wb = api.buildWorkbook();
  sys = sheetAoa(wb, 'بيانات_النظام');
  const row = sys.find(r => r[0] === 'appData');
  row[2] = '{تالف';
  replaceSheet(wb, 'بيانات_النظام', sys);
  assert.throws(() => api.parseExcelWorkbook(workbookBytes(wb)), /تالفة/);
});

check('بيانات كبيرة: تقسيم JSON أجزاء وإعادة تجميعه', () => {
  const big = JSON.parse(JSON.stringify(state));
  for (let i = 0; i < 2000; i++) {
    big.appData['2026-12-23'].push({ id: 'big' + i, supplier: '0001', company: 'شركة ألفا فرع ' + i, orders: 1, requiredFrom: '', status: '', postponedTo: '', createdBy: 'TESTER' });
  }
  api.__setState(big);
  const wb = api.buildWorkbook();
  const sys = sheetAoa(wb, 'بيانات_النظام');
  assert(sys.filter(r => r[0] === 'appData').length > 1, 'لم يُقسَّم JSON');
  sys.forEach(r => assert(String(r[2]).length <= 32767));
  const parsed = api.parseExcelWorkbook(workbookBytes(wb));
  assert.strictEqual(parsed.data.appData['2026-12-23'].length, 2002);
  api.__setState(JSON.parse(JSON.stringify(state)));
});

check('base64: ArrayBuffer وUint8Array يتحولان صحيحاً', () => {
  const bytes = new Uint8Array([0, 1, 2, 250, 251, 252, 80, 75, 3, 4]);
  const fromU8 = api.bytesToBase64(bytes);
  const fromBuf = api.bytesToBase64(bytes.buffer.slice(0));
  assert.strictEqual(fromU8, fromBuf);
  assert.strictEqual([...api.base64ToBytes(fromU8)].join(','), [...bytes].join(','));
  const big = new Uint8Array(200000).map((_, i) => i % 251);
  assert.strictEqual(api.bytesToBase64(api.base64ToBytes(api.bytesToBase64(big))), api.bytesToBase64(big));
});

check('ملف غريب بلا أوراق معروفة يُرفض', () => {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['أ', 'ب'], [1, 2]]), 'ورقة1');
  assert.throws(() => api.parseExcelWorkbook(workbookBytes(wb)), /لا توجد أوراق/);
});


check('نص أطول من 32767: الحفظ ينجح والاستحضار كاملاً', () => {
  const long = 'ملاحظة طويلة '.repeat(4000); // ~56 ألف حرف
  const st = JSON.parse(JSON.stringify(state));
  st.requests[0].note = long;
  st.suppliers[0].name = 'شركة ' + 'ط'.repeat(40000);
  st.appData['2026-12-23'][0].company = st.suppliers[0].name;
  api.__setState(st);
  const wb = api.buildWorkbook();
  // كل خلية ظاهرة ضمن حد إكسيل
  ['البيانات', 'الموردين', 'المطلوب'].forEach(n =>
    sheetAoa(wb, n).flat().forEach(c => assert(String(c).length <= 32767, n)));
  const parsed = api.parseExcelWorkbook(workbookBytes(wb)); // كتابة فعلية لا ترمي
  assert.strictEqual(parsed.data.requests[0].note, long);
  assert.strictEqual(parsed.data.suppliers[0].name, st.suppliers[0].name);
  assert.strictEqual(parsed.data.appData['2026-12-23'][0].company, st.suppliers[0].name);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(parsed.visibleEdits)), []);
  api.__setState(JSON.parse(JSON.stringify(state)));
});

check('نص طويل + تعديل خارجي في ورقة أخرى: النص الكامل يبقى', () => {
  const long = 'س'.repeat(45000);
  const st = JSON.parse(JSON.stringify(state));
  st.requests[0].note = long;
  api.__setState(st);
  const wb = api.buildWorkbook();
  const aoa = sheetAoa(wb, 'الموردين');
  aoa[1][1] = 'شركة ألفا المعدلة';
  replaceSheet(wb, 'الموردين', aoa);
  const parsed = api.parseExcelWorkbook(workbookBytes(wb));
  assert.strictEqual(parsed.data.requests[0].note, long);
  assert.strictEqual(parsed.data.suppliers[0].name, 'شركة ألفا المعدلة');
  api.__setState(JSON.parse(JSON.stringify(state)));
});

check('تواريخ قبل سنة 1000 تُقرأ ولا تُعامل كتالف', () => {
  const st = JSON.parse(JSON.stringify(state));
  st.appData = { '0999-01-15': [{ id: 'old1', supplier: '0001', company: 'شركة قديمة', orders: 1, requiredFrom: '', status: '', postponedTo: '0999-02-01', createdBy: '' }] };
  st.requests = [{ id: 'r9', supplier: '0001', note: 'قديم', start: '0999-01-01', end: '0999-12-31' }];
  api.__setState(st);
  const parsed = api.parseExcelWorkbook(workbookBytes(api.buildWorkbook()));
  assert.strictEqual(Object.keys(parsed.data.appData)[0], '0999-01-15');
  assert.strictEqual(parsed.data.requests[0].start, '0999-01-01');
  // تعديل خارجي بتاريخ قديم بصيغة يوم/شهر/سنة
  const wb = api.buildWorkbook();
  const aoa = sheetAoa(wb, 'المطلوب');
  aoa[1][3] = '5/3/999';
  replaceSheet(wb, 'المطلوب', aoa);
  const p2 = api.parseExcelWorkbook(workbookBytes(wb));
  assert.strictEqual(p2.data.requests[0].start, '0999-03-05');
  api.__setState(JSON.parse(JSON.stringify(state)));
});

check('خطوط محلية: لا أي مرجع خارجي في الواجهة', () => {
  assert(!/https?:\/\//.test(html), 'وجد مرجع http خارجي');
  assert(html.includes('href="fonts.css"'));
  const css = fs.readFileSync(path.join(__dirname, '..', 'app', 'fonts.css'), 'utf8');
  assert(!/https?:\/\//.test(css));
  const files = [...css.matchAll(/url\(fonts\/([^)]+)\)/g)].map(m => m[1]);
  assert(files.length >= 40);
  files.forEach(f => assert(fs.existsSync(path.join(__dirname, '..', 'app', 'fonts', f)), f));
});

check('اسم طويل بمسافات مكررة يُحفظ كما هو دون تعديل خارجي كاذب', () => {
  const longName = 'شركة  ' + 'أ'.repeat(31000) + '   نهاية';
  const st = JSON.parse(JSON.stringify(state));
  st.suppliers[0].name = longName;
  st.appData['2026-12-23'][0].company = longName;
  api.__setState(st);
  const parsed = api.parseExcelWorkbook(workbookBytes(api.buildWorkbook()));
  assert.strictEqual(parsed.data.suppliers[0].name, longName);
  assert.strictEqual(parsed.data.appData['2026-12-23'][0].company, longName);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(parsed.visibleEdits)), []);
  api.__setState(JSON.parse(JSON.stringify(state)));
});

check('طلبات صفر خارجياً مرفوضة كالواجهة', () => {
  const st = JSON.parse(JSON.stringify(state));
  st.appData['2026-12-23'][0].orders = 0;
  assert.throws(() => api.validateExcelPayload(st), /عدد طلبات غير صالح/);
});

console.log(`\n${passed} reconcile tests passed`);
