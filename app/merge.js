'use strict';
/*
 * دمج ثلاثي لبيانات وضع الخادم: الأساس (آخر ما اتُّفق عليه مع السيرفر)
 * + تعديلات هذا الجهاز + ما على السيرفر الآن. تعديلات السجلات المختلفة
 * (أو الحقول المختلفة في السجل نفسه) تُدمج تلقائياً. التعارض فقط حين يغيّر
 * جهازان الحقل نفسه بقيمتين مختلفتين. الحذف مقابل التعديل: يبقى المعدَّل.
 */
(function (root) {
  const own = (o, k) => Object.prototype.hasOwnProperty.call(o, k);
  const stable = (v) => JSON.stringify(v, (k, x) => (x && typeof x === 'object' && !Array.isArray(x))
    ? Object.keys(x).sort().reduce((o, key) => { o[key] = x[key]; return o; }, {}) : x);
  const eq = (a, b) => stable(a) === stable(b);

  function toMaps(d) {
    const appts = new Map();
    Object.keys((d && d.appData) || {}).sort().forEach(date => {
      (d.appData[date] || []).forEach(it => appts.set(String(it.id), Object.assign({}, it, { __date: date })));
    });
    return {
      appts,
      suppliers: new Map(((d && d.suppliers) || []).map(s => [String(s.number), s])),
      requests: new Map(((d && d.requests) || []).map(r => [String(r.id), r])),
      users: new Map(((d && d.users) || []).map(u => [String(u.username).toLowerCase(), u]))
    };
  }

  function mergeRecord(b, l, r, prefer, onConflict) {
    const out = {};
    let clash = false;
    new Set([...Object.keys(l), ...Object.keys(r)]).forEach(f => {
      const lv = l[f], rv = r[f], bv = b ? b[f] : undefined;
      if (eq(lv, rv)) out[f] = rv;
      else if (b && eq(lv, bv)) out[f] = rv;
      else if (b && eq(rv, bv)) out[f] = lv;
      // العلامة التلقائية «لم يتم الاستلام» لا تتغلب على علامة وضعها مستخدم
      else if (f === 'status' && b && !bv && lv && rv && (lv === 'not_received' || rv === 'not_received')) out[f] = lv === 'not_received' ? rv : lv;
      else { clash = true; out[f] = prefer === 'local' ? lv : rv; }
    });
    if (clash) onConflict();
    return out;
  }

  function mergeMap(base, local, remote, prefer, type, conflicts) {
    const out = new Map();
    // ترتيب السيرفر أولاً ثم الإضافات الجديدة من هذا الجهاز
    new Set([...remote.keys(), ...local.keys()]).forEach(k => {
      const b = base.get(k), l = local.get(k), r = remote.get(k);
      if (l && r) out.set(k, mergeRecord(b, l, r, prefer, () => conflicts.push({ type, key: k, local: l, remote: r })));
      else if (l) { if (!b || !eq(b, l)) out.set(k, l); }   // جديد هنا، أو معدّل وحُذف هناك
      else if (r) { if (!b || !eq(b, r)) out.set(k, r); }   // جديد هناك، أو معدّل هناك وحُذف هنا
    });
    return out;
  }

  function mergeData(base, local, remote, prefer) {
    const isEmpty = (m) => !m.appts.size && !m.suppliers.size && !m.requests.size;
    let B = toMaps(base);
    const L = toMaps(local), R = toMaps(remote);
    // بيانات محلية فارغة كلياً (تعذّر تحميلها مثلاً) لا تُعدّ حذفاً لكل شيء
    if (isEmpty(L)) B = toMaps(null);
    const conflicts = [];
    const appData = {};
    mergeMap(B.appts, L.appts, R.appts, prefer, 'appointment', conflicts).forEach(item => {
      const { __date, ...rest } = item;
      (appData[__date] = appData[__date] || []).push(rest);
    });
    const suppliers = [...mergeMap(B.suppliers, L.suppliers, R.suppliers, prefer, 'supplier', conflicts).values()];
    const requests = [...mergeMap(B.requests, L.requests, R.requests, prefer, 'request', conflicts).values()];
    const bd = base && base.designer, ld = local && local.designer, rd = remote && remote.designer;
    let designer = rd || ld || null;
    if (ld && rd && !eq(ld, rd) && bd && eq(rd, bd)) designer = ld;
    // المستخدمون: تعارضهم يُحسم بصمت (بلا نافذة تعرض حساباتهم). ملف بلا مستخدمين لا يعني حذفهم
    let users = (local && local.users) || [];
    if (remote && remote.users) {
      const hasBase = !!(base && base.users);
      users = [...mergeMap(toMaps(hasBase ? base : null).users, toMaps(local).users, R.users, 'remote', 'user', []).values()];
    }
    return { data: { version: (remote || local).version, appData, suppliers, requests, designer, users }, conflicts };
  }

  // مقارنة لا تتأثر بترتيب السجلات ولا بالأيام الفارغة
  function sameData(a, b) {
    const canon = (d) => {
      const m = toMaps(d);
      const sorted = (x) => [...x.keys()].sort().map(k => x.get(k));
      return stable([sorted(m.appts), sorted(m.suppliers), sorted(m.requests), (d && d.designer) || null, sorted(m.users)]);
    };
    return canon(a) === canon(b);
  }

  const api = { mergeData, sameData };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.MLMerge = api;
})(this);
