const fs=require('fs'), assert=require('assert');
const html=fs.readFileSync(require('path').join(__dirname,'..','app','index.html'),'utf8');
// extract helper functions needed
function extract(name){
  const i=html.indexOf('function '+name+'(');
  assert(i>=0,name);
  let depth=0,j=html.indexOf('{',i);
  for(let k=j;k<html.length;k++){ if(html[k]==='{')depth++; else if(html[k]==='}'){depth--; if(!depth) return html.slice(i,k+1);} }
  throw new Error('unbalanced '+name);
}
global.XLSX=require('../app/xlsx.full.min.js');
// stubs mirroring app helpers (simplified digit handling)
global.toEnglishDigits=s=>String(s??'').replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/[۰-۹]/g,d=>'۰۱۲۳۴۵۶۷۸۹'.indexOf(d));
global.parseEnFloat=v=>{const n=parseFloat(toEnglishDigits(String(v??'')).replace(/,/g,''));return Number.isFinite(n)?n:NaN;};
global.UNIT_CATALOG=[{k:'carton',ar:'كرتون',en:'Carton'},{k:'packet',ar:'باكت',en:'Packet'},{k:'unit',ar:'حبة',en:'Unit'}];
global.UNIT_BY_KEY={carton:1,packet:1,unit:1};
global.safeNum=(v,f)=>{const n=parseFloat(toEnglishDigits(String(v??'')));return Number.isFinite(n)?n:(f===undefined?0:f);};
['cleanBarcodeList','recBarcodes','setRecBarcodes','normUnitText','normalizeCustomUnits','_xlCellText','_xlNum','_canonVal','rMoney','pricingFactor','deriveMarginPct','unifiedPieceValues','supKey','upsertSupPricing','applyUnifiedPricing','unifyGroupPricing','groupMarginPct','reconcileInventorySheet','reconcilePlainSheet','reconcileVisibleSheets'].forEach(n=>eval(extract(n)+' ;global.'+n+'='+n+';'));

function wbWith(invRows, supRows){
  const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(invRows),'المخزون');
  if(supRows) XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(supRows),'الموردين');
  return wb;
}
const baseData=()=>({unitRecords:[
 {id:'1-unit',itemNo:1,groupKey:'ITEM-1',unitType:'unit',name:'عصير',barcode:'1001',packFactor:1,qty:10,cost:2,sell:3,supplierCode:'S1',supplierName:'مورد أ',lastIn:'2026-12-01',lastSale:'-'},
 {id:'1-packet',itemNo:1,groupKey:'ITEM-1',unitType:'packet',name:'عصير',barcode:'1002',packFactor:12,qty:2,cost:20,sell:30,supplierCode:'S1',supplierName:'مورد أ',lastIn:'2026-12-01',lastSale:'-'}
],suppliers:[{id:'s1',code:'S1',name:'مورد أ',phone:'111'}]});
const invRow=(over={})=>({'رقم الصنف':1,'اسم الصنف':'عصير','رقم المورد':'S1','اسم المورد':'مورد أ','مفتاح الوحدة':'unit','الوحدة':'حبة','الباركود':'1001','الشد':1,'الكمية':10,'آخر إدخال':'2026-12-01','آخر بيع':'-','التكلفة':2,'البيع':3,...over});
const pktRow=(over={})=>invRow({'مفتاح الوحدة':'packet','الوحدة':'باكت','الباركود':'1002','الشد':12,'الكمية':2,'التكلفة':20,'البيع':30,...over});

let n=0; const ok=(name,fn)=>{fn();n++;console.log('ok -',name);};

ok('unchanged visible sheet -> no change',()=>{
  const d=baseData(); const ch=reconcileVisibleSheets(wbWith([invRow(),pktRow()],[{id:'s1',code:'S1',name:'مورد أ',phone:'111'}]),d);
  assert.deepStrictEqual(ch,[]); assert.strictEqual(d.unitRecords.length,2);
});
ok('manual qty/price/name edit reflects',()=>{
  const d=baseData(); const ch=reconcileVisibleSheets(wbWith([invRow({'الكمية':7,'البيع':3.5,'اسم الصنف':'عصير برتقال'}),pktRow()]),d);
  assert(ch.includes('المخزون'));
  const u=d.unitRecords.find(r=>r.unitType==='unit');
  assert.strictEqual(u.qty,7); assert.strictEqual(u.sell,3.5); assert.strictEqual(u.name,'عصير برتقال');
});
ok('new row added, deleted row removed',()=>{
  const d=baseData();
  const newRow=invRow({'رقم الصنف':2,'اسم الصنف':'حليب','الباركود':'2001','الكمية':5});
  reconcileVisibleSheets(wbWith([invRow(),newRow]),d); // packet row deleted, item2 added
  assert.strictEqual(d.unitRecords.length,2);
  assert(d.unitRecords.some(r=>r.itemNo===2&&r.name==='حليب'&&r.qty===5));
  assert(!d.unitRecords.some(r=>r.unitType==='packet'));
});
ok('supplier sheet edit reflects',()=>{
  const d=baseData(); const ch=reconcileVisibleSheets(wbWith([invRow(),pktRow()],[{id:'s1',code:'S1',name:'مورد أ',phone:'999'}]),d);
  assert(ch.includes('الموردين')); assert.strictEqual(String(d.suppliers[0].phone),'999');
});
ok('arabic digits in edited cells',()=>{
  const d=baseData(); reconcileVisibleSheets(wbWith([invRow({'الكمية':'١٥'}),pktRow()]),d);
  assert.strictEqual(d.unitRecords.find(r=>r.unitType==='unit').qty,15);
});
ok('missing inventory sheet -> untouched',()=>{
  const d=baseData(); const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet([{a:1}]),'أخرى');
  assert.deepStrictEqual(reconcileVisibleSheets(wb,d),[]);
  assert.strictEqual(d.unitRecords.length,2);
});
console.log('\n'+n+' reconcile tests passed');
