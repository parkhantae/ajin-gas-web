const assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm');
const window={AjinPaymentMeta:{payerFor:p=>p?.payer||''}};
vm.runInNewContext(fs.readFileSync('meter-ledger.js','utf8'),{window});
const resolve=window.AjinMeterLedger.resolve;
const month='2026-11',name='가상상회';
const manualKey=month+'|'+name+'|manual';
const row={row:'7',B:name,C:120,F:3,I:90};
const bills={[manualKey]:{name,month,total:90000}};
const payments=[
 {id:'manual-1',key:manualKey,amount:25000,date:'12/03 09:15',payer:'홍길동'},
 {id:'manual-2',key:manualKey,amount:10000,date:'12/04 18:10',payer:'김영수'},
 {id:'manual-3',key:manualKey,amount:2000,date:'12/05 10:00',voided:true,payer:'홍길동'}
];
const args={rows:[row],month,row,bills,payments};
const snapshot=JSON.stringify(args);
let item=resolve(args);
assert.equal(item.autoLinked,true);
assert.equal(item.ledgerKey,manualKey);
assert.equal(item.sourceKey,month+'|'+name+'|7');
assert.equal(item.received,35000);
assert.equal(item.paymentDetails.length,3);
assert.equal(item.paymentDetails[0].date,'12/03 09:15');
assert.equal(item.paymentDetails[2].voided,true);
assert.equal(JSON.stringify(args),snapshot,'Mapping must not rewrite existing payments or bills');
assert.equal(resolve({...args,month:'2026-12'}).received,0,'Do not apply November money to December invoices');
const unrelated=resolve({...args,row:{...row,B:'다른상회'},rows:[{...row,B:'다른상회'}]});
assert.equal(unrelated.received,0,'Do not guess another customer');
const duplicateRows=resolve({...args,rows:[row,{...row,row:'9'}]});
assert.equal(duplicateRows.autoLinked,false,'Two reading rows must not guess');
assert.equal(duplicateRows.received,0);
assert.match(duplicateRows.warning,/여러 개/);
const twoBills=resolve({...args,bills:{...bills,[month+'|'+name+'|old']:{name,month,total:12000}}});
assert.equal(twoBills.received,0,'Two invoices must not merge');
assert.match(twoBills.warning,/여러 개/);
const directKey=month+'|'+name+'|7';
const direct=resolve({...args,bills:{[directKey]:{name,month,total:90000}},payments:payments.map(p=>({...p,key:directKey}))});
assert.equal(direct.autoLinked,false);
assert.equal(direct.received,35000,'Ordinary manual entry attached to a meter row must count');
const mixed=resolve({...args,bills:{...bills,[directKey]:{name,month,total:90000}}});
assert.equal(mixed.received,0,'Never combine two separate invoices automatically');
assert.match(mixed.warning,/중복/);
console.log('Meter ledger: manual entries linked only for unique customer/month, safe on ambiguous bills.');
