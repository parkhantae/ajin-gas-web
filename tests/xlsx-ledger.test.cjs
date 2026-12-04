const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const {TextEncoder}=require('node:util');
const ctx={window:{},TextEncoder};
vm.runInNewContext(fs.readFileSync('xlsx-ledger.js','utf8'),ctx);
const book={bills:{
 '2026-12|가스상회|2':{name:'가스상회',month:'2026-12',total:120000,due:'2026-12-20'},
 '2026-12|동명식당|4':{name:'동명식당',month:'2026-12',total:30000}
},payments:[
 {id:'one',key:'2026-12|가스상회|2',date:'12/04 12:00',amount:50000,payer:'홍길동'},
 {id:'two',key:'2026-12|가스상회|2',date:'12/04 14:00',amount:10000,payer:'김철수',voided:true,statusAt:'2026-12-04T05:00:00Z'},
 {id:'three',key:'2026-12|동명식당|4',date:'12/04 15:00',amount:30000,payer:'상호 일치'}
]};
const bytes=ctx.window.AjinXlsxLedger.exportXlsx(book);
assert.ok(bytes.length>1500);
assert.equal(bytes[0],0x50);assert.equal(bytes[1],0x4b);
fs.writeFileSync('tests/generated-ledger-verification.xlsx',Buffer.from(bytes));
console.log('Generated '+bytes.length+' bytes, with 2 bills, 3 payments and one canceled receipt');
