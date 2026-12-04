const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const sandbox={window:{}};
vm.runInNewContext(fs.readFileSync('payer-match.js','utf8'),sandbox,{filename:'payer-match.js'});
const m=sandbox.window.AjinPayerMatch;
assert.equal(typeof m.suggestBills,'function');
assert.equal(typeof m.suggestRows,'function');
const prior='2026-11|가상상회|1',current='2026-12|가상상회|1';
const bills={
  [prior]:{name:'가상상회',month:'2026-11',total:25000},
  [current]:{name:'가상상회',month:'2026-12',total:55000},
  other:{name:'예시식당',month:'2026-12',total:99000}
};
const aliases={'홍길동':'가상상회'};
assert.equal(m.suggestBills('가상상회',bills,{},[]).keys.length,2,
  'Multiple invoice months must not be preselected');
assert.equal(m.suggestBills('홍길동',bills,aliases,[{key:prior,amount:25000}]).keys.join(),current,
  'Confirmed payer alias should match only unpaid invoices');
assert.equal(m.suggestBills('예시식당',bills,{},[]).keys.join(),'other');
assert.equal(m.suggestBills('홍길동',bills,{},[]).keys.length,0,
  'Unconfirmed payer names must not guess unrelated customers');
assert.equal(m.suggestRows('홍길동',[{B:'가상상회'},{B:'예시식당'}],aliases).indices.join(),'0');
assert.equal(m.suggestRows('가상상회',[{B:'가상상회'},{B:'가상상회'}],{}).indices.length,2,
  'Duplicate Excel rows must be confirmed manually');
assert.equal(m.suggestBills('홍길동',bills,aliases,[{key:prior,amount:25000},{key:current,amount:55000}]).keys.length,0,
  'Fully-paid bills must not be suggested');
const html=fs.readFileSync('index.html','utf8');
for(const marker of ['id="receivables-summary"','id="receivables-search"','id="sms-unprocessed-only"',
  'id="sms-stats"','src="./payer-match.js"','confirm(question)','<meta name="application-version"']){
  assert.ok(html.includes(marker),'Missing V4.4 UI or explicit payment confirmation: '+marker);
}
console.log('V4.4 payer suggestions and required confirmation: 7 functional checks + UI checks passed');
