const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const html=fs.readFileSync('index.html','utf8');
assert.match(html,/application-version" content="5\.[0-9]+"/);
assert.match(html,/const selectedBefore=selected\?/);
assert.match(html,/list\(selectedBefore\)/);
assert.match(html,/setInterval\(\(\)=>\{if\(!document\.hidden\)checkOriginalFile\(\)\.catch\(\(\)=>\{\}\)\},5000\)/);
assert.match(html,/window\.addEventListener\('focus',\(\)=>checkOriginalFile\(\)\.catch\(\(\)=>\{\}\)\)/);
assert.match(html,/excel-receipts-apply/,'Excel payment confirmation must remain available');
assert.match(html,/carry-review-payments/,'Carryover preview must point to pending Excel payments');
assert.match(html,/excel-apply-amounts/,'Amount changes still require user review');
const start=html.indexOf('function list(preserved=null){');
const end=html.indexOf('function pick(){',start);
assert.ok(start>0&&end>start,'Customer-list handler must be testable');
const listCode=html.slice(start,end);
const select={
 options:[],value:'',
 replaceChildren(...args){this.options=args;this.value=args.length?String(args[0].value):'';}
};
const ui={search:{value:''},customer:select};
const sandbox={
 rows:[],selected:null,picked:null,Option:function Option(label,value){return {label,value:String(value)}},
 $:id=>ui[id],date:()=>'',draw:()=>{},
};
sandbox.pick=()=>{sandbox.picked=sandbox.rows[Number(ui.customer.value)]};
vm.runInNewContext(listCode,sandbox);
sandbox.rows=[
 {row:'8',B:'고객 갑'}, {row:'2',B:'고객 을'}, {row:'5',B:'고객 병'}
];
sandbox.list({row:'2',name:'고객 을'});
assert.equal(sandbox.picked.B,'고객 을','Saved Excel re-open should retain same customer');
sandbox.rows=[
 {row:'8',B:'고객 갑'}, {row:'10',B:'고객 을'}, {row:'5',B:'고객 병'}
];
sandbox.list({row:'2',name:'고객 을'});
assert.equal(sandbox.picked.B,'고객 을','Single matching name may follow a moved Excel row');
sandbox.rows=[
 {row:'8',B:'고객 갑'}, {row:'10',B:'고객 을'}, {row:'12',B:'고객 을'}
];
sandbox.list({row:'2',name:'고객 을'});
assert.equal(sandbox.picked.B,'고객 갑','Ambiguous same-name rows must not guess a customer');
console.log('Original Excel reload: existing customer preserved, moved row matched only if unique, ambiguity protected');
