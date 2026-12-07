const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const html=fs.readFileSync('index.html','utf8');
const version=html.match(/application-version" content="(\d+\.\d+)"/)?.[1];
assert.ok(version&&Number(version)>=5,"Valid application version required");
assert.ok(html.includes("스마트 청구서 V"+version),"Displayed version must match application metadata");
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

const mobile={window:{}};
vm.runInNewContext(fs.readFileSync('meter-edits.js','utf8'),mobile);
const mod=mobile.window.AjinMeterEdits;
const raw=[{row:'2',B:'예시',C:'120',D:'100',E:'20',F:'7',G:'140',H:'10',I:'150',J:'0',K:''}];
const columns={amountColumn:'J',dateColumn:'K'},month='2026-11';
const edit=mod.build(raw[0],raw[0],month,columns,1000,{cur:125,prev:100,rate:7000,arrears:10000,receiptAmount:50000,receiptDate:'2026-12-05'},null);
assert.equal(edit.total,185000);
const patches={[edit.key]:edit.edit};
assert.equal(mod.applyRows(raw,month,columns,patches).rows[0].J,'50');
assert.equal(mod.applyRows(raw,month,columns,patches).rows[0].C,'125');
assert.equal(raw[0].C,'120');
assert.equal(mod.applyRows([{...raw[0],C:'121'}],month,columns,patches).conflicts.length,1);
console.log('Mobile meter edits: total, receipt, reload and external edit conflict PASS');

const other={window:{}};
vm.runInNewContext(fs.readFileSync('other-receipts.js','utf8'),other);
const stamp='2026-12-05T03:10:13.385Z';
const remote={type:'상호',label:'테스트 상호',payer:'테스트 입금자',updatedAt:stamp};
const local={payer:remote.payer,label:remote.label,type:remote.type,updatedAt:stamp};
assert.equal(other.window.AjinOtherReceipts.mergeMap({test:remote},{test:local}).test.label,remote.label);
assert.throws(()=>other.window.AjinOtherReceipts.mergeMap({test:remote},{test:{...local,label:'다른 상호'}}),/별도 입금 분류 충돌/);
console.log('Same payer classification with reordered JSON fields merges; genuine conflict remains protected');
