const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const html=fs.readFileSync('index.html','utf8');
const version=html.match(/application-version" content="(\d+\.\d+(?:\.\d+)?)"/)?.[1];
assert.ok(version&&Number(version.split('.')[0])>=5,"Valid application version required");
assert.ok(html.includes("<title>아진가스 스마트 청구서 V"+version+"</title>"),"Displayed version must match application metadata");
assert.match(html,/const selectedBefore=selected\?/);
assert.match(html,/list\(selectedBefore\)/);
assert.match(html,/setInterval\(\(\)=>\{if\(!document\.hidden\)checkOriginalFile\(\)\.catch\(\(\)=>\{\}\)\},5000\)/);
assert.match(html,/window\.addEventListener\('focus',\(\)=>checkOriginalFile\(\)\.catch\(\(\)=>\{\}\)\)/);
assert.match(html,/excel-receipts-apply/,'Excel payment confirmation must remain available');
assert.match(html,/carry-review-payments/,'Carryover preview must point to pending Excel payments');
assert.match(html,/excel-apply-amounts/,'Amount changes still require user review');

const editorStart=html.indexOf("$('due-save').onclick=");
const editorEnd=html.indexOf("window.addEventListener('ajin-ledger-updated',()=>draw());",editorStart);
assert.ok(editorStart>=0&&editorEnd>editorStart);
const dueCode=html.slice(html.indexOf('function defaultDueDate('),html.indexOf('function valid(){'));
assert.ok(dueCode.includes('function draw()'),'The due date and invoice preview must be testable together');
const dueFields={month:{value:'2026-11'},due:{value:'',dataset:{},checkValidity:()=>true},'due-save':{},'due-status':{}};
const printed=[];
let serialized=null,saveAllowed=true;
const dueContext={
  db:{bills:{},payments:[]},$:id=>dueFields[id]||{value:''},
  ctx:{fillRect(){},strokeRect(){},fillText:text=>printed.push(text)},
  companyStamp:null,fmt:value=>value===''?'미입력':Number(value).toLocaleString('ko-KR'),persist:()=>{
    if(!saveAllowed)return false;
    serialized=JSON.stringify(dueContext.db);
    return true;
  }
};
vm.runInNewContext(dueCode+'\n'+html.slice(editorStart,editorEnd),dueContext);
assert.equal(dueContext.defaultDueDate('2026-11'),'2026-12-05');
assert.equal(dueContext.defaultDueDate('2026-12'),'2027-01-05');
assert.equal(dueContext.defaultDueDate('2027-01'),'2027-02-05');
assert.equal(dueContext.defaultDueDate('2026-13'),'');
assert.equal(dueContext.defaultDueDate(''),'');
assert.match(html,/<input id="due" type="date">/);
const billWithOldDue={month:'2026-11',due:'2026-12-07'};
const projectDue=vm.runInNewContext('invoiceDueDate',dueContext);
assert.equal(projectDue(billWithOldDue),'2026-12-05');
dueContext.draw();
assert.equal(dueFields.due.value,'2026-12-05');
dueFields.due.value='2026-12-09';
dueContext.draw();
assert.equal(dueFields.due.value,'2026-12-09','A redraw keeps the draft date');
assert.ok(printed.includes('납부기한 : 2026-12-05'),'Print uses the saved or default date');
dueFields['due-save'].onclick();
assert.ok(serialized);
dueContext.db=JSON.parse(serialized);
assert.equal(projectDue(billWithOldDue),'2026-12-09','The saved date applies to older bills after reload');
assert.ok(printed.includes('납부기한 : 2026-12-09'),'Saved date appears on the invoice');
dueFields.month.value='2026-12';
dueContext.draw();
assert.equal(dueFields.due.value,'2027-01-05','A different billing month still uses the default');
dueFields.month.value='2026-11';
dueContext.draw();
assert.equal(dueFields.due.value,'2026-12-09');
dueFields.due.value='2026-12-11';
saveAllowed=false;
dueFields['due-save'].onclick();
assert.equal(projectDue(billWithOldDue),'2026-12-09','A failed save keeps the previous date');
saveAllowed=true;
dueFields['due-save'].onclick();
assert.equal(projectDue(billWithOldDue),'2026-12-11','Saving again replaces the date for that month');

for(const [id,value] of [
  ['cur','3953.125'],['prev','2925'],['usage','1028.125'],
  ['fee','201000'],['arrears','12000'],['total','213000']
]){
  dueFields[id]={value};
}
printed.length=0;
dueContext.draw();
assert.ok(printed.includes('당 월 검 침 : 3953.125'),'The current reading keeps its decimal places without grouping');
assert.ok(printed.includes('전 월 검 침 : 2925'),'The previous reading has no thousands separators');
assert.ok(printed.includes('사 용 량 : 1028.125'),'Usage has no thousands separators');
assert.ok(printed.includes('이번달 요금 : 201,000 원'),'The monthly charge retains thousands separators');
assert.ok(printed.includes('미 납 요 금 : 12,000 원'),'Arrears retain thousands separators');
assert.ok(printed.includes('₩ 213,000 원'),'The total retains thousands separators');
dueFields.cur.value='0';
dueFields.prev.value='';
printed.length=0;
dueContext.draw();
assert.ok(printed.includes('당 월 검 침 : 0'),'Zero is a valid reading');
assert.ok(printed.includes('전 월 검 침 : 미입력'),'A blank reading retains its placeholder');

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
assert.throws(()=>other.window.AjinOtherReceipts.mergeMap({test:remote},{test:{...local,label:'다른 상호'}}),/중량판매 입금 분류 충돌/);
console.log('Same payer classification with reordered JSON fields merges; genuine conflict remains protected');

(async()=>{
 const zipCode=html.slice(html.indexOf('function unzip(buf)'),html.indexOf('// V5.9:'));
 const env={TextDecoder,DataView,Uint8Array,Uint32Array,Map,Set,Number,Error,Response,Blob,DecompressionStream};
 vm.runInNewContext(zipCode,env);
 const crc=bytes=>{let c=0xffffffff;for(const v of bytes){c^=v;for(let j=0;j<8;j++)c=(c&1)?(c>>>1)^0xedb88320:c>>>1;}return(c^0xffffffff)>>>0;};
 function archive(bad=false){
  const local=[],central=[];let offset=0;
  for(const [name,value] of [['xl/workbook.xml','<book/>'],['xl/worksheets/sheet1.xml','<sheet/>']]){
   const nm=Buffer.from(name),data=Buffer.from(value),h=Buffer.alloc(30),descriptor=Buffer.alloc(16),c=Buffer.alloc(46),checksum=crc(data);
   h.writeUInt32LE(0x04034b50);h.writeUInt16LE(20,4);h.writeUInt16LE(8,6);h.writeUInt16LE(nm.length,26);
   descriptor.writeUInt32LE(0x08074b50);descriptor.writeUInt32LE(checksum,4);descriptor.writeUInt32LE(data.length,8);descriptor.writeUInt32LE(data.length,12);
   c.writeUInt32LE(0x02014b50);c.writeUInt16LE(20,4);c.writeUInt16LE(20,6);c.writeUInt16LE(8,8);c.writeUInt32LE(checksum,16);c.writeUInt32LE(data.length+(bad?1:0),20);c.writeUInt32LE(data.length,24);c.writeUInt16LE(nm.length,28);c.writeUInt32LE(offset+(bad?1:0),42);
   local.push(h,nm,data,descriptor);central.push(c,nm);offset+=h.length+nm.length+data.length+descriptor.length;
  }
  const cd=Buffer.concat(central),end=Buffer.alloc(22);end.writeUInt32LE(0x06054b50);end.writeUInt16LE(2,8);end.writeUInt16LE(2,10);end.writeUInt32LE(cd.length,12);end.writeUInt32LE(offset,16);
  return Uint8Array.from(Buffer.concat([...local,cd,end])).buffer;
 }
 const good=env.unzip(archive());assert.equal(good.recovered,false);assert.equal(await good('xl/workbook.xml'),'<book/>');
 const damaged=env.unzip(archive(true));assert.equal(damaged.recovered,true);assert.equal(await damaged('xl/worksheets/sheet1.xml'),'<sheet/>');
 assert.match(html,/if\(workbookZip\.recovered\)throw Error/,'Damaged archive must not replace live billing data');
 console.log('ZIP integrity: good workbook accepted, incorrect central offsets identified, protected live state');
})().catch(e=>{console.error(e);process.exitCode=1;});

{
 const ctx={window:{}};
 for(const name of ['excel-receipts.js','excel-writes.js'])vm.runInNewContext(fs.readFileSync(name,'utf8'),ctx);
 const mod=ctx.window.AjinExcelWrites,key='2026-11|테스트고객|12';
 const book={bills:{[key]:{month:'2026-11',name:'테스트고객',total:122000}},payments:[{key,amount:122000,date:'12/01 10:00',signature:'sms'}]};
 const row={B:'테스트고객',row:'13',I:'122',J:'',K:''};
 const args={book,rows:[row],month:'2026-11',unit:1000,columns:{amountColumn:'J',dateColumn:'K'},file:'new.xlsx',sheet:'2026년 11월',hash:'a'.repeat(64)};
 const result=mod.recover(args),job=Object.values(result.jobs)[0];
 assert.equal(job.row,13);assert.equal(job.key,key);
 assert.equal(Object.keys(mod.recover({...args,book:{...book,excelWrites:{old:{...job,file:'old.xlsx'}}}}).jobs).length,1);
 assert.equal(Object.keys(mod.recover({...args,rows:[row,{...row,row:'14',inactive:true}]}).jobs).length,0);
 assert.equal(Object.keys(mod.recover({...args,rows:[{...row,J:'100',K:'12/1'}]}).jobs).length,0);
 assert.equal(Object.values(mod.plan({...args,before:{...book,payments:[]}}).jobs)[0].row,13);
 const partial={...book,payments:[{key,amount:22000,date:'11/30 10:00',signature:'earlier'}]};
 const complete={...book,payments:[...partial.payments,{key,amount:100000,date:'12/01 10:00',signature:'new'}]};
 const partialRow={...row,J:'22',K:'11/30'};
 const oldJob=Object.values(mod.plan({...args,rows:[partialRow],before:partial,book:complete}).jobs)[0];
 assert.equal(oldJob.previousAmount,22000);
 assert.equal(oldJob.previousDate,'2026-11-30');
 const newHash='b'.repeat(64);
 const rebasedArgs={...args,book:{...complete,excelWrites:{old:oldJob}},hash:newHash,rows:[partialRow]};
 const rebased=Object.values(mod.recover(rebasedArgs).jobs)[0];
 assert.equal(rebased.hash,newHash,'A pending write can move to a fresh version when the source cells are still identical');
 assert.equal(rebased.total,122000);
 assert.equal(Object.keys(mod.recover({...rebasedArgs,rows:[{...partialRow,J:'24'}]}).jobs).length,0);
 assert.equal(Object.keys(mod.recover({...rebasedArgs,rows:[{...partialRow,K:'11/30 12:00'}]}).jobs).length,0);
 const existing=mod.recover({...rebasedArgs,rows:[{...partialRow,J:'122',K:'12/1'}]});
 assert.equal(existing.already.length,1,'Already reflected deposits are recognized without writing again');
 assert.equal(Object.keys(existing.jobs).length,0);
 const manual={key,amount:122000,date:'2026-12-01'};
 const duplicateBook={...book,payments:[manual,...book.payments]};
 const reviewRow={...row,row:'12',J:'122',K:'12/01'};
 const duplicateArgs={...args,book:duplicateBook,rows:[reviewRow],includePending:true};
 const held=mod.recover(duplicateArgs);
 assert.equal(Object.keys(held.jobs).length,0,'Duplicate payments cannot write a higher total to the original');
 assert.equal(held.reviews[0].ledgerPaid,244000);
 assert.equal(held.reviews[0].originalPaid,122000);
 assert.equal(held.reviews[0].duplicateIndex,0,'Mark the unlinked record matching the same date and amount');
 assert.equal(mod.recover({...duplicateArgs,rows:[{...reviewRow,K:'12/02'}]}).reviews[0].duplicateIndex,null);
 const corrected=mod.recover({...duplicateArgs,book:{...duplicateBook,payments:[{...manual,voided:true},...book.payments]}});
 assert.equal(corrected.reviews.length,0);
 assert.equal(corrected.already.length,1,'A confirmed duplicate cancellation leaves the original payment matched');
 const mismatch=mod.recover({...duplicateArgs,rows:[{...reviewRow,I:'130'}]});
 assert.equal(mismatch.reviews[0].originalBill,130000,'Compare the same named row even if the invoice amount changed');
 assert.equal(Object.keys(mismatch.jobs).length,0,'Review-only row matching must not authorize a write');
  console.log('Writeback: moved row and renamed file supported; ambiguous rows and manual deposits protected');
}
