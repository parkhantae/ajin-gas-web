const assert=require('node:assert/strict');
const vm=require('node:vm');
const fs=require('node:fs');
const src=fs.readFileSync('sync.js','utf8');
const ledgerSrc=fs.readFileSync('ledger-ops.js','utf8');
const billRevisionsSrc=fs.readFileSync('bill-revisions.js','utf8');
const context={window:{},setTimeout,clearTimeout};
vm.createContext(context);vm.runInContext(ledgerSrc,context);vm.runInContext(billRevisionsSrc,context);vm.runInContext(fs.readFileSync('other-receipts.js','utf8'),context);vm.runInContext(src,context);
const bill={name:'Test',month:'2026-12',total:1000,due:''};
const sms={key:'2026-12|Test|3',amount:100,date:'12/04 11:00',signature:'bank|event1'};
const sms2={key:'2026-12|Test|3',amount:150,date:'12/04 12:00',signature:'bank|event2'};
const clone=x=>JSON.parse(JSON.stringify(x));
async function test(){
 let local={bills:{a:clone(bill)},payments:[clone(sms),clone(sms2)],payerMap:{}};
 let server={payload:{bills:{a:clone(bill)},payments:[clone(sms)],payerMap:{}},updated_at:'2026-12-04T05:03:54.851+00:00'};
 let writes=0;
 async function request(path,opts){
  if(path.startsWith('/rest/v1/ajin_backup?select='))return [clone(server)];
  if(path.startsWith('/rest/v1/ajin_backup?updated_at=eq.')){
   const expected=decodeURIComponent(path.split('eq.')[1]);
   if(expected!==server.updated_at)return [];
   const payload=JSON.parse(opts.body);
   server.payload=payload.payload;
   server.updated_at=payload.updated_at;
   writes++;
   return [clone(server)];
  }
  throw Error('unknown path '+path);
 }
 const sync=context.window.AjinSync.attach({
  request,notice:()=>{},isLoggedIn:()=>true,
  read:()=>local,apply:merged=>(local=clone(merged),true)
 });
 assert.equal(await sync.sync(),true);
 assert.equal(local.payments.length,2);
 assert.equal(server.payload.payments.length,2);
 assert.equal(writes,1);
 assert.equal(await sync.sync(),true);
 assert.equal(writes,1,'repeat sync must not rewrite server');
 const other=context.window.AjinOtherReceipts;
 const fromPhone={date:'12/22 09:00',account:'*01',amount:500,name:'Test A'};
 const fromComputer={date:'12/22 09:01',account:'*01',amount:600,name:'Test B'};
 const firstKey=other.sig(fromPhone),secondKey=other.sig(fromComputer);
 const firstTime='2026-12-22T00:00:00.000Z';
 local=other.exclude(local,fromPhone,firstTime);
 server.payload=other.exclude(server.payload,fromComputer,firstTime);
 assert.equal(await sync.sync(),true);
 assert.equal(other.isExcluded(local,firstKey),true);
 assert.equal(other.isExcluded(server.payload,secondKey),true);
 local=other.restoreExcluded(local,firstKey,'2026-12-22T00:01:00.000Z');
 assert.equal(await sync.sync(),true);
 assert.equal(other.isExcluded(server.payload,firstKey),false,'restore must override a stale exclusion');
 assert.equal(other.isExcluded(local,secondKey),true);
 assert.equal(local.payments.length,2,'syncing exclusions and restores must not create payments');
 const weightSale={date:'12/22 09:02',account:'*01',amount:700,name:'Test C'};
 const receiptKey=other.sig(weightSale);
 local=other.save(local,weightSale,'Test store','상호','2026-12-22T00:02:00.000Z');
 assert.equal(await sync.sync(),true);
 assert.equal(other.activeReceipts(server.payload).length,1);
 const staleDevice=clone(local);
 local=other.changeReceiptStatus(local,receiptKey,true,'2026-12-22T00:03:00.000Z');
 assert.equal(await sync.sync(),true);
 assert.equal(other.activeReceipts(server.payload).length,0);
 assert.equal(other.receipt(server.payload,receiptKey).voided,true);
 local=clone(staleDevice);
 assert.equal(await sync.sync(),true);
 assert.equal(other.activeReceipts(local).length,0,'A stale device cannot restore a deleted receipt');
 local=other.changeReceiptStatus(local,receiptKey,false,'2026-12-22T00:04:00.000Z');
 assert.equal(await sync.sync(),true);
 assert.equal(other.activeReceipts(server.payload)[0].amount,700);
 assert.equal(local.payments.length,2,'A weight sale cancellation cannot affect meter payments');
 local.invoiceDueDates={'2026-11':{date:'2026-12-09',at:'2026-12-22T00:05:00.000Z'}};
 server.payload.invoiceDueDates={'2026-12':{date:'2027-01-08',at:'2026-12-22T00:04:00.000Z'}};
 assert.equal(await sync.sync(),true);
 assert.equal(local.invoiceDueDates['2026-12'].date,'2027-01-08');
 assert.equal(server.payload.invoiceDueDates['2026-11'].date,'2026-12-09');
 local.invoiceDueDates['2026-11']={date:'2026-12-07',at:'2026-12-22T00:03:00.000Z'};
 assert.equal(await sync.sync(),true);
 assert.equal(local.invoiceDueDates['2026-11'].date,'2026-12-09','A stale device cannot replace the saved deadline');
 local.invoiceDueDates['2026-11']={date:'2026-12-11',at:'2026-12-22T00:07:00.000Z'};
 assert.equal(await sync.sync(),true);
 assert.equal(server.payload.invoiceDueDates['2026-11'].date,'2026-12-11');
 const beforeConflict=writes;
 local.bills.a.total=2000;
 assert.equal(await sync.sync(),false);
 assert.equal(writes,beforeConflict,'conflicting bills must not overwrite cloud');
 assert.equal(server.payload.bills.a.total,1000);
 console.log('PASS: payment merge, deduplication, idempotence, conflict protection');
}
test().catch(err=>{console.error(err);process.exit(1)});
