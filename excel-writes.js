/* V6.9: immutable, exact-workbook-bound payment write requests. */
(function(root){
"use strict";
const sum=(book,key)=>(book.payments||[]).filter(p=>p.key===key&&!p.voided).reduce((s,p)=>s+Number(p.amount),0);
const pid=p=>p.signature||p.id||"";
const readDate=(value,month)=>root.AjinExcelReceipts.parseExcelDate(value,month);
function worksheetAmount(row,column,unit){
 const raw=String(row[column]??"").trim();
 return raw===""?0:Number(raw.replace(/,/g,""))*unit;
}
// A moved row is eligible only when the name and billed amount uniquely match
// in both the full worksheet identity list and the ledger. Never guess repeats.
function matchRow(book,rows,month,unit,key){
 const bill=book.bills?.[key];
 if(!bill||bill.month!==month||!Number.isSafeInteger(Number(bill.total)))return null;
 const name=String(bill.name||"").trim(),amount=Number(bill.total);
 if(!name||amount<=0)return null;
 const identity=rows.identityRows||rows;
 const same=r=>String(r.B||"").trim()===name&&r.I!==""&&r.I!=null&&Number(r.I)*unit===amount;
 const candidates=identity.filter(same);
 const bills=Object.entries(book.bills||{}).filter(([k,b])=>b.month===month&&String(b.name||"").trim()===name&&Number(b.total)===amount);
 if(candidates.length!==1||candidates[0].inactive||bills.length!==1||bills[0][0]!==key)return null;
 const row=rows.find(r=>!r.inactive&&String(r.row)===String(candidates[0].row)&&same(r));
 return row||null;
}
function plan({before,book,rows,month,unit,columns,file,sheet,hash}){
 const jobs={},warnings=[];
 if(!file||!sheet||!/^([a-f0-9]{64})$/.test(hash||"")||![1,1000].includes(unit)||!columns?.amountColumn||!columns?.dateColumn)return {jobs,warnings:["원본 엑셀과 입금 열 확인 필요"]};
 const old=new Map((before.payments||[]).filter(p=>pid(p)).map(p=>[pid(p),p]));
 const affected=new Set((book.payments||[]).filter(p=>p.signature&&(!old.has(pid(p))||!!old.get(pid(p)).voided!==!!p.voided)).map(p=>p.key));
 for(const key of affected){
  const b=book.bills?.[key];if(!b||b.month!==month){warnings.push("다른 청구월 또는 검침 미연결: "+(b?.name||key));continue;}
  const r=matchRow(book,rows,month,unit,key);
  if(!r){warnings.push(b.name+": 거래처·청구금액·검침 행 확인 필요");continue;}
  const prior=sum(before,key),total=sum(book,key);
  const excel=worksheetAmount(r,columns.amountColumn,unit);
  const oldJob=Object.values(book.excelWrites||{}).filter(j=>j.file===file&&j.sheet===sheet&&j.hash===hash&&j.key===key&&j.row===Number(r.row)&&j.total===prior).sort((a,b)=>b.at.localeCompare(a.at))[0];
  if(!Number.isSafeInteger(excel)||excel<0||(!oldJob&&excel!==prior)||total<0||!Number.isSafeInteger(total)||total>Number(r.I)*unit||!Number.isSafeInteger(Number(r.I)*unit)){
    warnings.push(b.name+": 엑셀 수기 입금과 장부가 다르거나 초과 입금 · 확인 필요");continue;
  }
  const dates=(book.payments||[]).filter(p=>p.key===key&&!p.voided).map(p=>root.AjinExcelReceipts.parseExcelDate(p.date,month));
  if(dates.some(d=>!d)){warnings.push(b.name+": 실제 입금날짜 확인 필요");continue;}
  const date=dates.sort().at(-1)||"";
  const j={file,sheet,hash,key,row:Number(r.row),amountColumn:columns.amountColumn,dateColumn:columns.dateColumn,unit,total,date,at:new Date().toISOString(),
   previousAmount:excel,previousDate:readDate(r[columns.dateColumn],month)};
  const id=[hash,key,total,date,j.at].join("|");jobs[id]=j;
 }
 return {jobs,warnings};
}
function merge(a,b,review){
 const out={...(a||{})};
 const stable=x=>JSON.stringify(Object.fromEntries(Object.entries(x).sort(([a],[b])=>a.localeCompare(b))));
 for(const [k,v] of Object.entries(b||{})){
  const previous=out[k];
  if(previous&&stable(previous)!==stable(v)){
   if(!review)throw Error("원본 엑셀 쓰기 요청 충돌");
   out[k]=review(k,v,previous);
  }else out[k]=v;
 }
 return out;
}
function status({book,rows,month,unit,columns,file,sheet,hash}){
 const latest=new Map();
 for(const j of Object.values(book.excelWrites||{})){
  if(j.file!==file||j.sheet!==sheet)continue;
  const old=latest.get(j.key);
  if(!old||j.at>=old.at)latest.set(j.key,j);
 }
 const counts={done:0,pending:0,held:0};
 for(const j of latest.values()){
  const r=matchRow(book,rows,month,unit,j.key);
  if(!r||unit!==j.unit||columns?.amountColumn!==j.amountColumn||columns?.dateColumn!==j.dateColumn||sum(book,j.key)!==j.total){counts.held++;continue;}
  const amount=Number(String(r[j.amountColumn]??"").replace(/,/g,""))*unit;
  const date=root.AjinExcelReceipts.parseExcelDate(r[j.dateColumn],month);
  if(amount===j.total&&date.slice(0,10)===j.date.slice(0,10))counts.done++;
  else if(hash===j.hash&&Number(r.row)===j.row)counts.pending++;
  else counts.held++;
 }
 return counts;
}
// Recovery for confirmed SMS. A filled cell can be retried only when a prior write
// request captured the same amount and date before the workbook revision changed.
function reviewDetails({book,key,row,month,sheet,unit,columns,reason}){
 const bill=book.bills[key];
 const originalBill=row&&row.I!==""&&row.I!=null?Number(row.I)*unit:null;
 const amount=row?worksheetAmount(row,columns.amountColumn,unit):null;
 const date=row&&readDate(row[columns.dateColumn],month)||"";
 const payments=book.payments.flatMap((p,index)=>p.key===key&&!p.voided?[{
  index,amount:Number(p.amount),date:p.date,day:readDate(p.date,month).slice(0,10),
  payer:root.AjinPaymentMeta?.payerFor(p)||p.payer||"",fromSms:Boolean(p.signature)
 }]:[]);
 const ledgerPaid=sum(book,key);
 const pair=payments.length===2&&amount>0&&date&&payments.every(p=>p.amount===amount&&p.day===date.slice(0,10));
 const duplicate=pair&&payments.find(p=>p.fromSms)?payments.find(p=>!p.fromSms):null;
 return {key,name:bill.name,month,sheet,row:row?.row||key.split("|").at(-1),reason,
  originalBill:Number.isSafeInteger(originalBill)&&originalBill>=0?originalBill:null,
  originalPaid:Number.isSafeInteger(amount)&&amount>=0?amount:null,originalDate:date,
  ledgerBill:bill.total,ledgerPaid,payments,duplicateIndex:duplicate?.index??null};
}
function recover({book,rows,month,unit,columns,file,sheet,hash,includePending=false}){
 const jobs={},warnings=[],already=[],pending=[],confirmed=[],reviews=[];
 if(!file||!sheet||!/^[a-f0-9]{64}$/.test(hash||"")||![1,1000].includes(unit)||!columns?.amountColumn||!columns?.dateColumn)return {jobs,warnings:["원본 엑셀과 입금 열 확인 필요"],already,pending,confirmed,reviews};
 const keys=new Set((book.payments||[]).filter(p=>p.signature&&!p.voided&&book.bills?.[p.key]?.month===month).map(p=>p.key));
 for(const key of keys){
  const bill=book.bills[key];
  const r=matchRow(book,rows,month,unit,key);
  const label=bill.name+" ("+(r?.row||key.split("|").at(-1))+"행)";
  const warn=reason=>{
   warnings.push(label+": "+reason);
   if(!includePending)return;
   const exact=rows.filter(candidate=>!candidate.inactive&&String(candidate.row)===key.split("|").at(-1)&&candidate.B===bill.name);
   reviews.push(reviewDetails({book,key,row:r||(exact.length===1?exact[0]:null),month,sheet,unit,columns,reason}));
  };
  if(!r){warn("거래처·청구금액·검침 행 확인 필요");continue;}
  const total=sum(book,key),billTotal=Number(r.I)*unit;
  if(!Number.isSafeInteger(total)||total<=0||!Number.isSafeInteger(billTotal)||billTotal!==Number(bill.total)||total>billTotal){warn("청구금액 또는 입금합계 확인 필요");continue;}
  const payments=book.payments.filter(p=>p.key===key&&!p.voided);
  const dates=payments.map(p=>root.AjinExcelReceipts.parseExcelDate(p.date,month));
  if(dates.some(d=>!d)){warn("실제 입금날짜 확인 필요");continue;}
  const date=dates.sort().at(-1);
  const rawDate=String(r[columns.dateColumn]??"").trim();
  const amount=worksheetAmount(r,columns.amountColumn,unit);
  const cellDate=readDate(rawDate,month);
  const target={file,sheet,hash,key,row:Number(r.row),amountColumn:columns.amountColumn,dateColumn:columns.dateColumn,unit,total,date};
  if(amount===total&&cellDate.slice(0,10)===date.slice(0,10)){
   already.push(label);
   confirmed.push(key);
   if(includePending&&rawDate===date.slice(0,10)){
    jobs[[hash,key,total,date,"date-format"].join("|")]={...target,dateOnly:true};
   }
   continue;
  }
  const matchingJobs=Object.values(book.excelWrites||{}).filter(j=>
   j.file===file&&j.sheet===sheet&&j.key===key&&j.row===Number(r.row)&&j.total===total&&j.date===date&&
   j.unit===unit&&j.amountColumn===columns.amountColumn&&j.dateColumn===columns.dateColumn);
  const queued=matchingJobs.filter(j=>j.hash===hash).sort((a,b)=>String(b.at).localeCompare(String(a.at)))[0];
  if(queued){
   pending.push(label);
   if(includePending)jobs[[hash,key,total,date,queued.at].join("|")]=queued;
   continue;
  }
  const unchanged=Number.isSafeInteger(amount)&&amount>=0&&(!rawDate||cellDate)&&
   matchingJobs.some(j=>j.previousAmount===amount&&j.previousDate===cellDate);
  const empty=amount===0&&!rawDate&&payments.every(p=>p.signature);
  if(!empty&&!unchanged){
   warn("기존 수기 입금 또는 혼합 입금 확인 필요");continue;
  }
  const j={...target,at:new Date().toISOString(),previousAmount:amount,previousDate:cellDate};
  jobs[[hash,key,total,date,j.at].join("|")]=j;
 }
 return {jobs,warnings,already,pending,confirmed,reviews};
}
root.AjinExcelWrites={plan,merge,status,recover};
})(window);