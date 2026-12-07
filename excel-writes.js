/* V6.9: immutable, exact-workbook-bound payment write requests. */
(function(root){
"use strict";
const sum=(book,key)=>(book.payments||[]).filter(p=>p.key===key&&!p.voided).reduce((s,p)=>s+Number(p.amount),0);
const pid=p=>p.signature||p.id||"";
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
  const prior=sum(before,key),total=sum(book,key),raw=String(r[columns.amountColumn]??"").trim();
  const excel=raw===""?0:Number(raw.replace(/,/g,""))*unit;
  const oldJob=Object.values(book.excelWrites||{}).filter(j=>j.file===file&&j.sheet===sheet&&j.hash===hash&&j.key===key&&j.row===Number(r.row)&&j.total===prior).sort((a,b)=>b.at.localeCompare(a.at))[0];
  if(!Number.isSafeInteger(excel)||excel<0||(!oldJob&&excel!==prior)||total<0||!Number.isSafeInteger(total)||total>Number(r.I)*unit||!Number.isSafeInteger(Number(r.I)*unit)){
    warnings.push(b.name+": 엑셀 수기 입금과 장부가 다르거나 초과 입금 · 확인 필요");continue;
  }
  const dates=(book.payments||[]).filter(p=>p.key===key&&!p.voided).map(p=>root.AjinExcelReceipts.parseExcelDate(p.date,month));
  if(dates.some(d=>!d)){warnings.push(b.name+": 실제 입금날짜 확인 필요");continue;}
  const date=dates.sort().at(-1)||"";
  const j={file,sheet,hash,key,row:Number(r.row),amountColumn:columns.amountColumn,dateColumn:columns.dateColumn,unit,total,date,at:new Date().toISOString()};
  const id=[hash,key,total,date,j.at].join("|");jobs[id]=j;
 }
 return {jobs,warnings};
}
function merge(a,b){const out={...(a||{})};const stable=x=>JSON.stringify(Object.fromEntries(Object.entries(x).sort(([a],[b])=>a.localeCompare(b))));for(const [k,v] of Object.entries(b||{})){if(out[k]&&stable(out[k])!==stable(v))throw Error("원본 엑셀 쓰기 요청 충돌");out[k]=v;}return out;}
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
// Recovery for already-confirmed SMS: never add payments or overwrite existing manual cells.
function recover({book,rows,month,unit,columns,file,sheet,hash}){
 const jobs={},warnings=[],already=[],pending=[];
 if(!file||!sheet||!/^[a-f0-9]{64}$/.test(hash||"")||![1,1000].includes(unit)||!columns?.amountColumn||!columns?.dateColumn)return {jobs,warnings:["원본 엑셀과 입금 열 확인 필요"],already,pending};
 const keys=new Set((book.payments||[]).filter(p=>p.signature&&!p.voided&&book.bills?.[p.key]?.month===month).map(p=>p.key));
 for(const key of keys){
  const bill=book.bills[key];
  const r=matchRow(book,rows,month,unit,key);
  const label=bill.name+" ("+(r?.row||key.split("|").at(-1))+"행)";
  if(!r){warnings.push(label+": 거래처·청구금액·검침 행 확인 필요");continue;}
  const total=sum(book,key),billTotal=Number(r.I)*unit;
  if(!Number.isSafeInteger(total)||total<=0||!Number.isSafeInteger(billTotal)||billTotal!==Number(bill.total)||total>billTotal){warnings.push(label+": 청구금액 또는 입금합계 확인 필요");continue;}
  const payments=book.payments.filter(p=>p.key===key&&!p.voided);
  const dates=payments.map(p=>root.AjinExcelReceipts.parseExcelDate(p.date,month));
  if(dates.some(d=>!d)){warnings.push(label+": 실제 입금날짜 확인 필요");continue;}
  const date=dates.sort().at(-1);
  const raw=String(r[columns.amountColumn]??"").trim(),rawDate=String(r[columns.dateColumn]??"").trim();
  const amount=raw===""?0:Number(raw.replace(/,/g,""))*unit;
  const cellDate=root.AjinExcelReceipts.parseExcelDate(rawDate,month);
  if(amount===total&&cellDate.slice(0,10)===date.slice(0,10)){already.push(label);continue;}
  if(amount!==0||rawDate||payments.some(p=>!p.signature)||rows.filter(x=>!x.inactive&&String(x.B).trim()===String(r.B).trim()&&Number(x.I)*unit===billTotal).length!==1){
   warnings.push(label+": 기존 수기 입금, 혼합 입금 또는 동일 청구행 확인 필요");continue;
  }
  const exists=Object.values(book.excelWrites||{}).some(j=>j.file===file&&j.sheet===sheet&&j.hash===hash&&j.key===key&&j.row===Number(r.row)&&j.total===total&&j.date===date);
  if(exists){pending.push(label);continue;}
  const j={file,sheet,hash,key,row:Number(r.row),amountColumn:columns.amountColumn,dateColumn:columns.dateColumn,unit,total,date,at:new Date().toISOString()};
  jobs[[hash,key,total,date,j.at].join("|")]=j;
 }
 return {jobs,warnings,already,pending};
}
root.AjinExcelWrites={plan,merge,status,recover};
})(window);