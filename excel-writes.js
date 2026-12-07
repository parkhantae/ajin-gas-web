/* V6.9: immutable, exact-workbook-bound payment write requests. */
(function(root){
"use strict";
const sum=(book,key)=>(book.payments||[]).filter(p=>p.key===key&&!p.voided).reduce((s,p)=>s+Number(p.amount),0);
const pid=p=>p.signature||p.id||"";
function plan({before,book,rows,month,unit,columns,file,sheet,hash}){
 const jobs={},warnings=[];
 if(!file||!sheet||!/^([a-f0-9]{64})$/.test(hash||"")||![1,1000].includes(unit)||!columns?.amountColumn||!columns?.dateColumn)return {jobs,warnings:["원본 엑셀과 입금 열 확인 필요"]};
 const old=new Map((before.payments||[]).filter(p=>pid(p)).map(p=>[pid(p),p]));
 const affected=new Set((book.payments||[]).filter(p=>p.signature&&(!old.has(pid(p))||!!old.get(pid(p)).voided!==!!p.voided)).map(p=>p.key));
 for(const key of affected){
  const b=book.bills?.[key];if(!b||b.month!==month){warnings.push("다른 청구월 또는 검침 미연결: "+(b?.name||key));continue;}
  const matches=rows.filter(r=>!r.inactive&&month+"|"+r.B+"|"+r.row===key);
  if(matches.length!==1){warnings.push(b.name+": 정확한 검침 행 없음");continue;}
  const r=matches[0],prior=sum(before,key),total=sum(book,key),raw=String(r[columns.amountColumn]??"").trim();
  const excel=raw===""?0:Number(raw.replace(/,/g,""))*unit;
  const oldJob=Object.values(book.excelWrites||{}).filter(j=>j.hash===hash&&j.key===key&&j.total===prior).sort((a,b)=>b.at.localeCompare(a.at))[0];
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
  const r=rows.find(r=>!r.inactive&&month+"|"+r.B+"|"+r.row===j.key);
  if(!r||unit!==j.unit||columns?.amountColumn!==j.amountColumn||columns?.dateColumn!==j.dateColumn||sum(book,j.key)!==j.total){counts.held++;continue;}
  const amount=Number(String(r[j.amountColumn]??"").replace(/,/g,""))*unit;
  const date=root.AjinExcelReceipts.parseExcelDate(r[j.dateColumn],month);
  if(amount===j.total&&date.slice(0,10)===j.date.slice(0,10))counts.done++;
  else if(hash===j.hash)counts.pending++;
  else counts.held++;
 }
 return counts;
}
root.AjinExcelWrites={plan,merge,status};
})(window);