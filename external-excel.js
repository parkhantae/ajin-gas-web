/* V6.2: reconcile changes from a user-linked external Excel workbook.
 * Add verified deposit deltas, never silently cancel existing deposits. */
(function(root){
"use strict";
const val=(r,c)=>String(r?.[c]??"").trim();
const key=(r,m)=>m+"|"+r.B+"|"+r.row;
function reconcile({before,rows,month,unit,columns,book,initial=false}){
 const old=new Map((before||[]).map(r=>[key(r,month),r]));
 let next=book,changedBills=0,posted=0,count=0,warnings=[];
 const touched=new Set(),changes=[];
 for(const r of rows){
  if(r.inactive)continue;
  const k=key(r,month),p=old.get(k);
  if(initial||p&&(val(p,columns.amountColumn)!==val(r,columns.amountColumn)||val(p,columns.dateColumn)!==val(r,columns.dateColumn)))touched.add(k);
  if(!initial&&p&&val(p,"I")!==val(r,"I")){
   const match=root.AjinMeterLedger.resolve({rows,month,row:r,bills:next.bills,payments:next.payments});
   const amount=Number(r.I)*unit;
   if(match.bill&&(!match.warning||match.autoLinked)&&val(r,"I")!==""&&Number.isSafeInteger(amount)&&amount>=0&&match.bill.total!==amount){
    if(match.received>amount){warnings.push(r.B+": 변경 청구액이 기존 입금보다 적어 확인 필요");continue;}
    changes.push({key:match.ledgerKey,previousTotal:match.bill.total,newTotal:amount});
   }
  }
 }
 if(changes.length){next={...next,bills:root.AjinBillRevisions.apply(next.bills,changes)};changedBills=changes.length;}
 if(!columns.amountColumn||!columns.dateColumn){warnings.push("입금액·입금날짜 열을 찾지 못했습니다.");return {book:next,changedBills,posted,count,warnings};}
 const plan=root.AjinExcelReceipts.analyze({rows,month,unit,bills:next.bills,payments:next.payments,...columns});
 const candidates=plan.candidates.filter(c=>touched.has(c.sourceKey)&&(!next.bills[c.ledgerKey]||next.bills[c.ledgerKey].total===c.billTotal));
 const verified=candidates.filter(c=>{const r=rows.find(x=>key(x,month)===c.sourceKey);return r&&val(r,"I")!==""&&Number(r.I)*unit===c.billTotal;});
 if(verified.length){next=root.AjinExcelReceipts.apply(next,{candidates:verified});posted=verified.reduce((s,c)=>s+c.amount,0);count=verified.length;}
 warnings.push(...plan.warnings);
 if(verified.length!==candidates.length)warnings.push("엑셀 청구액과 장부가 다른 입금은 확인 필요");
 for(const r of rows){
  const k=key(r,month),p=old.get(k);
  if(!p||!touched.has(k))continue;
  const active=next.payments.filter(x=>!x.voided&&x.excelSourceKey===k);
  if(active.length&&val(p,columns.dateColumn)!==val(r,columns.dateColumn)&&val(p,columns.amountColumn)===val(r,columns.amountColumn))warnings.push(r.B+": 기존 등록 입금날짜 변경은 직접 확인 필요");
  if(val(r,columns.amountColumn)===""||Number(val(r,columns.amountColumn))===0){if(active.length)warnings.push(r.B+": 기존 입금 취소는 직접 확인 필요");}
 }
 return {book:next,changedBills,posted,count,warnings};
}
root.AjinExternalExcel={reconcile};
})(window);
