/* V6.1: mobile meter corrections, separate from the original workbook. */
(function(root){
"use strict";
const cols=["A","C","D","E","F","G","H","I","_receiptAmount","_receiptDate"];
const key=(month,row)=>month+"|"+String(row.B)+"|"+String(row.row);
const snapshot=(row,receipt)=>Object.fromEntries(cols.map(c=>[c,String(row[c==="_receiptAmount"?receipt.amountColumn:c==="_receiptDate"?receipt.dateColumn:c]??"")]));
const same=(a,b)=>cols.every(c=>String(a?.[c]??"")===String(b?.[c]??""));
function applyRows(raw,month,receipt,edits){
 const conflicts=[];
 const rows=raw.map(r=>{
  const edit=edits?.[key(month,r)];
  if(!edit)return {...r};
  const now=snapshot(r,receipt);
  if(same(now,edit.values))return {...r};
  if(!same(now,edit.base)){conflicts.push(r.B+" (행 "+r.row+")");return {...r};}
  const next={...r};for(const c of cols){const col=c==="_receiptAmount"?receipt.amountColumn:c==="_receiptDate"?receipt.dateColumn:c;if(col)next[col]=edit.values[c];}
  return next;
 });
 Object.defineProperty(rows,"identityRows",{value:[...rows,...(raw.identityRows||[]).filter(r=>r.inactive)]});
 return {rows,conflicts};
}
function build(raw,current,month,receipt,unit,values,prior,at){
 if(!raw||!current||![1,1000].includes(unit)||!/^\d{4}-\d{2}$/.test(month))throw Error("검침 거래처를 먼저 선택하세요.");
 const num=(v,label,integer=false)=>{if(String(v??"").trim()===""||!Number.isFinite(Number(v))||Number(v)<0||(integer&&!Number.isSafeInteger(Number(v))))throw Error(label+"을 확인하세요.");return Number(v);};
 const cur=num(values.cur,"당월 검침"),prev=num(values.prev,"전월 검침"),rate=num(values.rate,"단가"),arrears=num(values.arrears,"미납 요금",true);
 if(cur<prev)throw Error("당월 검침이 전월보다 작습니다. 계량기 교체 등은 원본 확인 후 처리하세요.");
 const changed=cur!==Number(current.C)||prev!==Number(current.D)||rate!==Number(current.F)*unit||arrears!==Number(current.H)*unit;
 const usage=changed?Math.round((cur-prev)*1e8)/1e8:Number(current.E),fee=changed?Math.round(usage*rate):Math.round(Number(current.G)*unit),total=changed?fee+arrears:Math.round(Number(current.I)*unit);
 if(!Number.isSafeInteger(fee)||!Number.isSafeInteger(total))throw Error("청구금액을 확인하세요.");
 const base=snapshot(raw,receipt),before=snapshot(current,receipt);
 if(prior&&!same(base,prior.base)&&!same(base,prior.values))throw Error("원본 엑셀과 기존 앱 수정이 달라 자동 덮어쓰지 않습니다.");
 const next={...before,A:values.reading||"",...(changed?{C:String(cur),D:String(prev),E:String(usage),F:String(rate/unit),G:String(fee/unit),H:String(arrears/unit),I:String(total/unit)}:{})};
 if(receipt.amountColumn&&receipt.dateColumn){
  const a=String(values.receiptAmount??"").trim();next._receiptAmount=a===""?"":String(num(a,"입금액",true)/unit);
  next._receiptDate=values.receiptDate||"";
 }
 return {key:key(month,raw),edit:{base,values:next,previous:prior?.values||null,updatedAt:at||new Date().toISOString()},total};
}
function merge(a,b,review){
 const out={...(a||{})};for(const [k,v] of Object.entries(b||{})){
  const p=out[k];if(!p){out[k]=v;continue;}
  if(same(p.values,v.values)){if(String(v.updatedAt)>String(p.updatedAt))out[k]=v;continue;}
  if(v.previous&&same(v.previous,p.values)){out[k]=v;continue;}
  if(p.previous&&same(p.previous,v.values))continue;
  if(!review)throw Error("검침 수정 충돌: "+k+" · 원본과 기기별 수정 내용을 확인하세요.");
  out[k]=review(k,v,p);
 }return out;
}
root.AjinMeterEdits={key,snapshot,applyRows,build,merge};
})(window);
