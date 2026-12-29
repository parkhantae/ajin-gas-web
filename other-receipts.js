/* SMS classifications for separate receipts and excluded messages. */
(function(root){
"use strict";
const own=(o,k)=>Object.prototype.hasOwnProperty.call(o||{},k);
const payerKey=s=>String(s||"").normalize("NFC").trim().replace(/\s+/g," ").toLowerCase();
const sig=r=>[r.date,r.account,Number(r.amount),r.name].join("|");
const alias=(book,name)=>{const k=payerKey(name);return k&&own(book.otherPayers,k)?book.otherPayers[k]:null;};
const receipt=(book,signature)=>own(book.otherReceipts,signature)?book.otherReceipts[signature]:null;
const activeReceipts=book=>Object.values(book.otherReceipts||{}).filter(root.AjinLedgerOps.active);
function changeReceiptStatus(book,signature,voided,when){
 const prior=receipt(book,signature);
 if(!prior)throw Error("중량판매 입금 내역을 찾을 수 없습니다.");
 if(Boolean(prior.voided)===voided)return book;
 const updated=root.AjinLedgerOps.changeStatus(prior,voided,when);
 return {...book,otherReceipts:{...book.otherReceipts,[signature]:updated}};
}
const isExcluded=(book,signature)=>own(book.smsExclusions,signature)&&book.smsExclusions[signature]?.excluded===true;
function exclude(book,r,at=new Date().toISOString()){
 const signature=sig(r);
 if((book.payments||[]).some(p=>p.signature===signature)||receipt(book,signature))
  throw Error("이미 등록된 입금 문자입니다.");
 const entry={date:r.date,account:r.account,amount:Number(r.amount),name:r.name,excluded:true,updatedAt:at};
 return {...book,smsExclusions:{...book.smsExclusions,[signature]:entry}};
}
function restoreExcluded(book,signature,at=new Date().toISOString()){
 if(!isExcluded(book,signature))return book;
 const entry={...book.smsExclusions[signature],excluded:false,updatedAt:at};
 return {...book,smsExclusions:{...book.smsExclusions,[signature]:entry}};
}
function save(book,r,label,type,at){
 const name=String(r.name||"").trim(),key=payerKey(name),display=String(label||"").trim();
 if(!key||!display||display.length>100||!["상호","개인"].includes(type)||!Number.isSafeInteger(Number(r.amount))||Number(r.amount)<=0||!r.date)throw Error("입금자·표시 이름·금액을 확인하세요.");
 const signature=sig(r);
 if(isExcluded(book,signature))throw Error("제외 내역에서 이 문자를 먼저 복원하세요.");
 if((book.payments||[]).some(p=>p.signature===signature))throw Error("이미 체적검침 입금 장부에 등록된 문자입니다.");
 const prior=receipt(book,signature);
 if(prior)throw Error("이미 중량판매 입금으로 등록됐습니다.");
 const stamp=at||new Date().toISOString();
 return {...book,otherPayers:{...(book.otherPayers||{}),[key]:{payer:name,label:display,type,updatedAt:stamp}},otherReceipts:{...(book.otherReceipts||{}),[signature]:{signature,payer:name,label:display,type,amount:Number(r.amount),date:r.date,updatedAt:stamp}}};
}
function changeAlias(book,name,label,type,at){
 const k=payerKey(name),display=String(label||"").trim();
 if(!k||!display||display.length>100||!["상호","개인","해제"].includes(type))throw Error("표시 이름을 확인하세요.");
 return {...book,otherPayers:{...(book.otherPayers||{}),[k]:{payer:String(name).trim(),label:display,type,updatedAt:at||new Date().toISOString()}}};
}
const stable=v=>JSON.stringify(v,(_,x)=>x&&typeof x==="object"&&!Array.isArray(x)?Object.fromEntries(Object.entries(x).sort(([a],[b])=>a.localeCompare(b))):x);
function mergeMap(a,b,review){
 const out={...(a||{})};
 for(const [k,v] of Object.entries(b||{})){
  const prev=out[k];if(!prev||String(v.updatedAt||"")>String(prev.updatedAt||""))out[k]=v;
  else if(String(v.updatedAt||"")===String(prev.updatedAt||"")&&stable(v)!==stable(prev)){
   if(!review)throw Error("중량판매 입금 분류 충돌: "+k);
   out[k]=review(k,v,prev);
  }
 }
 return out;
}
function mergeReceipts(a,b,review){
 const out={...(a||{})};
 for(const [k,v] of Object.entries(b||{})){
  const p=out[k];
  if(p&&(p.amount!==v.amount||p.label!==v.label||p.type!==v.type||p.payer!==v.payer||p.date!==v.date)){
   if(!review)throw Error("동일 문자의 중량판매 입금 분류 충돌");
   out[k]=review(k,v,p);
   continue;
  }
  if(!p)out[k]=v;
  else if(p.voided||v.voided||p.statusAt||v.statusAt){
   const {voided,statusAt,voidReason}=root.AjinLedgerOps.mergePayment(p,v);
   out[k]={...p,voided,statusAt,voidReason};
  }
 }return out;
}
root.AjinOtherReceipts={payerKey,sig,alias,receipt,activeReceipts,changeReceiptStatus,save,changeAlias,mergeMap,mergeReceipts,isExcluded,exclude,restoreExcluded};
})(window);
