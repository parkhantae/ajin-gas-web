(function(root){
"use strict";
const money=value=>value==null?"확인 필요":Number(value).toLocaleString("ko-KR")+"원";
function attach({apply}){
 const dialog=document.getElementById("original-review-dialog");
 const message=document.getElementById("original-review-message"),list=document.getElementById("original-review-items");
 const openers=[...document.querySelectorAll("[data-original-review-open]")];
 const close=document.getElementById("original-review-close");
 let entries=[],fingerprint="",busy=false;
 function el(tag,value){const element=document.createElement(tag);if(value!==undefined)element.textContent=value;return element;}
 function action(label,detail,change){
  const button=el("button",label);
  button.type="button";
  button.disabled=busy;
  button.onclick=async()=>{
   if(busy||!confirm(detail))return;
   busy=true;
   close.disabled=true;
   message.textContent="최신 자료를 확인하는 중입니다.";
   for(const item of list.querySelectorAll("button"))item.disabled=true;
   try{message.textContent=await apply(change);}
   catch(e){message.textContent=String(e.message||e);}
   finally{
    busy=false;
    close.disabled=false;
    for(const item of list.querySelectorAll("button"))item.disabled=false;
   }
  };
  return button;
 }
 function differences(item){
  const summary=el("dl");
  summary.className="sync-review-values";
  for(const [source,lines] of [
   ["OneDrive 원본",["청구 "+money(item.originalBill),"입금 "+money(item.originalPaid),"입금일 "+(item.originalDate||"미확인")]],
   ["입금 장부",["청구 "+money(item.ledgerBill),"입금 합계 "+money(item.ledgerPaid)]]
  ]){
   const box=el("div");
   box.append(el("dt",source),el("dd",lines.join("\n")));
   summary.append(box);
  }
  return summary;
 }
 function render(){
  const groups=entries.map(item=>{
   const group=el("fieldset"),title=item.sheet+" · "+item.name+" "+item.row+"행";
   group.append(el("legend",title),el("p",item.reason),differences(item));
   if(item.originalBill!==null&&item.originalBill!==item.ledgerBill&&item.ledgerPaid<=item.originalBill){
    group.append(action("원본 청구금액을 장부에 적용",
     title+"의 장부 청구금액을 "+money(item.ledgerBill)+"에서 "+money(item.originalBill)+"으로 수정할까요?",
     {key:item.key,kind:"bill"}));
   }
   if(item.duplicateIndex!==null)group.append(el("p","원본의 입금액과 같은 날짜·금액의 내역이 두 건 있습니다. 은행 거래 내역을 확인해 중복 건만 취소하세요."));
   for(const payment of item.payments){
    const detail=[payment.fromSms?"입금 문자 연결":"문자 연결 없는 기록",payment.payer,payment.date,money(payment.amount)].filter(Boolean).join(" · ");
    const record=el("div");
    record.className="original-review-payment";
    record.append(el("p",detail),action(payment.index===item.duplicateIndex?"중복 의심 건 취소":"이 입금 기록 취소",
     title+"\n"+detail+"\n이 입금 기록을 장부에서 취소할까요? 이전 입금 내역에서 복원할 수 있습니다.",
     {key:item.key,kind:"void",index:payment.index}));
    group.append(record);
   }
   return group;
  });
  list.replaceChildren(...(groups.length?groups:[el("p","현재 확인이 필요한 입금 건이 없습니다.")]));
 }
 function update(next){
  const current=JSON.stringify(next);
  const changed=current!==fingerprint;
  entries=next;
  fingerprint=current;
  for(const opener of openers)opener.hidden=!entries.length;
  if(changed&&dialog.open)render();
 }
 for(const opener of openers)opener.addEventListener("click",()=>{
  if(!entries.length||dialog.open)return;
  message.textContent="";
  render();
  dialog.showModal();
 });
 close.onclick=()=>dialog.close();
 dialog.addEventListener("cancel",e=>{if(busy)e.preventDefault();});
 return {update};
}
root.AjinOriginalReview={attach};
})(window);
