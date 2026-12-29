(function(root){
"use strict";
const titles={
 payer:"입금자–거래처 연결",
 billAmount:"청구금액",
 billDetails:"청구서 정보",
 payment:"같은 입금 문자의 장부 기록",
 exclusion:"입금 문자 제외 여부",
 salesPayer:"중량판매 입금자 분류",
 salesPayment:"중량판매 입금 기록",
 category:"같은 문자의 입금 장부 분류",
 meter:"검침 수정",
 excelWrite:"원본 엑셀 반영 요청"
};
const money=value=>Number(value).toLocaleString("ko-KR")+"원";
const invoice=key=>String(key||"").split("|").filter(Boolean).join(" · ");
const status=entry=>entry.voided?"삭제됨":"등록됨";
function label(item){
 const sample=item.local||item.cloud||{};
 const ref=["payment","category","salesPayment","exclusion"].includes(item.kind)
   ?[sample.payer||sample.name,sample.date].filter(Boolean).join(" · ")
   :item.kind==="excelWrite"?[sample.sheet,sample.row&&sample.row+"행"].filter(Boolean).join(" · ")
   :invoice(item.key);
 return titles[item.kind]+(ref?" · "+ref:"");
}
function describe(kind,value){
 switch(kind){
  case "payer":return value;
  case "billAmount":return money(value);
  case "billDetails":return [value.name,value.month,value.due?"납부기한 "+value.due:"납부기한 미입력"].filter(Boolean).join(" · ");
  case "payment":
  case "category":
  case "salesPayment":
   return [value.key?invoice(value.key):value.label,value.date,money(value.amount),status(value)].filter(Boolean).join(" · ");
  case "salesPayer":return [value.label,value.type].filter(Boolean).join(" · ");
  case "exclusion":return value.excluded?"제외":"등록 대상";
  case "meter":{
   const v=value.values;
   return ["당월 검침 "+v.C,"전월 검침 "+v.D,"단가 "+v.F,"청구 "+v.I,
    "검침일 "+(v.A||"미입력"),"입금액 "+(v._receiptAmount||"미입력"),
    "입금일 "+(v._receiptDate||"미입력")].join("\n");
  }
  case "excelWrite":
   return [value.file,value.sheet,value.row+"행","입금합계 "+money(value.total),value.date,
    "이전 입금 "+money(value.previousAmount||0),"이전 입금일 "+(value.previousDate||"미입력")].join("\n");
  default:return "기록 확인 필요";
 }
}
function attach({resolve}){
 const dialog=document.getElementById("sync-review-dialog"),form=dialog.querySelector("form");
 const message=document.getElementById("sync-review-message"),list=document.getElementById("sync-review-items");
 const submit=document.getElementById("sync-review-save"),cancel=document.getElementById("sync-review-close");
 const openers=[...document.querySelectorAll("[data-sync-review-open]")];
 let fields=new Map(),busy=false;
 function element(tag,text){const el=document.createElement(tag);if(text!==undefined)el.textContent=text;return el;}
 function card(item){
  const group=element("fieldset"),heading=element("legend",label(item));
  const values=element("dl"),choices=element("select"),choiceLabel=element("label"),manualLabel=element("label");
  const input=element("input");
  const payer=item.kind==="payer",amount=item.kind==="billAmount";
  const names=item.kind==="category"?["체적검침 장부","중량판매 장부"]:["이 기기","클라우드"];
  values.className="sync-review-values";
  for(const [name,value] of [[names[0],item.local],[names[1],item.cloud]]){
   const panel=element("div");
   panel.append(element("dt",name),element("dd",describe(item.kind,value)));
   values.append(panel);
  }
  choices.required=true;
  for(const [source,name] of [["","값을 선택하세요"],["local",names[0]+" 값 사용"],["cloud",names[1]+" 값 사용"],
   ...((payer||amount)?[["custom",payer?"거래처 이름 직접 입력":"청구금액 직접 입력"]]:[])]){
   const option=element("option",name);
   option.value=source;
   choices.append(option);
  }
  choiceLabel.append("적용할 값",choices);
  group.append(heading,values,choiceLabel);
  if(payer||amount){
   input.maxLength=payer?100:22;
   if(amount)input.inputMode="numeric";
   manualLabel.hidden=true;
   manualLabel.append(payer?"거래처 이름":"청구금액 (원)",input);
   group.append(manualLabel);
   choices.addEventListener("change",()=>{
    manualLabel.hidden=choices.value!=="custom";
    input.required=!manualLabel.hidden;
    if(input.required)input.focus();
   });
  }
  return {item,group,choices,input};
 }
 function setStatus(phase,details){
  if(phase==="conflict"){
   const next=new Map();
   for(const item of details.conflicts){
    const existing=fields.get(item.id);
    next.set(item.id,existing?.item.revision===item.revision?existing:card(item));
   }
   const changed=next.size!==fields.size||[...next].some(([key,value])=>fields.get(key)!==value);
   fields=next;
   if(changed)list.replaceChildren(...[...fields.values()].map(field=>field.group));
   message.textContent=details.message||(busy&&changed?"충돌 내용이 바뀌었습니다. 새 값을 확인해 주세요.":"");
   for(const opener of openers)opener.hidden=false;
  }else if(phase==="ok"||phase==="off"){
   fields.clear();
   list.replaceChildren();
   for(const opener of openers)opener.hidden=true;
   if(dialog.open)dialog.close();
  }else if(phase==="error"&&dialog.open){
   message.textContent=details.message||"동기화에 실패했습니다.";
  }
 }
 for(const opener of openers)opener.addEventListener("click",()=>{
  if(!fields.size||dialog.open)return;
  dialog.showModal();
 });
 cancel.addEventListener("click",()=>dialog.close());
 dialog.addEventListener("cancel",event=>{if(busy)event.preventDefault();});
 form.addEventListener("submit",async event=>{
  event.preventDefault();
  if(busy||!fields.size)return;
  const answers=[...fields.values()].map(({item,choices,input})=>({
   id:item.id,revision:item.revision,source:choices.value,value:input.value
  }));
  busy=true;
  submit.disabled=cancel.disabled=true;
  for(const field of fields.values())field.group.disabled=true;
  message.textContent="최신 장부를 확인하고 저장 중입니다.";
  try{
   if(!await resolve(answers)&&message.textContent==="최신 장부를 확인하고 저장 중입니다.")
    message.textContent="동기화가 완료되지 않았습니다. 연결을 확인하고 다시 시도하세요.";
  }catch(e){message.textContent=String(e.message||e);}
  finally{
   busy=false;
   submit.disabled=cancel.disabled=false;
   for(const field of fields.values())field.group.disabled=false;
  }
 });
 return {setStatus,label};
}
root.AjinSyncReview={attach};
})(window);
