/* AjinGas V5.2: on-demand month rollover preview. Never posts or edits payments. */
(function(root){
"use strict";
const el=id=>document.getElementById(id);
const money=n=>Number(n).toLocaleString("ko-KR")+"원";
let lastSignature="";
function pendingExcelReceipts(){
 const bridge=root.AjinExcelReceiptBridge;
 if(!bridge||!root.AjinExcelReceipts)return null;
 try{return root.AjinExcelReceipts.analyze(bridge.read())}catch(e){return {error:String(e.message||e),candidates:[],warnings:[],proposedTotal:0}}
}
function context(){
  const c=root.AjinCarryoverContext?.();
  if(!c)throw Error("이월 화면에서 검침·입금 장부를 읽을 수 없습니다.");
  const sheet=String(c.sheetName||"").match(/(\d{4})년\s*(\d{1,2})월/);
  const month=sheet?sheet[1]+"-"+sheet[2].padStart(2,"0"):c.month;
  return root.AjinMonthlyCarryover.build({
    rows:c.rows,sourceMonth:month,unit:c.unit,bills:c.bills,payments:c.payments
  });
}
function render(){
  const box=el("carry-status"),list=el("carry-list"),button=el("carry-export"),reviewButton=el("carry-review-payments");
  if(!box||!list||!button)return;
  if(reviewButton)reviewButton.hidden=true;
  list.replaceChildren();
  button.disabled=true;
  try{
    const pending=pendingExcelReceipts();
    const plan=root.AjinMonthlyCarryover.withExcelDeposits(context(),pending);
    lastSignature=JSON.stringify([plan.sourceMonth,plan.received,plan.items.length]);
    box.textContent=plan.sourceMonth+" 검침 "+plan.items.length+"건 → "+plan.targetMonth+" 초안\n"+
      "전월 청구분 입금 합계 "+money(plan.received)+" / 이월할 미수금 "+money(plan.receivables)+
      "\n입금 등록·취소·장부 동기화 후 이 계산은 자동 갱신됩니다."+
      (plan.excelPendingCount?"\n※ 엑셀 수기 입금 "+plan.excelPendingCount+"건, "+money(plan.excelPendingTotal)+"을 포함했습니다. 장부 확정 전에도 이월 초안을 저장할 수 있습니다.":"")+
      (pending?.error?"\n※ 엑셀 입금 확인 실패: "+pending.error:"")+
      (plan.excelReviewWarnings.length?"\n※ 입금 보류 "+plan.excelReviewWarnings.length+"건은 초안에서 추가 차감하지 않습니다.":"");
    const table=document.createElement("table");table.className="receivables-table";
    const thead=document.createElement("thead"),header=document.createElement("tr");
    for(const name of ["거래처","전월 검침",plan.sourceMonth.slice(5)+"월 입금액","이월 잔액","실제 입금 날짜·시간"]){
      const cell=document.createElement("th");cell.textContent=name;header.append(cell);
    }
    thead.append(header);table.append(thead);
    const body=document.createElement("tbody");
    for(const item of plan.items.slice(0,30)){
      const tr=document.createElement("tr");
      const dates=(item.paymentDetails||[]).filter(p=>!p.voided)
         .map(p=>p.date+" "+money(p.amount)+(p.excelPending?" (엑셀·미확정)":"")).join(" / ");
      const receivedText=money(item.received)+(item.excelPending?" (엑셀 포함·미확정)":"");
      const carryText=money(item.arrears);
      for(const value of [item.name,String(item.previousReading),receivedText,
        carryText,dates||"입금 없음"]){
        const cell=document.createElement("td");cell.textContent=value;tr.append(cell);
      }
      body.append(tr);
    }
    table.append(body);list.append(table);
    if(plan.items.length>30){
      const p=document.createElement("p");
      p.textContent="30건만 미리 표시 · 저장하는 엑셀에는 전체 "+plan.items.length+"건 포함";
      list.append(p);
    }
    if(plan.warnings.length){
      const p=document.createElement("p");p.className="sms-warn";
      p.textContent="검토 필요 "+plan.warnings.length+"건 · "+plan.warnings.slice(0,4).join(" / ");
      list.append(p);
    }
    if(reviewButton&&pending?.candidates?.length)reviewButton.hidden=false;
    button.disabled=false;
    button.title="현재 화면의 계산 결과를 이월 초안으로 저장합니다.";
  }catch(e){
    lastSignature="";
    box.textContent="이월 준비: "+String(e.message||e);
  }
}
async function exportNow(){
  try{
    const plan=root.AjinMonthlyCarryover.withExcelDeposits(context(),pendingExcelReceipts());
    const reviewNotice=(plan.excelReviewError?"\n엑셀 입금 확인 오류: "+plan.excelReviewError+"\n확인되지 않은 입금은 제외하고 장부 기준으로만 생성합니다.":"")+
      (plan.excelReviewWarnings.length?"\n보류 "+plan.excelReviewWarnings.length+"건은 추가 차감하지 않습니다.":"")+
      (plan.excelPendingCount?"\n엑셀 미확정 입금 "+plan.excelPendingCount+"건 "+money(plan.excelPendingTotal)+" 포함 (장부는 변경하지 않음).":"");
    const duplicates=plan.items.filter(i=>i.existing).length;
    if(duplicates&&!confirm("다음 달 청구서가 이미 등록된 거래처 "+duplicates+"건이 있습니다.\n기존 장부를 변경하지 않고 초안만 저장할까요?"))return;
    if(!confirm(plan.sourceMonth+" 검침에서 "+plan.targetMonth+" 초안을 생성할까요?\n"+
      plan.sourceMonth+" 청구분 입금 "+money(plan.received)+" / 이월 미수 "+money(plan.receivables)+
      "\n입금 날짜는 은행 문자 또는 원본 엑셀 기록 그대로 사용하며, 12월 새 검침값은 직접 입력해야 합니다.\n"+
      "기존 검침 파일·입금 장부는 수정하지 않습니다."+reviewNotice))return;
    const bytes=root.AjinXlsxLedger.exportCarryover(plan);
    const blob=new Blob([bytes],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
    const url=URL.createObjectURL(blob),a=document.createElement("a");
    a.href=url;a.download="아진가스_검침이월_"+plan.sourceMonth+"_to_"+plan.targetMonth+".xlsx";
    document.body.append(a);a.click();a.remove();
    setTimeout(()=>URL.revokeObjectURL(url),30000);
    el("carry-status").textContent+="\n초안 생성 완료 · 이후 전월 입금이 더 반영되면 다시 저장하세요.";
  }catch(e){alert("이월 엑셀 생성 실패: "+String(e.message||e))}
}
el("carry-export")?.addEventListener("click",exportNow);
el("carry-review-payments")?.addEventListener("click",()=>{
 el("excel-receipts-panel")?.scrollIntoView({behavior:"smooth",block:"start"});
 el("excel-receipts-apply")?.focus({preventScroll:true});
});
for(const id of ["unit","month","sheet"]){
  el(id)?.addEventListener("change",()=>{if(id==="sheet")Promise.resolve().then(render);else render()});
}
root.addEventListener("ajin-ledger-updated",render);
root.addEventListener("ajin-excel-local-updated",render);
root.AjinRenderCarryover=render;
render();
Promise.resolve(root.AjinExcelReady).then(render).catch(()=>{});
})(window);
