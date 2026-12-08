/* AjinGas V5.2: on-demand month rollover preview. Never posts or edits payments. */
(function(root){
"use strict";
const el=id=>document.getElementById(id);
const money=n=>Number(n).toLocaleString("ko-KR")+"원";
let saving=false;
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
  renderWriteStatus();
  try{
    const pending=pendingExcelReceipts();
    const plan=root.AjinMonthlyCarryover.withExcelDeposits(context(),pending);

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
    button.disabled=saving;
    button.title="현재 화면의 계산 결과를 이월 초안으로 저장합니다.";
  }catch(e){

    box.textContent="이월 준비: "+String(e.message||e);
  }
}
function renderWriteStatus(){
  const c=root.AjinCarryoverContext?.(), status=el("carry-write-status"), job=c?.carryRequest;
  if(root.AjinOneDriveCarry?.isLinked()||!status||!job||c.file!==job.file)return;
  if(c.workbookSheets.includes(job.targetSheet)){
    status.textContent=job.targetSheet+" 시트가 원본에서 확인됐습니다.";
  }else if(c.hash!==job.hash){
    status.textContent="원본 버전이 변경됐습니다. 이월 내용을 확인한 뒤 다시 요청하세요.";
  }
}
async function saveDirectly(status){
 const selected=root.AjinCarryoverContext?.();
 const sourceMonth=String(selected?.sheetName||"").match(/^(\d{4})년\s*(\d{1,2})월$/);
 if(!sourceMonth)throw Error("이월할 전월 검침 시트를 먼저 선택하세요.");
 const month=sourceMonth[1]+"-"+sourceMonth[2].padStart(2,"0");
 const retryDelays=[2000,5000];
 for(let attempt=0;;attempt++){
  try{
   status.textContent="OneDrive 운영 원본에서 검침과 입금을 다시 읽는 중…";
   const original=await root.AjinOneDriveCarry.open();
   const read=await root.AjinCarryoverFromOneDrive(original.bytes,month);
   const {plan,bills}=read;
   if(plan.excelReviewError)throw Error("엑셀 입금 확인 실패: "+plan.excelReviewError);
   if(Object.keys(bills).some(k=>k.startsWith(plan.targetMonth+"|")))
    throw Error("다음 달 청구서가 이미 등록되어 있습니다. 이월 전에 기존 청구서를 확인하세요.");
   const bytes=await root.AjinOriginalCarryXlsx.patch(read.reader,read.source.name,plan,read.unit);
   status.textContent="OneDrive 운영 원본에 다음 달 시트 저장 중…";
   if(!root.AjinCarryLedgerUnchanged(read))
    throw Object.assign(Error("입금 장부가 변경되었습니다."),{retryable:true});
   await root.AjinOneDriveCarry.save(original,bytes);
   status.textContent=plan.targetMonth+" 시트 OneDrive 원본 저장 완료 · "+plan.items.length+
    "건 / 이월 미수 "+money(plan.receivables);
   return;
  }catch(e){
   if(!e.retryable)throw e;
   if(attempt===retryDelays.length)
    throw Error(e.locked?e.message:e.message+" 다른 편집을 마친 후 다시 눌러 주세요.");
   status.textContent=e.message+" 최신 원본으로 자동 재시도 중 ("+(attempt+1)+"/"+retryDelays.length+")…";
   await new Promise(resolve=>setTimeout(resolve,retryDelays[attempt]));
  }
 }
}
async function saveToOriginal(){
  if(saving)return;
  const status=el("carry-write-status"),button=el("carry-export");
  try{
    saving=true;button.disabled=true;
    if(root.AjinOneDriveCarry?.isLinked()){
      await saveDirectly(status);
      return;
    }
    const c=root.AjinCarryoverContext?.();
    const plan=root.AjinMonthlyCarryover.withExcelDeposits(context(),pendingExcelReceipts());
    const [year,month]=plan.targetMonth.split("-").map(Number);
    const targetSheet=year+"년 "+month+"월";
    if(!c?.file||!c.hash)throw Error("동기화된 원본 XLSX를 먼저 연결하세요.");
    if(c.workbookSheets.includes(targetSheet))throw Error(targetSheet+" 시트가 이미 있습니다.");
    if(Object.keys(c.bills).some(k=>k.startsWith(plan.targetMonth+"|")))
      throw Error("다음 달 청구서가 이미 등록되어 있습니다. 이월 전에 기존 청구서를 확인하세요.");
    if(plan.excelReviewError)throw Error("엑셀 입금 확인 실패: "+plan.excelReviewError);
    if(!root.AjinQueueOriginalCarryover)throw Error("웹앱을 새로고침하세요.");
    const items=plan.items.map(item=>({
      row:Number(item.sourceKey.split("|").at(-1)), previous:item.previousReading, rate:item.unitPrice,
      arrears:item.arrears, ledgerKey:item.ledgerKey||"", received:item.received-(item.excelPending||0),
      billTotal:item.source==="장부"?item.sourceTotal:null
    }));
    const request={id:new Date().toISOString()+"|"+crypto.randomUUID(),file:c.file,hash:c.hash,
      sourceSheet:c.sheetName,sourceMonth:plan.sourceMonth,targetSheet,unit:c.unit,items};
    if(!confirm(targetSheet+" 시트를 원본의 다음 위치에 추가할까요?\n"+
      items.length+"건 / 이월 미수 "+money(plan.receivables)+
      (plan.excelReviewWarnings.length?"\n보류 입금 "+plan.excelReviewWarnings.length+"건은 추가 차감하지 않습니다.":"")))return;
    status.textContent="원본 이월 요청 전송 중…";
    const synced=await root.AjinQueueOriginalCarryover(request);
    status.textContent=synced?"갤럭시 앱에 이월 요청 전송 완료 · 원본 저장 대기":"이 기기에 요청을 저장했습니다. 동기화 상태를 확인하세요.";
    renderWriteStatus();
  }catch(e){status.textContent="원본 이월 보류: "+String(e.message||e)}
  finally{saving=false;button.disabled=false;}
}
el("carry-export")?.addEventListener("click",saveToOriginal);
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
