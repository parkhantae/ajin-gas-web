/* V5.3: review original meter workbook collections before posting to ledger. */
(function(root){
"use strict";
const el=id=>document.getElementById(id);
const fmt=n=>Number(n).toLocaleString("ko-KR")+"원";
function preview(){
 const bridge=root.AjinExcelReceiptBridge;
 if(!bridge)throw Error("검침 엑셀 연동 대기 중");
 return root.AjinExcelReceipts.analyze(bridge.read());
}
function render(){
 const box=el("excel-receipts-status"),list=el("excel-receipts-preview"),btn=el("excel-receipts-apply");
 if(!box||!list||!btn)return;
 list.replaceChildren();btn.disabled=true;
 try{
  const p=preview();
  box.textContent="엑셀 입금 "+p.rowsWithExcelPayments+"건 · 장부 반영 필요 "+p.candidates.length+"건 ("+
    fmt(p.proposedTotal)+") · 이미 반영 "+p.matching.length+"건 · 보류 "+p.warnings.length+"건"+
    (p.candidates.length?"\n정상 엑셀 입금은 이월 예상 잔액에 즉시 포함됩니다. 아래 버튼으로 장부에 확정하세요.":"");
  const t=document.createElement("table");t.className="receivables-table";
  const head=document.createElement("tr");
  for(const v of ["거래처","엑셀 입금","장부 입금","추가 반영","입금날짜"]){
    const th=document.createElement("th");th.textContent=v;head.append(th);
  }
  const thead=document.createElement("thead");thead.append(head);t.append(thead);
  const body=document.createElement("tbody");
  for(const c of p.candidates.slice(0,40)){
    const tr=document.createElement("tr");
    for(const v of [c.name,fmt(c.excelAmount),fmt(c.alreadyReceived),fmt(c.amount),c.date]){
      const td=document.createElement("td");td.textContent=v;tr.append(td);
    }
    body.append(tr);
  }
  t.append(body);if(p.candidates.length)list.append(t);
  if(p.warnings.length){
   const w=document.createElement("p");w.className="sms-warn";
   w.textContent="반영 보류 "+p.warnings.length+"건: "+p.warnings.slice(0,5).join(" / ");
   list.append(w);
  }
  btn.disabled=!p.candidates.length;
  btn.textContent=p.candidates.length?"엑셀 입금 "+p.candidates.length+"건 · "+fmt(p.proposedTotal)+" 확인 후 반영":"추가 반영할 엑셀 입금 없음";
 }catch(e){box.textContent="엑셀 입금 대조: "+String(e.message||e)}
}
function accept(){
 try{
  const p=preview();
  if(!p.candidates.length)return alert("새로 반영할 입금 내역이 없습니다.");
  const sample=p.candidates.slice(0,5).map(c=>c.name+" / "+c.date+" / "+fmt(c.amount)).join("\n");
  if(!confirm("엑셀 입금 "+p.candidates.length+"건 합계 "+fmt(p.proposedTotal)+
    "을 장부에 추가할까요?\n기존 입금은 중복 추가하지 않고, 날짜 없는 입금은 보류합니다.\n"+
    sample+(p.candidates.length>5?"\n외 "+(p.candidates.length-5)+"건":"")+
    "\n11월 원본 엑셀은 수정하지 않습니다."))return;
  root.AjinExcelReceiptBridge.apply(p);
  render();root.AjinRenderCarryover?.();
 }catch(e){alert("입금액 적용 중단: "+String(e.message||e))}
}
el("excel-receipts-apply")?.addEventListener("click",accept);
for(const id of ["unit","month","sheet"])el(id)?.addEventListener("change",()=>Promise.resolve().then(render));
root.addEventListener("ajin-ledger-updated",render);
root.addEventListener("ajin-excel-local-updated",render);
root.AjinRenderExcelReceipts=render;
render();Promise.resolve(root.AjinExcelReady).then(render).catch(()=>{});
})(window);
