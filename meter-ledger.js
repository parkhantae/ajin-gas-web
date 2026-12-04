/* AjinGas V5.3: safely match a manual invoice to one meter row.
 * Read-only. A lone, exact month+customer invoice can be connected to
 * a lone reading for that customer; ambiguous cases are never guessed. */
(function(root){
"use strict";
const validBill=b=>b&&typeof b==="object"&&Number.isSafeInteger(Number(b.total))&&Number(b.total)>=0;
function resolve({rows,month,row,bills,payments}){
  const raw=String(row?.B??"");
  const name=raw.trim(),rowId=String(row?.row??"").trim();
  if(!/^\d{4}-(0[1-9]|1[0-2])$/.test(month)||!name||!/^\d+$/.test(rowId))
    throw Error("검침 거래처, 행 번호와 청구월을 확인하세요.");
  const sourceKey=month+"|"+raw+"|"+rowId;
  const exact=bills?.[sourceKey];
  const activeRows=(rows?.identityRows||rows||[]).filter(r=>String(r?.B??"").trim()===name);
  const candidateBills=Object.entries(bills||{}).filter(([k,b])=>
    b&&String(b.month||"")===month&&String(b.name||"").trim()===name&&validBill(b)
  );
  const knownRowKeys=new Set(activeRows.map(r=>month+"|"+String(r.B??"")+"|"+String(r.row??"").trim()));
  const unmatchedBills=candidateBills.filter(([k])=>!knownRowKeys.has(k));
  let ledgerKey=sourceKey,autoLinked=false,warning="";
  if(!exact&&unmatchedBills.length){
    if(activeRows.length===1&&unmatchedBills.length===1){
      ledgerKey=unmatchedBills[0][0];
      autoLinked=ledgerKey!==sourceKey;
      if(autoLinked)warning="등록된 수동 청구서와 검침 행을 거래처·청구월로 연결했습니다. 원본 장부 키는 그대로 유지합니다.";
    }else warning=activeRows.length!==1
      ?"같은 거래처의 검침 행이 여러 개여서 수동 입금 연결을 보류합니다."
      :"같은 거래처·청구월의 청구서가 여러 개여서 수동 입금 연결을 보류합니다.";
  }else if(exact&&candidateBills.length>1){
    const extras=unmatchedBills;
    if(extras.length)warning="이 거래처·청구월에 별도 수동 청구서가 있습니다. 중복 차감 방지를 위해 다른 청구서의 입금은 자동 합산하지 않습니다.";
  }
  const bill=bills?.[ledgerKey];
  const details=(payments||[]).filter(p=>p&&p.key===ledgerKey);
  const received=details.filter(p=>!p.voided).reduce((sum,p)=>sum+Number(p.amount||0),0);
  if(!Number.isSafeInteger(received)||received<0)throw Error("입금액 합계를 확인하세요.");
  return {sourceKey,ledgerKey,autoLinked,warning,bill,received,
    paymentDetails:details.map(p=>({date:String(p.date||""),payer:String(
      p.payer||root.AjinPaymentMeta?.payerFor(p)||"미기록"),amount:Number(p.amount||0),voided:!!p.voided})),
    otherInvoiceKeys:candidateBills.map(([k])=>k).filter(k=>k!==ledgerKey)};
}
root.AjinMeterLedger={resolve};
})(window);
