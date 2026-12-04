/* AjinGas V5.2: 1-month meter and unpaid balance rollover.
 * Read-only planner: never changes a previous bill, payment, or original Excel. */
(function(root){
 "use strict";
 const money=x=>Number.isSafeInteger(x)&&x>=0;
 function nextMonth(month){
  if(!/^\d{4}-(0[1-9]|1[0-2])$/.test(month))throw Error("검침 시트의 연월을 확인하세요.");
  const [y,m]=month.split("-").map(Number);
  const next=m===12?[y+1,1]:[y,m+1];
  return next[0]+"-"+String(next[1]).padStart(2,"0");
 }
 function build({rows,sourceMonth,unit,bills,payments}){
  const targetMonth=nextMonth(sourceMonth);
  if(!Array.isArray(rows)||!rows.length)throw Error("전월 검침 엑셀을 먼저 불러오세요.");
  if(unit!==1&&unit!==1000)throw Error("원본 엑셀의 금액 단위(원/천원)를 확인하세요.");
  if(!bills||typeof bills!=="object"||!Array.isArray(payments))throw Error("입금 장부를 읽을 수 없습니다.");
  const items=[],warnings=[],seen=new Set();
  for(const row of rows){
   const rawName=String(row?.B||"");
   const name=rawName.trim(),rowId=String(row?.row||"").trim();
   if(!name||!/^\d+$/.test(rowId))continue;
   const key=sourceMonth+"|"+rawName+"|"+rowId;
   if(seen.has(key)){warnings.push(name+" (행 "+rowId+"): 중복 검침 행 제외");continue}
   seen.add(key);
   const reading=Number(row.C);
   if(row.C===""||row.C==null||!Number.isFinite(reading)||reading<0){
    warnings.push(name+" (행 "+rowId+"): 전월 검침값 오류 · 이월 제외");continue;
   }
   const rate=Number(row.F)*unit;
   if(row.F===""||row.F==null||!Number.isFinite(rate)||rate<0||!money(Math.round(rate))){
    warnings.push(name+" (행 "+rowId+"): 단가가 없어 이월 대상에서 제외");continue;
   }
   const match=root.AjinMeterLedger?.resolve({rows,month:sourceMonth,row,bills,payments});
   if(!match)throw Error("체적검침 수동 입금 연동 모듈을 읽지 못했습니다. 새로고침하세요.");
   if(match.warning)warnings.push(name+" (행 "+rowId+"): "+match.warning);
   const booked=match.bill;
   // Existing invoice keys are month|customer|source row; do not silently
   // match a different row or aggregate multiple same-name customers.
   let sourceTotal,source;
   if(booked&&money(Number(booked.total))){
    sourceTotal=Number(booked.total);source="장부";
   }else if(row.I!==""&&row.I!=null&&money(Number(row.I)*unit)){
    sourceTotal=Number(row.I)*unit;source="엑셀";
    warnings.push(name+" (행 "+rowId+"): 11월 청구서 미등록 · 원본 검침 엑셀 청구금액 사용");
   }else{
    warnings.push(name+" (행 "+rowId+"): 11월 청구금액을 확인할 수 없어 이월 제외");continue;
   }
   const received=match.received;
   const paymentDetails=match.paymentDetails;
   if(!money(received))throw Error(name+" 입금 기록의 금액을 확인하세요.");
   const remainder=sourceTotal-received;
   const targetKey=targetMonth+"|"+name+"|"+(items.length+2);
   if(bills[targetKey])warnings.push(name+" (행 "+rowId+"): 다음 달 장부가 이미 등록됨 · 자동 덮어쓰기 없음");
   if(remainder<0)warnings.push(name+" (행 "+rowId+"): "+(-remainder).toLocaleString("ko-KR")+"원 초과입금 · 다음 달 자동 상계하지 않음");
   if(source==="장부"&&row.I!==""&&row.I!=null){
    const excelTotal=Number(row.I)*unit;
    if(money(excelTotal)&&excelTotal!==sourceTotal)
     warnings.push(name+" (행 "+rowId+"): 엑셀과 입금 장부의 11월 청구액이 다름 · 장부 기준으로 계산");
   }
   items.push({sourceKey:key,ledgerKey:match.ledgerKey,autoLinked:match.autoLinked,targetKey,name,sourceMonth,targetMonth,previousReading:reading,
    unitPrice:rate,sourceTotal,received,paymentDetails,arrears:Math.max(0,remainder),
    credit:Math.max(0,-remainder),source,existing:!!bills[targetKey]});
  }
  if(!items.length)throw Error("이월 가능한 검침 행이 없습니다. 전월 검침/단가/청구액을 확인하세요.");
  return {sourceMonth,targetMonth,items,warnings,receivables:items.reduce((sum,x)=>sum+x.arrears,0),
   received:items.reduce((sum,x)=>sum+x.received,0)};
 }
 // Read-only draft: use the exact same validated Excel deltas in preview and export.
 function withExcelDeposits(plan,pending){
  const candidates=new Map((pending?.candidates||[]).map(c=>[c.sourceKey,c]));
  const items=plan.items.map(item=>{
   const c=candidates.get(item.sourceKey);
   if(!c||c.ledgerKey!==item.ledgerKey||!money(c.amount)||c.amount===0||
      c.alreadyReceived!==item.received||c.billTotal!==item.sourceTotal||c.amount>item.arrears)return {...item};
   const received=item.received+c.amount;
   return {...item,received,arrears:item.sourceTotal-received,excelPending:c.amount,
    paymentDetails:[...item.paymentDetails,{date:c.date,amount:c.amount,payer:"미기록",excelPending:true}]};
  });
  const included=items.filter(i=>i.excelPending).length;
  return {...plan,items,received:items.reduce((s,i)=>s+i.received,0),receivables:items.reduce((s,i)=>s+i.arrears,0),
   excelPendingCount:included,excelPendingTotal:items.reduce((s,i)=>s+(i.excelPending||0),0),
   excelReviewError:pending?.error||"",excelReviewWarnings:[...(pending?.warnings||[]),...(included<candidates.size?["일부 엑셀 입금은 청구금액 또는 검침 행 불일치로 초안에서 제외했습니다."]:[])]};
 }
 root.AjinMonthlyCarryover={nextMonth,build,withExcelDeposits};
})(window);
