/* AjinGas V5.3: reconcile meter-sheet payment amount/date columns against ledger.
 * Read first, review before posting, never create a payment from an undated cell.
 * Dates come from the Excel file, not the current clock. */
(function(root){
"use strict";
const int=n=>Number.isSafeInteger(n)&&n>=0;
function parseExcelDate(raw,billMonth){
  if(raw==null||raw==="")return "";
  if(typeof raw==="number"||(typeof raw==="string"&&/^\d{5}(?:\.\d+)?$/.test(raw.trim()))){
    const serial=Number(raw);
    if(!Number.isFinite(serial)||serial<36526||serial>73050)return "";
    const day=new Date(Math.round((serial-25569)*86400000));
    if(!Number.isFinite(day.getTime()))return "";
    return day.toISOString().slice(0,serial%1===0?10:16).replace("T"," ");
  }
  let text=String(raw).trim();
  if(/^\d{4}-\d{2}$/.test(billMonth||"")){
    const short=text.match(/^(\d{1,2})\s*[-./월]\s*(\d{1,2})(?:일)?(?:\s+(\d{1,2}):(\d{2}))?\.?$/);
    if(short){const [y,m]=billMonth.split("-").map(Number);const pm=Number(short[1]);const year=m===12&&pm===1?y+1:m===1&&pm===12?y-1:y;text=year+"-"+pm+"-"+short[2]+(short[3]?" "+short[3]+":"+short[4]:"");}
  }
  let match=text.match(/^(\d{4})[-./년 ]\s*(\d{1,2})[-./월 ]\s*(\d{1,2})(?:[일\sT]+(\d{1,2}):(\d{2}))?/);
  if(!match)return "";
  const [year,month,day,hour,minute]=[+match[1],+match[2],+match[3],Number(match[4]||0),Number(match[5]||0)];
  const d=new Date(Date.UTC(year,month-1,day,hour,minute));
  if(d.getUTCFullYear()!==year||d.getUTCMonth()!==month-1||d.getUTCDate()!==day||hour>23||minute>59)return "";
  const base=String(year).padStart(4,"0")+"-"+String(month).padStart(2,"0")+"-"+String(day).padStart(2,"0");
  return match[4]?base+" "+String(hour).padStart(2,"0")+":"+String(minute).padStart(2,"0"):base;
}
function analyze({rows,month,unit,bills,payments,amountColumn,dateColumn}){
 if(!Array.isArray(rows)||!Array.isArray(payments)||!bills||typeof bills!=="object")throw Error("검침 또는 입금 장부가 비어 있습니다.");
 if(!/^\d{4}-(0[1-9]|1[0-2])$/.test(month)||![1,1000].includes(unit))throw Error("청구월과 엑셀 금액 단위를 확인하세요.");
 if(!/^[A-Z]{1,2}$/.test(amountColumn||"")||!/^[A-Z]{1,2}$/.test(dateColumn||""))
   throw Error("이 시트의 입금액(J열)·입금날짜(K열) 원본 헤더를 확인할 수 없습니다.");
 const candidates=[],warnings=[],matching=[];
 let rowsWithExcelPayments=0,claimTotal=0;
 for(const row of rows){
   const raw=row?.[amountColumn];
   if(raw==null||String(raw).trim()==="")continue;
   const num=Number(String(raw).replace(/,/g,""));
   if(!Number.isFinite(num)||num<0||!Number.isSafeInteger(Math.round(num*unit))){
      warnings.push("행 "+String(row?.row||"?")+": 입금액이 숫자가 아닙니다.");continue;
   }
   const total=Math.round(num*unit);
   if(!total)continue;
   ++rowsWithExcelPayments;claimTotal+=total;
   const name=String(row.B||"").trim(),sourceKey=month+"|"+String(row.B||"")+"|"+String(row.row||"");
   const display=name+" (행 "+String(row.row||"?")+")";
   const match=root.AjinMeterLedger?.resolve({rows,month,row,bills,payments});
   if(!match){warnings.push(display+": 수동 입금 연결 모듈 오류");continue;}
   const date=parseExcelDate(row[dateColumn],month);
   if(!date){warnings.push(display+": "+total.toLocaleString("ko-KR")+"원 입금 기록은 있으나 입금날짜가 없어 반영 보류");continue;}
   const [billY,billM]=month.split("-").map(Number);
   const [paidY,paidM]=date.slice(0,7).split("-").map(Number);
   const monthsEarlier=(billY-paidY)*12+(billM-paidM);
   if(monthsEarlier>0){
     warnings.push(display+": 엑셀 입금날짜 "+date+"가 "+month+" 청구분보다 오래되어 이전 청구분 입금인지 확인 필요");
     continue;
   }
   const paidDay=new Date(date.slice(0,10)+"T00:00:00Z").getTime();
   if(paidDay>Date.now()+86400000||monthsEarlier< -12){
     warnings.push(display+": 입금날짜 "+date+"가 비정상적인 미래 날짜로 보여 반영 보류");
     continue;
   }
   if(match.warning&&/여러 개|보류|중복 차감/.test(match.warning)){
     warnings.push(display+": "+match.warning);continue;
   }
   const prev=match.received;
   const delta=total-prev;
   if(delta===0){
     matching.push({name,sourceKey,ledgerKey:match.ledgerKey,amount:total,date});continue;
   }
   if(delta<0){
     warnings.push(display+": 엑셀 입금 "+total.toLocaleString("ko-KR")+"원보다 장부 입금 "+prev.toLocaleString("ko-KR")+"원이 많아 수동 확인 필요");
     continue;
   }
   let billTotal=match.bill?.total;
   if(billTotal==null){
     const amount=Number(row.I)*unit;
     if(row.I==null||String(row.I).trim()===""||!int(amount)){
       warnings.push(display+": 원본 총 청구금액을 확인할 수 없습니다.");continue;
     }
     billTotal=amount;
   }
   if(!int(Number(billTotal))||total>Number(billTotal)){
     warnings.push(display+": 엑셀 입금액이 청구액을 초과하여 보류합니다.");continue;
   }
   if(payments.some(p=>p.voided&&p.excelSourceKey===sourceKey)){warnings.push(display+": 취소한 엑셀 입금 기록이 있어 재반영 보류");continue;}
   const ref=sourceKey+"|"+date+"|"+total;
   const id="excel-meter:"+ref;
   if(payments.some(p=>p.id===id)){
     warnings.push(display+": 이전에 반영된 엑셀 입금 내역과 장부 금액이 다릅니다. 직접 확인하세요.");
     continue;
   }
   candidates.push({sourceKey,ledgerKey:match.ledgerKey,name,month,amount:delta,
    excelAmount:total,alreadyReceived:prev,date,originalRow:Number(row.row),
    billTotal:Number(billTotal),createBill:!match.bill,id,autoLinked:match.autoLinked});
 }
 return {candidates,warnings,matching,rowsWithExcelPayments,claimTotal,proposedTotal:candidates.reduce((s,c)=>s+c.amount,0)};
}
function apply(book,plan,at){
 if(!book||!Array.isArray(book.payments)||!book.bills||!Array.isArray(plan?.candidates))
    throw Error("입금 반영 자료를 확인하세요.");
 const bills={...book.bills},payments=book.payments.slice();
 const ids=new Set(payments.map(p=>p.id).filter(Boolean));
 for(const item of plan.candidates){
   if(ids.has(item.id))throw Error("엑셀 입금 중복 반영 감지: "+item.name);
   const received=payments.filter(p=>p.key===item.ledgerKey&&!p.voided).reduce((n,p)=>n+Number(p.amount||0),0);
   if(!int(received)||received!==item.alreadyReceived)
     throw Error("입금 기록이 변경되었습니다. 먼저 다시 대조하세요: "+item.name);
   if(!bills[item.ledgerKey]){
     if(!item.createBill)throw Error("청구서가 변경되었습니다: "+item.name);
     bills[item.ledgerKey]={name:item.name,month:item.month,total:item.billTotal,due:""};
   }else if(Number(bills[item.ledgerKey].total)!==item.billTotal){
     throw Error("청구금액이 변경되었습니다. 다시 확인하세요: "+item.name);
   }
   if(!int(item.amount)||item.amount<=0||received+item.amount>item.billTotal)throw Error("반영 금액이 유효하지 않습니다: "+item.name);
   payments.push({id:item.id,key:item.ledgerKey,amount:item.amount,date:item.date,
     payer:null,source:"excel-meter",excelSourceKey:item.sourceKey,
     excelDeclaredTotal:item.excelAmount,recordedAt:at||new Date().toISOString()});
   ids.add(item.id);
 }
 return {...book,bills,payments};
}
root.AjinExcelReceipts={parseExcelDate,analyze,apply};
})(window);
