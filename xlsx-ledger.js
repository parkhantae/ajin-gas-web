/* AjinGas V4.9: editable, offline XLSX export for bills and actual payments.
 * Preserves the original meter-reading file; creates an up-to-date workbook. */
(function(root){
 "use strict";
 const encoder=new TextEncoder();
 const xml=s=>String(s??"").replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;")
  .replace(/"/g,"&quot;").replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g,"");
 function crc32(bytes){
  let n=0xffffffff;
  for(const b of bytes){n^=b;for(let i=0;i<8;i++)n=(n>>>1)^((n&1)?0xedb88320:0)}
  return (n^0xffffffff)>>>0;
 }
 function zip(files){
  const parts=Object.entries(files).map(([name,value])=>({
    name:encoder.encode(name),value:encoder.encode(value)
  }));
  let total=22;
  for(const p of parts)total+=30+p.name.length+p.value.length+46+p.name.length;
  if(total>45*1024*1024)throw Error("내보내는 엑셀 파일 크기가 너무 큽니다.");
  const out=new Uint8Array(total),dv=new DataView(out.buffer);
  let pos=0;
  const offsets=[];
  const write16=v=>{dv.setUint16(pos,v,true);pos+=2};
  const write32=v=>{dv.setUint32(pos,v>>>0,true);pos+=4};
  const write=a=>{out.set(a,pos);pos+=a.length};
  for(const p of parts){
    p.crc=crc32(p.value);offsets.push(pos);
    write32(0x04034b50);write16(20);write16(0x800);write16(0);
    write16(0);write16(0);write32(p.crc);
    write32(p.value.length);write32(p.value.length);
    write16(p.name.length);write16(0);write(p.name);write(p.value);
  }
  const dir=pos;
  parts.forEach((p,i)=>{
    write32(0x02014b50);write16(20);write16(20);write16(0x800);write16(0);
    write16(0);write16(0);write32(p.crc);
    write32(p.value.length);write32(p.value.length);
    write16(p.name.length);write16(0);write16(0);write16(0);write16(0);
    write32(0);write32(offsets[i]);write(p.name);
  });
  const directorySize=pos-dir;
  write32(0x06054b50);write16(0);write16(0);write16(parts.length);write16(parts.length);
  write32(directorySize);write32(dir);write16(0);
  if(pos!==out.length)throw Error("XLSX ZIP 크기 오류");
  return out;
 }
 function address(c,r){
  let col=c+1,result="";
  while(col){col--;result=String.fromCharCode(65+col%26)+result;col=Math.floor(col/26)}
  return result+r;
 }
 function cell(value,c,r,header=false,formula=null){
  const ref=address(c,r),style=header?1:typeof value==="number"?2:0;
  if(formula)return '<c r="'+ref+'" s="'+style+'"><f>'+xml(formula)+'</f><v>'+(value===""?"":Number(value||0))+'</v></c>';
  if(typeof value==="number"&&Number.isFinite(value))return '<c r="'+ref+'" s="'+style+'"><v>'+value+'</v></c>';
  return '<c r="'+ref+'" s="'+style+'" t="inlineStr"><is><t>'+xml(value)+'</t></is></c>';
 }
 function worksheet(headers,rows,widths,formula){
  const lines=[],all=[headers,...rows];
  all.forEach((values,i)=>{
    const r=i+1;
    lines.push('<row r="'+r+'"'+(i===0?' ht="26" customHeight="1"':'')+'>'+
      values.map((value,j)=>cell(value,j,r,i===0,formula?.(i,j))).join('')+'</row>');
  });
  const cols=widths.map((width,i)=>'<col min="'+(i+1)+'" max="'+(i+1)+'" width="'+width+'" customWidth="1"/>').join('');
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
  '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+
  '<dimension ref="A1:'+address(headers.length-1,all.length)+'"/>'+
  '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'+
  '<sheetFormatPr defaultRowHeight="19"/><cols>'+cols+'</cols><sheetData>'+lines.join('')+'</sheetData>'+
  (all.length>1?'<autoFilter ref="A1:'+address(headers.length-1,all.length)+'"/>':'')+'</worksheet>';
 }
 const styles='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
 '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+
 '<fonts count="2"><font><sz val="11"/><name val="Malgun Gothic"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Malgun Gothic"/></font></fonts>'+
 '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF17334B"/><bgColor indexed="64"/></patternFill></fill></fills>'+
 '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'+
 '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'+
 '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'+
 '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'+
 '<xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>';
 function exportXlsx(book){
  if(!book||!book.bills||!Array.isArray(book.payments))throw Error("입금 장부를 먼저 확인하세요.");
  const bills=Object.entries(book.bills).sort((a,b)=>String(b[1].month||"").localeCompare(String(a[1].month||""),"ko"));
  const payments=book.payments;
  if(bills.length>30000||payments.length>50000)throw Error("내보낼 기록이 너무 많습니다.");
  const paid=key=>payments.filter(p=>!p.voided&&p.key===key).reduce((sum,p)=>sum+Number(p.amount||0),0);
  const balances=bills.map(([key,b])=>[String(b.name||key),String(b.month||""),Number(b.total||0),paid(key),Number(b.total||0)-paid(key),String(b.due||""),key]);
  const receiptRows=payments.map(p=>{
    const b=book.bills[p.key]||{};
    return [String(p.date||""),String(b.name||p.key),String(b.month||""),String(p.payer||root.AjinPaymentMeta?.payerFor(p)||"미기록"),
      Number(p.amount||0),p.voided?"삭제(잔액 제외)":"반영 완료",p.autoApplied?"자동":"수동"];
  });
  const sum=bills.reduce((n,[,b])=>n+Number(b.total||0),0);
  const sumPaid=bills.reduce((n,[key])=>n+paid(key),0);
  const totalRow=["합계","",sum,sumPaid,sum-sumPaid,"",""];
  const n=balances.length+2;
  const balanceRows=[...balances,totalRow];
  const balanceSheet=worksheet(["거래처","청구월","청구금액(원)","실제입금(원)","남은잔액(원)","납기일","청구서 식별값"],balanceRows,[26,16,20,20,20,18,39],(i,j)=>{
    if(i===0)return null;
    if(i===balanceRows.length&&j>=2&&j<=4)return j===4?"C"+n+"-D"+n:"SUM("+address(j,2)+":"+address(j,n-1)+")";
    if(i<balanceRows.length&&j===4)return "C"+(i+1)+"-D"+(i+1);
    return null;
  });
  const detailSheet=worksheet(["입금일시","거래처","청구월","입금자","입금액(원)","상태","등록"],receiptRows,[24,28,16,23,20,22,12]);
  const files={
   "[Content_Types].xml":'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
   "_rels/.rels":'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
   "xl/workbook.xml":'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="청구입금현황" sheetId="1" r:id="rId1"/><sheet name="입금내역" sheetId="2" r:id="rId2"/></sheets><calcPr fullCalcOnLoad="1"/></workbook>',
   "xl/_rels/workbook.xml.rels":'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
   "xl/styles.xml":styles,
   "xl/worksheets/sheet1.xml":balanceSheet,
   "xl/worksheets/sheet2.xml":detailSheet
  };
  return zip(files);
 }

 function exportCarryover(plan){
   if(!plan?.items?.length||!/^\d{4}-\d{2}$/.test(plan.targetMonth))throw Error("이월 자료를 확인하세요.");
   if(plan.items.length>30000)throw Error("검침 행이 너무 많습니다.");
   const [year,month]=plan.targetMonth.split("-").map(Number);
   const head=["검침일","거래처","금월검침","전월검침","사용량","단가(원)","이번달 요금(원)","미납 요금(원)","총 청구금액(원)","전월 청구액(원)","전월 입금(원)","전월 청구서 키","주의사항","입금액(원)","입금날짜"];
   const dataRows=plan.items.map(x=>["",x.name,"",x.previousReading,"",x.unitPrice,"",x.arrears,"",x.sourceTotal,x.received,x.ledgerKey||x.sourceKey,
     [x.source==="엑셀"?"입금 장부 미등록 · 엑셀 기준":"",x.autoLinked?"기존 수동 청구서와 연결됨":"",x.credit?"초과입금 · 별도 검토":"",x.existing?"다음 달 청구 이미 등록":"",x.excelPending?"엑셀 입금 포함·장부 미확정":""].filter(Boolean).join(" / "),"",""]);
   const data=worksheet(head,dataRows,[18,26,15,15,14,17,23,23,24,22,20,44,43,20,20],(i,j)=>{
     if(!i)return null;
     const n=i+1;
     if(j===4)return 'IF(C'+n+'="","",C'+n+'-D'+n+')';
     if(j===6)return 'IF(E'+n+'="","",ROUND(E'+n+'*F'+n+',0))';
     if(j===7)return 'MAX(0,J'+n+'-K'+n+')';
     if(j===8)return 'IF(G'+n+'="","",G'+n+'+H'+n+')';
     return null;
   });
   const guide=worksheet(["항목","설명"],[
     ["전월",plan.sourceMonth],["새 청구월",plan.targetMonth],
     ["전월 검침 이월","전월 C열 → 새 달 D열"],
     ["새 달 검침","첫 시트 C열의 당월 검침값과 A열 검침일을 직접 작성하세요"],
     ["자동 수식","E열 사용량, G열 이번 달 요금, H열 전월 미수, I열 총 청구금액"],
     ["기준 입금액","내보내기 시점의 입금 장부와 검증된 엑셀 입금 차액을 포함한 초안입니다. 새 입금 반영 후 다시 저장하세요."],
     ["엑셀 미확정 입금",String(plan.excelPendingCount||0)+"건 / "+String(plan.excelPendingTotal||0)+"원 · 장부에는 자동 등록하지 않습니다."],
     ["엑셀 확인 오류",plan.excelReviewError||"없음"],
     ...((plan.excelReviewWarnings||[]).map(w=>["입금 보류",w])),
     ["입금 일시 확인","전월입금내역 시트에는 11월 청구분에 연결된 실제 입금 날짜·시간을 은행 문자 또는 엑셀에서 확인한 날짜를 표시합니다."],
     ["입금월과 청구월","12월에 입금된 11월 요금도 11월 입금으로 반영합니다. 입금일은 12월 날짜 그대로 유지합니다."],
     ["입금액 수동 변경","K열 전월 입금액을 바꾸면 H열이 재계산됩니다. 단, 앱 입금 장부는 자동 변경되지 않습니다."],
     ["중복 차감 금지","11월 입금은 11월 잔액 계산에만 반영되며 12월 입금으로 중복 처리하면 안 됩니다."],
     ["원본 안전","기존 검침 엑셀과 입금 장부는 변경하지 않습니다."],
     ["12월 청구","새 검침을 입력한 뒤 이 엑셀을 웹앱에 다시 선택해 청구서를 확인하세요."],
     ["검토 사항","장부 미등록, 초과입금, 이미 등록된 다음 달 청구서를 확인하세요."]
   ],[33,110]);
   const receiptRows=plan.items.flatMap(item=>(item.paymentDetails||[]).map(p=>[
     item.name,item.sourceMonth,p.date,p.payer,Number(p.amount),
     p.voided?"취소(미수금 계산 제외)":p.excelPending?"엑셀 포함·장부 미확정":"입금 반영",item.ledgerKey||item.sourceKey
   ]));
   if(receiptRows.length>50000)throw Error("입금 기록이 너무 많습니다.");
   const receipts=worksheet(["거래처","청구월","실제 입금일시","입금자","입금액(원)","처리 상태","전월 청구서 키"],
     receiptRows,[26,16,26,26,20,27,43]);
   const contentTypes='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>';
   const relationships='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';
   return zip({
    "[Content_Types].xml":contentTypes,
    "_rels/.rels":relationships+'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    "xl/workbook.xml":'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="'+year+'년 '+month+'월" sheetId="1" r:id="rId1"/><sheet name="이월안내" sheetId="2" r:id="rId2"/><sheet name="전월입금내역" sheetId="3" r:id="rId3"/></sheets><calcPr fullCalcOnLoad="1"/></workbook>',
    "xl/_rels/workbook.xml.rels":relationships+
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'+
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'+
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>'+
      '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
    "xl/styles.xml":styles,
    "xl/worksheets/sheet1.xml":data,
    "xl/worksheets/sheet2.xml":guide,
    "xl/worksheets/sheet3.xml":receipts
   });
 }

 root.AjinXlsxLedger={exportXlsx,exportCarryover};
})(window);
