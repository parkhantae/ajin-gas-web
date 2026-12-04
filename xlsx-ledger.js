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
  if(formula)return '<c r="'+ref+'" s="'+style+'"><f>'+xml(formula)+'</f><v>'+Number(value||0)+'</v></c>';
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
  if(!book||!book.bills||!Array.isArray(book.payments))throw Error("수금 장부를 먼저 확인하세요.");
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
  const balanceSheet=worksheet(["거래처","청구월","청구금액(원)","실제수금(원)","남은잔액(원)","납기일","청구서 식별값"],balanceRows,[26,16,20,20,20,18,39],(i,j)=>{
    if(i===0)return null;
    if(i===balanceRows.length&&j>=2&&j<=4)return j===4?"C"+n+"-D"+n:"SUM("+address(j,2)+":"+address(j,n-1)+")";
    if(i<balanceRows.length&&j===4)return "C"+(i+1)+"-D"+(i+1);
    return null;
  });
  const detailSheet=worksheet(["입금일시","거래처","청구월","입금자","입금액(원)","상태","등록"],receiptRows,[24,28,16,23,20,22,12]);
  const files={
   "[Content_Types].xml":'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
   "_rels/.rels":'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
   "xl/workbook.xml":'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="청구수금현황" sheetId="1" r:id="rId1"/><sheet name="입금내역" sheetId="2" r:id="rId2"/></sheets><calcPr fullCalcOnLoad="1"/></workbook>',
   "xl/_rels/workbook.xml.rels":'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
   "xl/styles.xml":styles,
   "xl/worksheets/sheet1.xml":balanceSheet,
   "xl/worksheets/sheet2.xml":detailSheet
  };
  return zip(files);
 }
 root.AjinXlsxLedger={exportXlsx};
})(window);
