(function(root){
"use strict";
const office="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const encoder=new TextEncoder();
const tags=(doc,name)=>Array.from(doc.getElementsByTagNameNS("*",name));
const xml=text=>{
 const doc=new DOMParser().parseFromString(text,"application/xml");
 if(doc.doctype||tags(doc,"parsererror").length)throw Error("엑셀 XML을 읽을 수 없습니다.");
 return doc;
};
const child=(node,name)=>Array.from(node?.children||[]).find(n=>n.localName===name);
const newElement=(node,name)=>node.ownerDocument.createElementNS(node.namespaceURI,name);
const monthName=month=>month.slice(0,4)+"년 "+Number(month.slice(5))+"월";
const matchName=name=>name.replace(/\s/g,"").replace(/년0([1-9])월$/,"년$1월");
const crcTable=Uint32Array.from({length:256},(_,i)=>{
 for(let j=0;j<8;j++)i=i&1?0xedb88320^(i>>>1):i>>>1;
 return i;
});
function crc32(bytes){
 let crc=0xffffffff;
 for(const value of bytes)crc=crcTable[(crc^value)&255]^(crc>>>8);
 return (crc^0xffffffff)>>>0;
}
async function pack(reader,changed,removed){
 const files=new Map(reader.zipParts().filter(e=>!removed.has(e.name)).map(e=>[e.name,e]));
 for(const [name,text] of changed){
  const raw=encoder.encode(new XMLSerializer().serializeToString(text));
  files.set(name,{name,method:0,raw:raw.length,crc:crc32(raw),data:raw});
 }
 const parts=[...files.values()].map(e=>({...e,key:encoder.encode(e.name)}));
 const size=22+parts.reduce((acc,e)=>acc+76+2*e.key.length+e.data.length,0);
 if(size>20*1024*1024)throw Error("OneDrive 원본 XLSX 파일 크기 한도를 초과했습니다.");
 const out=new Uint8Array(size),view=new DataView(out.buffer);
 let offset=0;
 const u16=v=>{view.setUint16(offset,v,true);offset+=2;};
 const u32=v=>{view.setUint32(offset,v,true);offset+=4;};
 const write=b=>{out.set(b,offset);offset+=b.length;};
 for(const e of parts){
  e.offset=offset;
  u32(0x04034b50);u16(20);u16(0x800);u16(e.method);u16(0);u16(33);
  u32(e.crc);u32(e.data.length);u32(e.raw);u16(e.key.length);u16(0);write(e.key);write(e.data);
 }
 const central=offset;
 for(const e of parts){
  u32(0x02014b50);u16(20);u16(20);u16(0x800);u16(e.method);u16(0);u16(33);
  u32(e.crc);u32(e.data.length);u32(e.raw);u16(e.key.length);u16(0);u16(0);u16(0);u16(0);
  u32(0);u32(e.offset);write(e.key);
 }
 const length=offset-central;
 u32(0x06054b50);u16(0);u16(0);u16(parts.length);u16(parts.length);u32(length);u32(central);u16(0);
 if(offset!==size)throw Error("엑셀 ZIP 길이를 확인할 수 없습니다.");
 return out;
}
function column(cell){return cell.getAttribute("r").replace(/\d/g,"");}
function colIndex(name){return [...name].reduce((sum,c)=>sum*26+c.charCodeAt(0)-64,0);}
function findOrAdd(row,letter){
 const cells=tags(row,"c");
 const existing=cells.find(c=>column(c)===letter);
 if(existing)return existing;
 const c=newElement(row,"c");
 c.setAttribute("r",letter+row.getAttribute("r"));
 row.insertBefore(c,cells.find(c=>colIndex(column(c))>colIndex(letter))||null);
 return c;
}
function clear(c){c.replaceChildren();c.removeAttribute("t");}
function set(row,letter,value,formula){
 const c=findOrAdd(row,letter);clear(c);
 if(formula){const f=newElement(c,"f");f.textContent=formula;c.append(f);}
 const v=newElement(c,"v");v.textContent=value;c.append(v);
}
function worksheet(doc,shared,plan,unit){
 const lookup=new Map(plan.items.map(item=>[String(item.sourceKey.split("|").at(-1)),item]));
 if(lookup.size!==plan.items.length)throw Error("이월 대상 검침 행이 중복되었습니다.");
 const label=c=>{
  if(!c)return "";
  const type=c.getAttribute("t"),val=child(c,"v")?.textContent||"";
  return type==="s"?shared[Number(val)]||"":type==="inlineStr"?tags(c,"t").map(t=>t.textContent).join(""):val;
 };
 const readHeader=(cells,col)=>label(cells[col]).replace(/\s/g,"");
 const retained=new Set(["dimension","sheetViews","sheetFormatPr","cols","sheetData","mergeCells","printOptions","pageMargins","pageSetup"]);
 for(const element of Array.from(doc.documentElement.children))if(!retained.has(element.localName))element.remove();
 for(const element of tags(doc,"pageSetup"))element.removeAttributeNS(office,"id");
 for(const element of tags(doc,"sheetView"))element.removeAttribute("tabSelected");
 let header, done=0;
 for(const row of tags(doc,"row")){
  const n=row.getAttribute("r");
  const cells=Object.fromEntries(tags(row,"c").map(c=>[column(c),c]));
  if(readHeader(cells,"B")==="거래처"&&readHeader(cells,"C")==="금월검침"&&readHeader(cells,"D")==="전월검침"){
   header=cells;
   continue;
  }
  const item=lookup.get(n);
  for(const [col,c] of Object.entries(cells))
   if(!item||(col!=="B"&&readHeader(header||{},col)!=="거래처")){
    if(!item||col!=="C")clear(c);
   }
  if(!item)continue;
  if(!header||label(cells.B).trim()!==item.name||Number(label(cells.C))!==item.previousReading)
   throw Error("OneDrive 원본의 검침 행이 변경됐습니다 ("+n+"행).");
  const deduction=readHeader(header,"K")==="절사금액"&&readHeader(header,"M")==="잔금";
  if(!["입금액","입금금액","수금금액","수금액"].includes(readHeader(header,"J"))||
     (!deduction&&readHeader(header,"L")!=="잔금"))
   throw Error("OneDrive 원본의 입금 열을 확인할 수 없습니다 ("+n+"행).");
  clear(cells.C);
  const arrears=String(item.arrears/unit);
  set(row,"D",String(item.previousReading));
  set(row,"F",String(item.unitPrice/unit));
  set(row,"H",arrears);
  set(row,"E","",'IF(C'+n+'="","",C'+n+'-D'+n+')');
  set(row,"G","",'IF(E'+n+'="","",ROUNDDOWN(E'+n+'*F'+n+',0))');
  set(row,"I",arrears,"SUM(G"+n+":H"+n+")");
  set(row,deduction?"M":"L",arrears,"I"+n+"-J"+n+(deduction?"-K"+n:""));
  done++;
 }
 if(done!==lookup.size)throw Error("이월 대상 검침 행을 모두 확인할 수 없습니다.");
}
async function patch(reader,sourceName,plan,unit){
 if(reader.recovered||![1,1000].includes(unit)||!plan.items.length)throw Error("원본 XLSX 또는 이월 계획을 확인하세요.");
 const workbook="xl/workbook.xml",rels="xl/_rels/workbook.xml.rels",types="[Content_Types].xml";
 const [book,relationships,content]=await Promise.all([workbook,rels,types].map(async n=>xml(await reader(n))));
 const sheets=tags(book,"sheet"), relations=tags(relationships,"Relationship");
 const source=sheets.find(s=>s.getAttribute("name")===sourceName);
 if(!source)throw Error("OneDrive 원본에서 전월 검침 시트를 찾지 못했습니다.");
 const target=monthName(plan.targetMonth);
 if(sheets.some(s=>matchName(s.getAttribute("name"))===matchName(target)))throw Error(target+" 시트가 이미 있습니다.");
 const sourceRel=relations.find(r=>r.getAttribute("Id")===source.getAttributeNS(office,"id"));
 const normalized=t=>t.startsWith("/")?t.slice(1):"xl/"+t;
 const src=sourceRel&&normalized(sourceRel.getAttribute("Target"));
 if(!src?.startsWith("xl/worksheets/")||sourceRel.getAttribute("TargetMode")==="External")
  throw Error("전월 검침 시트의 위치를 확인할 수 없습니다.");
 const doc=xml(await reader(src));
 const names=new Set(reader.zipParts().map(e=>e.name));
 const shared=names.has("xl/sharedStrings.xml")
  ?tags(xml(await reader("xl/sharedStrings.xml")),"si").map(si=>tags(si,"t").map(t=>t.textContent).join("")):[];
 worksheet(doc,shared,plan,unit);
 let i=1;while(names.has("xl/worksheets/ajinCarry"+i+".xml"))i++;
 const path="xl/worksheets/ajinCarry"+i+".xml";
 const ids=new Set(relations.map(r=>r.getAttribute("Id")));
 let j=1;while(ids.has("rId"+j))j++;
 const id="rId"+j;
 const sheet=newElement(source.parentNode,"sheet");
 sheet.setAttribute("name",target);
 sheet.setAttribute("sheetId",String(1+Math.max(...sheets.map(s=>Number(s.getAttribute("sheetId"))))));
 sheet.setAttributeNS(office,"r:id",id);
 source.parentNode.insertBefore(sheet,source.nextSibling);
 const rel=newElement(relationships.documentElement,"Relationship");
 rel.setAttribute("Id",id);rel.setAttribute("Type",office+"/worksheet");rel.setAttribute("Target",path.slice(3));
 relationships.documentElement.append(rel);
 const override=newElement(content.documentElement,"Override");
 override.setAttribute("PartName","/"+path);
 override.setAttribute("ContentType","application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
 content.documentElement.append(override);
 const former=sheets.indexOf(source);
 for(const [name,attrs] of [["workbookView",["activeTab","firstSheet"]],["definedName",["localSheetId"]]])
  for(const node of tags(book,name))for(const attr of attrs){
   const value=node.getAttribute(attr);
   if(value!==null&&Number(value)>former)node.setAttribute(attr,String(1+Number(value)));
  }
 const removed=new Set();
 for(const r of relations.filter(r=>r.getAttribute("Type").endsWith("/calcChain"))){
  const chain=normalized(r.getAttribute("Target"));
  removed.add(chain);r.remove();
  for(const c of tags(content,"Override"))if(c.getAttribute("PartName")==="/"+chain)c.remove();
 }
 for(const node of tags(book,"calcPr"))node.setAttribute("fullCalcOnLoad","1");
 return pack(reader,new Map([[workbook,book],[rels,relationships],[types,content],[path,doc]]),removed);
}
async function receiptDateStyle(reader,book,changed){
 const relsPath="xl/_rels/workbook.xml.rels",typesPath="[Content_Types].xml";
 const rels=xml(await reader(relsPath));
 const relations=tags(rels,"Relationship");
 const relation=relations.find(r=>r.getAttribute("Type")?.endsWith("/styles"));
 const target=relation?.getAttribute("Target");
 let path,styles;
 if(relation){
  if(!target||relation.getAttribute("TargetMode")==="External")throw Error("원본 엑셀의 입금일 서식을 확인할 수 없습니다.");
  path=target.startsWith("/")?target.slice(1):"xl/"+target;
  styles=xml(await reader(path));
 }else{
  path="xl/styles.xml";
  const used=new Set(reader.zipParts().map(entry=>entry.name));
  if(used.has(path))throw Error("원본 엑셀의 스타일 연결을 확인할 수 없습니다.");
  const types=xml(await reader(typesPath));
  const rel=newElement(rels.documentElement,"Relationship");
  const ids=new Set(relations.map(r=>r.getAttribute("Id")));
  let id=1;
  while(ids.has("rId"+id))id++;
  rel.setAttribute("Id","rId"+id);
  rel.setAttribute("Type",office+"/styles");
  rel.setAttribute("Target","styles.xml");
  rels.documentElement.append(rel);
  const override=newElement(types.documentElement,"Override");
  override.setAttribute("PartName","/"+path);
  override.setAttribute("ContentType","application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");
  types.documentElement.append(override);
  const baseXf='<xf numFmtId="0" fontId="0" fillId="0" borderId="0"';
  styles=xml('<styleSheet xmlns="'+book.documentElement.namespaceURI+'">'+
   '<fonts count="1"><font/></fonts>'+
   '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'+
   '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'+
   '<cellStyleXfs count="1">'+baseXf+'/></cellStyleXfs>'+
   '<cellXfs count="1">'+baseXf+' xfId="0"/></cellXfs>'+
   '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>');
  changed.set(relsPath,rels);
  changed.set(typesPath,types);
 }
 const root=styles.documentElement;
 const cellXfs=child(root,"cellXfs");
 const xfs=Array.from(cellXfs?.children||[]).filter(el=>el.localName==="xf");
 if(!xfs.length)throw Error("원본 엑셀의 셀 서식을 확인할 수 없습니다.");
 let numFmts=child(root,"numFmts");
 const formats=Array.from(numFmts?.children||[]).filter(el=>el.localName==="numFmt");
 const monthDay='m"/"d';
 const compatible=new Set([monthDay,"m/d"]);
 const formatIds=new Set(formats.filter(f=>compatible.has(f.getAttribute("formatCode"))).map(f=>f.getAttribute("numFmtId")));
 let formatId=formatIds.values().next().value;
 if(!formatId){
  if(!numFmts){
   numFmts=newElement(root,"numFmts");
   root.insertBefore(numFmts,root.firstElementChild);
  }
  formatId=String(1+Math.max(163,...formats.map(f=>Number(f.getAttribute("numFmtId"))||0)));
  const format=newElement(numFmts,"numFmt");
  format.setAttribute("numFmtId",formatId);
  format.setAttribute("formatCode",monthDay);
  numFmts.append(format);
  numFmts.setAttribute("count",String(formats.length+1));
  formatIds.add(formatId);
  changed.set(path,styles);
 }
 return cell=>{
  const styleIndex=Number(cell.getAttribute("s")||"0");
  const current=xfs[styleIndex];
  if(!current)throw Error("원본 "+cell.getAttribute("r")+"의 입금일 서식을 확인할 수 없습니다.");
  if(formatIds.has(current.getAttribute("numFmtId"))&&current.getAttribute("applyNumberFormat")!=="0")return;
  // Clone only the target cell style so other cells retain their fill, borders and number format.
  const dateXf=current.cloneNode(true);
  dateXf.setAttribute("numFmtId",formatId);
  dateXf.setAttribute("applyNumberFormat","1");
  let index=xfs.findIndex(xf=>xf.isEqualNode(dateXf));
  if(index===-1){
   index=xfs.length;
   xfs.push(dateXf);
   cellXfs.append(dateXf);
   cellXfs.setAttribute("count",String(xfs.length));
   changed.set(path,styles);
  }
  cell.setAttribute("s",String(index));
 };
}
function putReceiptValue(row,letter,value){
 const target=findOrAdd(row,letter);
 if(child(target,"f"))throw Error(letter+row.getAttribute("r")+"의 수식은 수정할 수 없습니다.");
 for(const node of Array.from(target.children))if(node.localName==="v"||node.localName==="is")node.remove();
 target.removeAttribute("t");
 const node=newElement(target,"v");
 node.textContent=value;
 target.insertBefore(node,target.firstElementChild);
 return target;
}
function storedDateText(cell,shared){
 const type=cell?.getAttribute("t");
 const raw=child(cell,"v")?.textContent;
 if(type==="s"&&/^\d+$/.test(raw||""))return shared[Number(raw)];
 if(type==="inlineStr"){
  const contents=child(cell,"is");
  if(contents)return tags(contents,"t").map(t=>t.textContent).join("");
 }
 if(type==="str")return raw;
}
async function patchReceipts(reader,worksheets,hash,shared=[]){
 if(reader.recovered||!worksheets.size)throw Error("원본 XLSX 또는 입금 요청을 확인하세요.");
 const workbook="xl/workbook.xml";
 const book=xml(await reader(workbook));
 const date1904=tags(book,"workbookPr").some(pr=>["1","true"].includes(pr.getAttribute("date1904")));
 const changed=new Map([[workbook,book]]),warnings=[],writtenKeys=[];
 let written=0,formatted=0,applyDateStyle;
 for(const [path,jobs] of worksheets){
  if(!/^xl\/worksheets\/[^/]+\.xml$/.test(path))throw Error("원본 시트 경로를 확인할 수 없습니다.");
  const doc=xml(await reader(path));
  const rows=new Map(tags(doc,"row").map(row=>[row.getAttribute("r"),row]));
  const seen=new Set();
  let sheetWrites=0;
  for(const job of jobs){
   const n=String(job.row),row=rows.get(n),day=job.date.slice(0,10);
   if(!row||seen.has(n)||job.hash!==hash||![1,1000].includes(job.unit)||!Number.isSafeInteger(job.total)||job.total<=0||
      !/^\d{4}-\d{2}-\d{2}$/.test(day)||job.amountColumn===job.dateColumn||
      [job.amountColumn,job.dateColumn].some(c=>!/^[A-Z]{1,2}$/.test(c)||colIndex(c)<10))
     throw Error("원본 "+n+"행의 입금 요청을 확인할 수 없습니다.");
   seen.add(n);
   const cells=Object.fromEntries(tags(row,"c").map(cell=>[column(cell),cell]));
   if(child(cells[job.amountColumn],"f")||child(cells[job.dateColumn],"f")){
    warnings.push(job.sheet+" "+n+"행 · 입금 칸에 수식이 있습니다.");
    continue;
   }
   const dateCell=cells[job.dateColumn];
   if(job.dateOnly){
    const amountCell=cells[job.amountColumn];
    const amountText=child(amountCell,"v")?.textContent;
    if(storedDateText(dateCell,shared)!==day||!amountText||
      ![null,"n"].includes(amountCell.getAttribute("t"))||Number(amountText)*job.unit!==job.total)
     continue;
   }
   const billed=child(cells.I,"v")?.textContent;
   const paid=job.total/job.unit;
   if(!billed||!Number.isFinite(Number(billed))||paid>Number(billed))throw Error("원본 "+n+"행의 청구금액이 다릅니다.");
   const date=new Date(day+"T00:00:00Z");
   const serial=date.getTime()/86400000+(date1904?24107:25569);
   if(!Number.isInteger(serial)||serial<0||date.toISOString().slice(0,10)!==day)
    throw Error("원본 입금일을 확인할 수 없습니다.");
   applyDateStyle??=await receiptDateStyle(reader,book,changed);
   applyDateStyle(putReceiptValue(row,job.dateColumn,String(serial)));
   sheetWrites++;
   if(job.dateOnly){
    formatted++;
    continue;
   }
   putReceiptValue(row,job.amountColumn,String(paid));
   const balance=cells.L;
   if(job.amountColumn==="J"&&child(balance,"f")?.textContent.replace(/\s/g,"")==="I"+n+"-J"+n){
    let cache=child(balance,"v");
    if(!cache){cache=newElement(balance,"v");balance.append(cache);}
    cache.textContent=String((Math.round(Number(billed)*job.unit)-job.total)/job.unit);
   }
   written++;
   writtenKeys.push(job.key);
  }
  if(sheetWrites)changed.set(path,doc);
 }
 if(written)for(const node of tags(book,"calcPr"))node.setAttribute("fullCalcOnLoad","1");
 else changed.delete(workbook);
 return {bytes:written||formatted?await pack(reader,changed,new Set()):null,written,formatted,writtenKeys,warnings};
}
root.AjinOriginalCarryXlsx={patch,patchReceipts};
})(window);
