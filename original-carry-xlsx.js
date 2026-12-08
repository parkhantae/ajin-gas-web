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
root.AjinOriginalCarryXlsx={patch};
})(window);
