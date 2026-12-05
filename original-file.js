/* AjinGas V5.1: reconnect original XLSX with explicit File System Access permission.
 * No background disk access without an already granted file handle. */
(function(root){
"use strict";
const DB="ajin-original-file-v1",STORE="handles",KEY="original";
let sessionEntry=null;
function available(){return typeof root.showOpenFilePicker==="function"&&!!root.indexedDB}
async function open(){
 if(!root.indexedDB)throw Error("이 브라우저에서는 원본 엑셀 파일 연결이 지원되지 않습니다.");
 return new Promise((resolve,reject)=>{
  let req;try{req=root.indexedDB.open(DB,1)}catch(e){reject(e);return}
  req.onupgradeneeded=()=>{if(!req.result.objectStoreNames.contains(STORE))req.result.createObjectStore(STORE,{keyPath:"id"})};
  req.onsuccess=()=>resolve(req.result);
  req.onerror=()=>reject(req.error||Error("원본 파일 보관함 열기 실패"));
  req.onblocked=()=>reject(Error("다른 앱 창에서 보관함을 사용 중입니다."));
 });
}
async function tx(mode,callback){
 const db=await open();
 return new Promise((resolve,reject)=>{
  let tr,output,settled=false;
  const fail=error=>{if(!settled){settled=true;db.close();reject(error||Error("엑셀 파일 보관함 오류"))}};
  try{
    tr=db.transaction(STORE,mode);
    const req=callback(tr.objectStore(STORE));
    req.onsuccess=()=>{output=req.result};
    tr.oncomplete=()=>{if(!settled){settled=true;db.close();resolve(output)}};
    tr.onerror=()=>fail(tr.error);
    tr.onabort=()=>fail(tr.error);
  }catch(e){fail(e)}
 });
}
async function read(){return sessionEntry||(await tx("readonly",store=>store.get(KEY)))||null}
async function remember(handle,file,directory=null){
 if(!handle||handle.kind!=="file"||!file||!file.name?.toLowerCase().endsWith(".xlsx"))throw Error("원본 XLSX 파일을 선택하세요.");
 sessionEntry={id:KEY,handle,directory,name:file.name,size:file.size,lastModified:file.lastModified};
 try{await tx("readwrite",store=>store.put(sessionEntry));return true}catch(e){return false}
}
async function forget(){sessionEntry=null;await tx("readwrite",store=>store.delete(KEY));return true}
async function choose(){
 if(!available())throw Error("이 브라우저에서는 원본 자동 연결이 지원되지 않습니다. 최신 Chrome에서 원본 파일 연결을 시도하거나 수정된 엑셀을 다시 선택하세요.");
 const handles=await root.showOpenFilePicker({
  multiple:false,
  types:[{description:"엑셀 통합문서 (.xlsx)",accept:{"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet":[".xlsx"]}}],
  excludeAcceptAllOption:false
 });
 const handle=handles?.[0];if(!handle||handle.kind!=="file")return null;
 const file=await handle.getFile();
 if(!file.name.toLowerCase().endsWith(".xlsx"))throw Error(".xlsx 파일만 연결할 수 있습니다.");
 return {handle,file};
}
async function chooseDirectory(){
 if(typeof root.showDirectoryPicker!=="function")throw Error("이 브라우저는 폴더 연결을 지원하지 않습니다.");
 const directory=await root.showDirectoryPicker({mode:"read"}),files=[];
 for await(const [name,handle] of directory.entries())if(handle.kind==="file"&&/\.xlsx$/i.test(name)&&!name.startsWith("~$"))files.push({name,handle});
 return {directory,files};
}
async function snapshot(entry,{force=false,interactive=false}={}){
 if(!entry)return {status:"absent"};
 if(!entry.handle?.getFile&&!entry.directory)return {status:"unsupported"};
 const permissionHandle=entry.directory||entry.handle;
 let permission=typeof permissionHandle.queryPermission==="function"?"prompt":"granted";
 if(typeof permissionHandle.queryPermission==="function"){
  permission=await permissionHandle.queryPermission({mode:"read"});
  if(permission!=="granted"&&interactive&&typeof permissionHandle.requestPermission==="function"){
    permission=await permissionHandle.requestPermission({mode:"read"});
  }
 }
 if(permission!=="granted")return {status:"permission"};
 const handle=entry.directory?await entry.directory.getFileHandle(entry.name):entry.handle;
 const file=await handle.getFile();
 if(!file.name.toLowerCase().endsWith(".xlsx"))return {status:"unsupported"};
 if(!force&&file.size===entry.size&&file.lastModified===entry.lastModified)return {status:"unchanged"};
 return {status:"changed",file,handle,directory:entry.directory||null};
}
root.AjinOriginalFile={available,choose,chooseDirectory,read,remember,forget,snapshot};
})(window);
