/* AjinGas V4.6: keep the last validated workbook in this browser only.
 * No network requests, no Supabase or GitHub uploads of customer worksheets. */
(function(root){
  "use strict";
  const DB_NAME="ajin-excel-cache-v1";
  const STORE="workbooks";
  const KEY="last-valid-workbook";
  const MAX_BYTES=30*1024*1024;
  function openDB(){
    return new Promise((resolve,reject)=>{
      if(!root.indexedDB)return reject(new Error("이 브라우저는 엑셀 자동 보관을 지원하지 않습니다."));
      let req;
      try{req=root.indexedDB.open(DB_NAME,1)}catch(e){reject(e);return}
      req.onupgradeneeded=()=>{
        const db=req.result;
        if(!db.objectStoreNames.contains(STORE))db.createObjectStore(STORE,{keyPath:"id"});
      };
      req.onsuccess=()=>resolve(req.result);
      req.onerror=()=>reject(req.error||new Error("엑셀 보관함 열기 실패"));
      req.onblocked=()=>reject(new Error("다른 앱 창이 엑셀 보관함 갱신을 막고 있습니다."));
    });
  }
  async function transaction(mode,makeRequest){
    const db=await openDB();
    return new Promise((resolve,reject)=>{
      let tx,output;
      try{
        tx=db.transaction(STORE,mode);
        const request=makeRequest(tx.objectStore(STORE));
        request.onsuccess=()=>{output=request.result};
        request.onerror=()=>{ /* transaction.onerror handles the rejection */ };
        tx.oncomplete=()=>{db.close();resolve(output)};
        tx.onerror=()=>{const error=tx.error||new Error("엑셀 저장소 오류");db.close();reject(error)};
        tx.onabort=()=>{const error=tx.error||new Error("엑셀 저장이 취소되었습니다.");db.close();reject(error)};
      }catch(e){db.close();reject(e)}
    });
  }
  async function save(buffer,name,sheetName="",oneDriveTag=""){
    if(!(buffer instanceof ArrayBuffer)||buffer.byteLength<30)throw Error("엑셀 파일 데이터가 올바르지 않습니다.");
    if(buffer.byteLength>MAX_BYTES)throw Error("30MB를 넘는 파일은 자동 보관되지 않습니다. 엑셀 사용은 가능합니다.");
    if(typeof name!=="string"||!name.toLowerCase().endsWith(".xlsx"))throw Error("엑셀(.xlsx) 파일만 보관할 수 있습니다.");
    await transaction("readwrite",s=>s.put({
      id:KEY,data:buffer,name:name.slice(0,180),sheetName:String(sheetName).slice(0,120),oneDriveTag:String(oneDriveTag),savedAt:Date.now()
    }));
    return true;
  }
  async function read(){
    const record=await transaction("readonly",s=>s.get(KEY));
    if(!record)return null;
    if(!(record.data instanceof ArrayBuffer)||!record.name)throw Error("보관된 엑셀 자료 형식이 올바르지 않습니다.");
    return record;
  }
  async function rememberSheet(name){
    // Preserve the exact uploaded bytes; only the selected worksheet changes.
    const record=await read();
    if(!record)return false;
    await save(record.data,record.name,name,record.oneDriveTag);
    return true;
  }
  async function forget(){await transaction("readwrite",s=>s.delete(KEY));return true}
  root.AjinExcelCache={save,read,rememberSheet,forget};
})(window);
