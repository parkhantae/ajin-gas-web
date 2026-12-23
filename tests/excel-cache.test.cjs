const assert=require('node:assert/strict');
const fs=require('node:fs');
function fakeIndexedDB(){
  const records=new Map();
  let created=false;
  const db={
    objectStoreNames:{contains:()=>created},
    createObjectStore:()=>{created=true},
    close:()=>{},
    transaction:()=>{
      const tx={};
      tx.objectStore=()=>({
        get(key){return request(()=>records.get(key))},
        put(value){return request(()=>{records.set(value.id,value);return value.id})},
        delete(key){return request(()=>{records.delete(key);return undefined})}
      });
      function request(handler){
        const req={};
        queueMicrotask(()=>{
          try{req.result=handler();req.onsuccess?.();queueMicrotask(()=>tx.oncomplete?.())}
          catch(e){tx.error=e;tx.onerror?.()}
        });
        return req;
      }
      return tx;
    }
  };
  return {open:()=>{
    const req={result:db};
    queueMicrotask(()=>{if(!created)req.onupgradeneeded?.();req.onsuccess?.()});
    return req;
  }};
}
async function main(){
  const win={indexedDB:fakeIndexedDB()};
  new Function('window',fs.readFileSync('excel-cache.js','utf8'))(win);
  const cache=win.AjinExcelCache;
  assert.equal(await cache.read(),null,'New device has no saved Excel');
  const input=new Uint8Array(120);input[0]=80;input[1]=75;input[2]=3;input[3]=4;
  await cache.save(input.buffer,'검침자료.xlsx','2026년 12월','original-v1');
  const loaded=await cache.read();
  assert.equal(loaded.name,'검침자료.xlsx');
  assert.equal(loaded.sheetName,'2026년 12월');
  assert.equal(loaded.data.byteLength,120);
  assert.equal(new Uint8Array(loaded.data)[0],80);
  await cache.rememberSheet('2026년 11월');
  assert.equal((await cache.read()).sheetName,'2026년 11월');
  assert.equal((await cache.read()).oneDriveTag,'original-v1','Worksheet selection preserves the OneDrive version');
  assert.equal((await cache.read()).data.byteLength,120);
  await assert.rejects(cache.save(input.buffer,'wrong.csv'));
  const replaced=new Uint8Array(240);
  await cache.save(replaced.buffer,'새검침.xlsx','2027년 1월');
  assert.equal((await cache.read()).name,'새검침.xlsx');
  assert.equal((await cache.read()).oneDriveTag,'','Manual replacement clears the OneDrive version');
  await cache.forget();
  assert.equal(await cache.read(),null,'Delete should remove only saved workbook');
  console.log('Excel cache: restore, chosen worksheet, replace, invalid file, delete — passed');
}
main().catch(e=>{console.error(e);process.exitCode=1});
