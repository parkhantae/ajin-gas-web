const assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm');
const saved=new Map();
let hasStore=false;
const db={objectStoreNames:{contains:()=>hasStore},
 createObjectStore:()=>{hasStore=true},
 close:()=>{},
 transaction:()=>{
  const tr={};
  const request=fn=>{
   const req={};
   queueMicrotask(()=>{req.result=fn();req.onsuccess?.();queueMicrotask(()=>tr.oncomplete?.())});
   return req;
  };
  tr.objectStore=()=>({
   get:key=>request(()=>saved.get(key)),
   put:item=>request(()=>{saved.set(item.id,item);return item.id}),
   delete:key=>request(()=>{saved.delete(key)})
  });
  return tr;
 }};
const index={open:()=>{const req={result:db};queueMicrotask(()=>{if(!hasStore)req.onupgradeneeded?.();req.onsuccess?.()});return req}};
let permission='granted',version=1;
const makeFile=()=>({name:'검침.xlsx',size:500+version,lastModified:1000+version,arrayBuffer:async()=>new Uint8Array(200).buffer});
const handle={kind:'file',queryPermission:async()=>permission,requestPermission:async()=>{permission='granted';return permission},getFile:async()=>makeFile()};
const root={indexedDB:index,showOpenFilePicker:async()=>[handle]};
vm.runInNewContext(fs.readFileSync('original-file.js','utf8'),{window:root});
const api=root.AjinOriginalFile;
async function run(){
 assert.equal(api.available(),true);
 assert.equal(await api.read(),null);
 const c=await api.choose();assert.equal(c.file.name,'검침.xlsx');
 await api.remember(c.handle,c.file);
 assert.equal((await api.snapshot(await api.read())).status,'unchanged');
 version++;assert.equal((await api.snapshot(await api.read())).status,'changed');
 permission='prompt';assert.equal((await api.snapshot(await api.read())).status,'permission');
 assert.equal((await api.snapshot(await api.read(),{interactive:true})).status,'changed');
 await api.forget();assert.equal(await api.read(),null);
 console.log('Original Excel file handle: remembered, detected edits, permission and disconnect PASS');
}
run().catch(e=>{console.error(e);process.exit(1)});
