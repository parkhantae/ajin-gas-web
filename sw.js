const CACHE='ajin-app-v7619-original-review';
const SHELL=['./index.html','./sync.js','./sync-review.js','./original-review.js','./auth-session.js','./payer-match.js','./other-receipts.js','./payment-meta.js','./excel-cache.js','./auto-pay.js','./ledger-ops.js','./meter-ledger.js','./excel-receipts.js','./excel-writes.js','./excel-receipts-ui.js','./xlsx-ledger.js','./monthly-carry.js','./monthly-carry-ui.js','./onedrive-carry.js','./original-carry-xlsx.js','./excel-cloud.js','./excel-cloud-sync.js','./original-file.js','./bill-revisions.js','./meter-edits.js','./external-excel.js','./manifest.webmanifest','./icon.svg','./icon-192.png','./icon-512.png'];
const VERSIONED=['./excel-cloud-sync.js?v=7613','./excel-writes.js?v=7619','./original-review.js?v=7619','./sync.js?v=7618','./sync-review.js?v=7618','./meter-edits.js?v=7618','./auto-pay.js?v=764','./monthly-carry-ui.js?v=761','./onedrive-carry.js?v=7612','./excel-cache.js?v=765','./original-carry-xlsx.js?v=7617','./other-receipts.js?v=7618','./manifest.webmanifest?v=74'];
self.addEventListener('install',event=>{
  event.waitUntil(caches.open(CACHE).then(c=>c.addAll([...SHELL,...VERSIONED].map(p=>new Request(new URL(p,self.registration.scope),{cache:'reload'})))).then(()=>self.skipWaiting()));
});
self.addEventListener('activate',event=>{
  event.waitUntil(caches.keys().then(keys=>Promise.all(keys.filter(x=>x.startsWith('ajin-app-')&&x!==CACHE).map(x=>caches.delete(x)))).then(()=>self.clients.claim()));
});
self.addEventListener('fetch',event=>{
  const url=new URL(event.request.url);
  if(url.origin!==self.location.origin||event.request.method!=='GET')return;
  if(!SHELL.some(p=>url.pathname===new URL(p,self.registration.scope).pathname))return;
  // Do not reuse stale HTTP cache or substitute older script versions.
  const req=new Request(event.request,{cache:'no-store'});
  event.respondWith(fetch(req).catch(async()=>{
    const cache=await caches.open(CACHE);
    const exact=await cache.match(event.request);
    if(exact)return exact;
    if(event.request.mode==='navigate')return (await cache.match(new URL('./index.html',self.registration.scope)))||Response.error();
    return Response.error();
  }));
});
