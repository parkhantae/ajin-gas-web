const CACHE='ajin-app-v69-write-requests';
const SHELL=['./index.html','./sync.js','./auth-session.js','./payer-match.js','./other-receipts.js','./payment-meta.js','./excel-cache.js','./auto-pay.js','./ledger-ops.js','./meter-ledger.js','./excel-receipts.js','./excel-writes.js','./excel-receipts-ui.js','./xlsx-ledger.js','./monthly-carry.js','./monthly-carry-ui.js','./excel-cloud.js','./excel-cloud-sync.js','./original-file.js','./bill-revisions.js','./meter-edits.js','./external-excel.js','./manifest.webmanifest','./icon.svg','./icon-192.png','./icon-512.png'];
self.addEventListener('install',event=>{
  event.waitUntil(caches.open(CACHE).then(c=>c.addAll(SHELL)).then(()=>self.skipWaiting()));
});
self.addEventListener('activate',event=>{
  event.waitUntil(caches.keys().then(keys=>Promise.all(keys.filter(x=>x!==CACHE).map(x=>caches.delete(x)))).then(()=>self.clients.claim()));
});
self.addEventListener('fetch',event=>{
  const url=new URL(event.request.url);
  if(url.origin!==self.location.origin||event.request.method!=='GET')return;
  if(!SHELL.some(p=>url.pathname===new URL(p,self.registration.scope).pathname))return;
  // HTML/network always wins; old cached HTML is only used when offline.
  const req=url.pathname.endsWith('/index.html')||url.pathname===new URL('./',self.registration.scope).pathname
    ?new Request(event.request,{cache:'no-store'}):event.request;
  event.respondWith(fetch(req).catch(()=>caches.match(event.request,{ignoreSearch:true})));
});