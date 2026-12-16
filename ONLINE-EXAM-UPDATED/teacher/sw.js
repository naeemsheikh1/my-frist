const CACHE='oe-shell-202612150619';
self.addEventListener('install',e=>{e.waitUntil(caches.open(CACHE).then(c=>c.addAll(['./','./index.html'])).then(()=>self.skipWaiting()))});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x!==CACHE).map(x=>caches.delete(x)))).then(()=>self.clients.claim()))});
self.addEventListener('fetch',e=>{const u=new URL(e.request.url);
 if(e.request.method!=='GET')return; // API (POST) goes straight to network
 if(u.hostname.includes('script.google')||u.hostname.includes('googleusercontent'))return;
 const isDoc=e.request.mode==='navigate'||e.request.destination==='document';
 e.respondWith(caches.open(CACHE).then(async c=>{
  const hit=await c.match(e.request,{ignoreSearch:true});
  const net=fetch(e.request).then(r=>{if(r.ok||r.type==='opaque')c.put(e.request,r.clone());return r}).catch(()=>hit);
  return isDoc?(net||hit):(hit||net); // page: network-first so updates show; assets: cache-first for speed
 }))});
