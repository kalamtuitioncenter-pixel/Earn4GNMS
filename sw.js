const CACHE_VERSION='earn4gnms-v12';
self.addEventListener('install',e=>{e.waitUntil(caches.open(CACHE_VERSION).then(c=>c.addAll(['./','./index.html'])).catch(()=>{}));self.skipWaiting()});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x!==CACHE_VERSION).map(x=>caches.delete(x)))));self.clients.claim()});
// network-first, but always revalidate with the server (a stale HTTP-cached index.html was the risk); cache is only the offline fallback
self.addEventListener('fetch',e=>{if(e.request.method!=='GET')return;const req=e.request.mode==='navigate'?e.request.url:e.request;
 e.respondWith(fetch(req,{cache:'no-cache'}).then(r=>{const c=r.clone();caches.open(CACHE_VERSION).then(x=>x.put(e.request,c));return r}).catch(()=>caches.match(e.request)))});
