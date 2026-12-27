// Keeps the page and the photos on the phone, so the app opens without reception.
const V='ad86cb34',PHOTOS='photos-1';
self.addEventListener('install',e=>{self.skipWaiting();e.waitUntil(caches.open('page-'+V).then(c=>c.addAll(['./','manifest.json','icon-192.png'])))});
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x!=='page-'+V&&x!==PHOTOS).map(x=>caches.delete(x)))).then(()=>clients.claim())));
self.addEventListener('fetch',e=>{const u=new URL(e.request.url);if(e.request.method!=='GET'||u.origin!==location.origin)return;
if(u.pathname.endsWith('.webp'))e.respondWith(caches.open(PHOTOS).then(c=>c.match(e.request).then(r=>r||fetch(e.request).then(n=>{if(n.ok)c.put(e.request,n.clone());return n}))));
else e.respondWith(fetch(e.request).then(n=>{if(n.ok){const k=n.clone();caches.open('page-'+V).then(c=>c.put(e.request,k))}return n}).catch(()=>caches.match(e.request,{ignoreSearch:true}).then(r=>r||caches.match('./'))))});
