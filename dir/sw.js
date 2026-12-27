// The farm app moved to https://givotolamai-bit.github.io/dir/ – this old worker removes itself.
self.addEventListener('install',()=>self.skipWaiting());
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x.startsWith('dir-')).map(x=>caches.delete(x)))).then(()=>self.registration.unregister())));
