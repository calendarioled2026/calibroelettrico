const CACHE='metro-v12';  // cambia numero quando aggiorni i file
const FILE=['./','index.html','ods.js','jszip.min.js','tabella.ods','manifest.json','icon-192.png','icon-512.png'];
self.addEventListener('install',e=>e.waitUntil(caches.open(CACHE).then(c=>c.addAll(FILE)).then(()=>self.skipWaiting())));
self.addEventListener('activate',e=>e.waitUntil(caches.keys()
  .then(k=>Promise.all(k.filter(n=>n.startsWith('metro-')&&n!==CACHE).map(n=>caches.delete(n))))
  .then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>e.respondWith(caches.match(e.request,{ignoreSearch:true}).then(r=>r||fetch(e.request))));
