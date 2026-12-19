// Garde une copie de l'app sur le téléphone pour qu'elle s'ouvre sans réseau.
// Les fichiers de l'app sont relus sur Internet quand c'est possible (pour avoir la dernière version),
// et la copie sert seulement hors ligne. Les échanges avec Microsoft / OneDrive ne passent jamais par ici.
const CACHE="budget-v1";
const SHELL=["./","index.html","config.js","manifest.webmanifest","apple-touch-icon.png","icon-192.png","icon-512.png",
  "https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js"];
self.addEventListener("install",e=>{e.waitUntil(caches.open(CACHE).then(c=>Promise.allSettled(SHELL.map(u=>c.add(u)))).then(()=>self.skipWaiting()))});
self.addEventListener("activate",e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==CACHE).map(k=>caches.delete(k)))).then(()=>self.clients.claim()))});
self.addEventListener("fetch",e=>{
  const req=e.request;if(req.method!=="GET")return;
  const u=new URL(req.url);
  const same=u.origin===location.origin,cdn=u.hostname==="cdnjs.cloudflare.com";
  if(!same&&!cdn)return;
  if(cdn){e.respondWith(caches.match(req).then(r=>r||fetch(req).then(res=>{const c=res.clone();caches.open(CACHE).then(x=>x.put(req,c));return res})));return}
  e.respondWith(fetch(req).then(res=>{if(res.ok){const c=res.clone();caches.open(CACHE).then(x=>x.put(req.mode==="navigate"?"index.html":req,c))}return res})
    .catch(()=>caches.match(req.mode==="navigate"?"index.html":req,{ignoreSearch:true}).then(r=>r||caches.match("index.html"))));
});
