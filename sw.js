// Khi cập nhật ứng dụng, tăng số phiên bản bên dưới
const PREFIX='hdfood-', CACHE=PREFIX+'v21';
const SHELL=['./','index.html','manifest.webmanifest','icon-192.png','icon-512.png','icon-maskable-512.png','apple-touch-icon.png'];
const LIBS=['https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js','https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js'];
const LIB_HOSTS=['cdn.jsdelivr.net','tessdata.projectnaptha.com'];

self.addEventListener('install',e=>{e.waitUntil((async()=>{
  const c=await caches.open(CACHE);
  await c.addAll(SHELL);
  await Promise.allSettled(LIBS.map(u=>c.add(new Request(u,{mode:'cors'}))));
  await self.skipWaiting();
})());});

self.addEventListener('activate',e=>{e.waitUntil((async()=>{
  for(const k of await caches.keys()) if(k.startsWith(PREFIX)&&k!==CACHE) await caches.delete(k);
  await self.clients.claim();
})());});

self.addEventListener('fetch',e=>{
  const req=e.request, url=new URL(req.url);
  if(req.method!=='GET') return;
  if(LIB_HOSTS.includes(url.hostname)){ // thư viện: ưu tiên bản đã lưu
    e.respondWith((async()=>{
      const c=await caches.open(CACHE), hit=await c.match(req);
      if(hit) return hit;
      const res=await fetch(req);
      if(res.ok||res.type==='opaque') e.waitUntil(c.put(req,res.clone()));
      return res;
    })());
  } else if(url.origin===location.origin && url.href.startsWith(self.registration.scope)){
    // file ứng dụng: ưu tiên mạng, mất mạng thì dùng bản đã lưu
    e.respondWith((async()=>{
      const c=await caches.open(CACHE);
      try{
        const res=await fetch(req);
        if(res.ok) e.waitUntil(c.put(req,res.clone()));
        return res;
      }catch(err){
        const hit=await c.match(req,{ignoreSearch:true}) || (req.mode==='navigate' && await c.match('index.html'));
        if(hit) return hit;
        throw err;
      }
    })());
  }
  // Các yêu cầu khác (đồng bộ cloud...) đi thẳng ra mạng, không lưu đệm
});
