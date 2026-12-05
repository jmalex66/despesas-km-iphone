const CACHE='despesas-km-1faf4284ae';
const FILES=["./", "app.js", "config.js", "graph.js", "i18n.js", "icons/apple-touch-icon.png", "icons/icon-192.png", "icons/icon-512-maskable.png", "icons/icon-512.png", "index.html", "lib/capacitor.js", "lib/jszip.min.js", "lib/pdf-lib.min.js", "manifest.webmanifest", "ocr.js", "tpl.js", "xlsxgen.js"];
self.addEventListener('install',e=>{ e.waitUntil(caches.open(CACHE).then(c=>c.addAll(FILES)).then(()=>self.skipWaiting())); });
self.addEventListener('activate',e=>{ e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==CACHE&&k.startsWith('despesas-km-')).map(k=>caches.delete(k)))).then(()=>self.clients.claim())); });
self.addEventListener('fetch',e=>{
  const u=new URL(e.request.url);
  if(e.request.method!=='GET') return;
  if(u.origin===location.origin){ e.respondWith(caches.match(e.request,{ignoreSearch:true}).then(r=>r||fetch(e.request))); return; }
  if(u.hostname==='cdn.jsdelivr.net'){ // leitor de talões (Tesseract) e línguas: guarda depois da 1.ª vez
    e.respondWith(caches.open('despesas-km-cdn').then(c=>c.match(e.request).then(r=>r||fetch(e.request).then(n=>{ if(n.ok) c.put(e.request,n.clone()); return n; }))));
  }
});
