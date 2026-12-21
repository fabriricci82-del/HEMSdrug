const CACHE='hemsfarmacia-v25';
const FILES=['./','./index.html','./manifest.webmanifest','./icon-192.png','./icon-512.png','./zxing.min.js','./tesseract.min.js','./worker.min.js','./tesseract-core-simd-lstm.wasm.js','./tesseract-core-lstm.wasm.js','./eng.traineddata.gz','./Barlow-Regular.woff','./Barlow-Medium.woff','./Barlow-SemiBold.woff','./Barlow-Bold.woff','./BarlowSemiCondensed-SemiBold.woff','./BarlowSemiCondensed-Bold.woff'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(CACHE).then(c=>c.addAll(FILES)));self.skipWaiting()});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x!==CACHE).map(x=>caches.delete(x)))).then(()=>self.clients.claim()))});
self.addEventListener('fetch',e=>{
  if(e.request.method!=='GET')return;
  const url=new URL(e.request.url);
  if(url.origin===location.origin){
    // rete prima per avere sempre l'ultima versione, cache se offline
    e.respondWith(fetch(e.request).then(r=>{if(r.ok){const c=r.clone();caches.open(CACHE).then(x=>x.put(e.request,c))}return r}).catch(()=>caches.match(e.request,{ignoreSearch:true}).then(r=>r||caches.match('./index.html'))));
  }else if(/fonts\.(googleapis|gstatic)\.com$/.test(url.hostname)){
    e.respondWith(caches.match(e.request).then(r=>r||fetch(e.request).then(res=>{const c=res.clone();caches.open(CACHE).then(x=>x.put(e.request,c));return res}).catch(()=>new Response('',{status:504}))));
  }
});
