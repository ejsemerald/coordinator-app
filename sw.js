const C='coord-v11';
const ASSETS=['./','index.html','manifest.json','banner.png','footer-logo.png','icon-192.png','icon-512.png','docx.js','data.js','builder.js','jszip.min.js','mdoc.js','xdoc.js','pv.js','template.docx','attendance.xlsx','cover.jpg','closing.jpg','fbconfig.js','fb.js'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(C).then(c=>c.addAll(ASSETS)));self.skipWaiting()});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==C).map(k=>caches.delete(k)))).then(()=>self.clients.claim()))});
self.addEventListener('fetch',e=>{
  if(e.request.method!=='GET')return;
  const u=new URL(e.request.url);
  /* مكتبات Firebase من gstatic: كاش أول (عشان تشتغل من غير نت بعد أول مرة) */
  if(u.hostname==='www.gstatic.com'&&u.pathname.indexOf('/firebasejs/')===0){
    e.respondWith(caches.match(e.request).then(r=>r||fetch(e.request).then(res=>{if(res&&res.ok){const cp=res.clone();caches.open(C).then(c=>c.put(e.request,cp))}return res})));return;
  }
  if(u.origin!==location.origin)return;
  const heavy=/\.(png|docx|xlsx|jpg)$/.test(u.pathname)||/\/(docx|jszip\.min)\.js$/.test(u.pathname);
  e.respondWith(heavy?caches.match(e.request).then(r=>r||fetch(e.request)):
    fetch(e.request).then(r=>{const cp=r.clone();caches.open(C).then(c=>c.put(e.request,cp));return r}).catch(()=>caches.match(e.request,{ignoreSearch:true}).then(r=>r||caches.match('index.html'))));
});
