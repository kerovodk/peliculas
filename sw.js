/* Abre sem internet. A página vem sempre da rede quando dá; os dados da contagem nunca passam por aqui. */
const V='793a169573',CASCA='casca-'+V,FOTOS='fotos-1',FONTES='fontes-1',IMEI='imei-1';
self.addEventListener('install',e=>{self.skipWaiting();e.waitUntil(caches.open(CASCA).then(c=>c.addAll(['./','manifest.webmanifest','icones/192.png'].map(u=>new Request(u,{cache:'reload'})))))});
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(n=>n.startsWith('casca-')&&n!==CASCA).map(n=>caches.delete(n)))).then(()=>self.clients.claim())));
const guarda=(n,q,r)=>{if(r&&(r.ok||r.type==='opaque')){const c=r.clone();return caches.open(n).then(x=>x.put(q,c)).catch(()=>{})}};
self.addEventListener('fetch',e=>{const q=e.request,u=new URL(q.url);if(q.method!=='GET')return;
  if(q.mode==='navigate'&&u.origin===location.origin){
    const rede=fetch(q).then(r=>{if(r.ok)e.waitUntil(guarda(CASCA,'./',r));return r}),salvo=()=>caches.match('./',{ignoreSearch:true});
    const lento=new Promise(o=>setTimeout(o,4000)).then(salvo).then(r=>r||rede);
    e.respondWith(Promise.race([rede,lento]).catch(async()=>await salvo()||Response.error()));return}
  const fonte=/^fonts\.(googleapis|gstatic)\.com$/.test(u.hostname),minha=u.origin===location.origin,leitor=u.hostname==='cdn.jsdelivr.net';
  if(!fonte&&!minha&&!leitor)return;
  const nome=fonte?FONTES:leitor||u.pathname.includes('/t/')?IMEI:u.pathname.includes('/f/')?FOTOS:CASCA;
  e.respondWith(caches.match(q).then(r=>r||fetch(q).then(n=>{e.waitUntil(Promise.resolve(guarda(nome,q,n)));return n})))});
