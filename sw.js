const C='ot-wtp-v61',F=['./','index.html','manifest.json','icon-192.png','icon-512.png','favicon.png','config.js','logo-bechtel.jpg','logo-pems.jpg','https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(C).then(c=>c.addAll(F)));self.skipWaiting()});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x!==C&&x!=='ot-cfg').map(x=>caches.delete(x)))).then(()=>self.clients.claim()))});
self.addEventListener('fetch',e=>{if(e.request.method!=='GET')return;const same=new URL(e.request.url).origin===location.origin;
  e.respondWith((same?fetch(e.request.url,{cache:'no-cache'}):fetch(e.request)).then(r=>{const cp=r.clone();caches.open(C).then(c=>c.put(e.request,cp));return r}).catch(()=>caches.match(e.request,{ignoreSearch:true})))});
// ---------- OT pendientes: el PDF queda en el celular y sube en segundo plano; se borra solo cuando el flujo confirma ----------
function pdb(){return new Promise((res,rej)=>{const q=indexedDB.open('ot_pdf',1);q.onupgradeneeded=()=>q.result.createObjectStore('p',{keyPath:'k'});q.onsuccess=()=>res(q.result);q.onerror=()=>rej(q.error)})}
function pop(mode,fn){return pdb().then(db=>new Promise((res,rej)=>{const t=db.transaction('p',mode),r=fn(t.objectStore('p'));t.oncomplete=()=>{res(r&&r.result);db.close()};t.onerror=()=>{rej(t.error);db.close()}}))}
async function b64(blob){const u=new Uint8Array(await blob.arrayBuffer());let s='';for(let i=0;i<u.length;i+=0x8000)s+=String.fromCharCode.apply(null,u.subarray(i,i+0x8000));return btoa(s)}
async function getUrl(){const r=await (await caches.open('ot-cfg')).match('/__url');return r?r.text():''}
async function setUrl(u){if(u)await (await caches.open('ot-cfg')).put('/__url',new Response(u))}
async function avisar(m){(await self.clients.matchAll({type:'window',includeUncontrolled:true})).forEach(c=>c.postMessage(m))}
let corriendo=null;
function subir(){if(!corriendo){const fn=async()=>{for(let i=0;i<4;i++){const r=await subirPdfs();if(!r.quedan||!r.avanzo)return r}};corriendo=(self.navigator&&navigator.locks?navigator.locks.request('ot-pdf',fn):fn()).finally(()=>{corriendo=null})}return corriendo}
async function subirPdfs(){
  const url=await getUrl();if(!url)return{quedan:0};
  let L=[];try{L=((await pop('readonly',s=>s.getAll()))||[]).filter(x=>x.rec&&x.blob)}catch(e){return{quedan:0}}
  let hechas=0;
  for(const x of L){
    await avisar({tipo:'pdf',subiendo:true,id:x.k,archivo:x.rec.archivo});
    try{const pdf=x.blob.size<25*1048576?await b64(x.blob):'';
      const ac=new AbortController(),to=setTimeout(()=>ac.abort(),600000);
      let r;try{r=await fetch(url,{method:'POST',body:JSON.stringify({...x.rec,pdf}),signal:ac.signal})}finally{clearTimeout(to)}
      const ok=r.status===504||!!((await r.json().catch(()=>null))||{}).ok;   // 504 = el flujo tardó más de 2 min pero sigue y guarda
      if(ok){await pop('readwrite',s=>s.delete(x.k));hechas++;await avisar({tipo:'pdf',ok:true,id:x.k,archivo:x.rec.archivo})}
    }catch(e){}
  }
  const quedan=(await pop('readonly',s=>s.count()).catch(()=>0))||0;await avisar({tipo:'pdf',fin:true,quedan});return{quedan,avanzo:hechas>0};
}
self.addEventListener('message',e=>{const d=e.data||{};if(d.tipo==='subir')e.waitUntil(setUrl(d.url).then(subir))});
self.addEventListener('sync',e=>{if(e.tag==='ot-pdf')e.waitUntil(subir().then(r=>{if(r&&r.quedan)throw new Error('quedan')}))});
