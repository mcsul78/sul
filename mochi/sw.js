'use strict';
const prefix='mochi-sul-offline-',cacheName=prefix+'990f816752a43bacbe';
const address=path=>new URL(path,self.registration.scope).href;
const pages=[''];
const extras=['cockatiel.webmanifest','cockatiel-180.png','cockatiel-192.png','cockatiel-512.png'];
async function storeFile(cache,path){
 const response=await fetch(address(path)+(path?'':'?bundle=990f816752a43bacbe'),{cache:'no-store',credentials:'same-origin'});
 if(!response.ok||response.redirected)throw new Error('Game file unavailable');
 if(pages.includes(path)){
  const text=await response.clone().text();
  if(!text.includes('name="cockatiel-app" content="offline-v1"')||!text.includes('COCO_CHECK')||!text.includes('tune-go-crazy')||!text.includes('tune-snow-flower')||!text.includes('startDesk')||!text.includes('initSongPanel')||!text.includes('routineTick')||!text.includes('</html>'))throw new Error('Incomplete game page');
 }else if(path.endsWith('.png')){
  if(!(response.headers.get('content-type')||'').startsWith('image/png'))throw new Error('Invalid icon');
 }else if((await response.clone().json()).start_url!=='./')throw new Error('Invalid manifest');
 await cache.put(address(path),response)
}
async function installGame(){
 const cache=await caches.open(cacheName);
 await Promise.all(pages.map(path=>storeFile(cache,path)));
 await Promise.all(extras.map(path=>storeFile(cache,path).catch(()=>null)))
}
self.addEventListener('install',event=>{
 event.waitUntil(installGame().then(()=>self.skipWaiting()))
});
self.addEventListener('activate',event=>{
 event.waitUntil((async()=>{
  const names=await caches.keys();
  await Promise.all(names.filter(n=>n.startsWith(prefix)&&n!==cacheName).map(n=>caches.delete(n)));
  await self.clients.claim()
 })())
});
self.addEventListener('message',event=>{
 if(!event.data)return;
 if(event.data.kind==='COCO_CHECK'&&event.ports[0]){
  const reply=event.ports[0];
  event.waitUntil((async()=>{
   const cache=await caches.open(cacheName);
   const found=await Promise.all(pages.map(name=>cache.match(address(name),{ignoreVary:true})));
   reply.postMessage(found.every(Boolean)?'COCO_READY':'COCO_MISSING')
  })().catch(()=>reply.postMessage('COCO_MISSING')))
 }
 if(event.data.kind==='COCO_REPAIR'){
  event.waitUntil(installGame().then(()=>event.source.postMessage('COCO_RECHECK')).catch(()=>null))
 }
});
self.addEventListener('fetch',event=>{
 const request=event.request;
 if(request.method!=='GET')return;
 const url=new URL(request.url);
 if(url.origin!==self.location.origin)return;
 const file=pages.concat(extras).find(name=>new URL(address(name)).pathname===url.pathname);
 if(file===undefined || url.search || request.headers.has('Authorization'))return;
 event.respondWith((async()=>{
  let saved;
  try{saved=await (await caches.open(cacheName)).match(address(file),{ignoreVary:true})}catch(e){}
  return saved||fetch(request)
 })())
});
