// Service worker de la punch list de GUINDI.
// Guarda el armazon (HTML, CSS, JS, logo, iconos y las librerias de Excel y PDF)
// para que la app abra y exporte sin internet. Los datos viven en el telefono.
const VERSION='punch-v11';
const ARMAZON=['/','/index.html','/app.css','/app.js','/logo.png','/manifest.json',
 '/icon-192.png','/icon-512.png','/icon-maskable-512.png',
 '/vendor/jspdf.umd.min.js','/vendor/exceljs.min.js'];
self.addEventListener('install',e=>{e.waitUntil((async()=>{
 const c=await caches.open(VERSION);
 await Promise.all(ARMAZON.map(async u=>{try{await c.add(new Request(u,{cache:'reload'}))}catch(err){console.warn('no se pudo guardar',u)}}));
 await self.skipWaiting()})())});
self.addEventListener('activate',e=>{e.waitUntil((async()=>{
 const n=await caches.keys();
 await Promise.all(n.filter(x=>x!==VERSION).map(x=>caches.delete(x)));
 await self.clients.claim()})())});
self.addEventListener('fetch',e=>{
 const r=e.request;
 if(r.method!=='GET')return;
 const u=new URL(r.url);
 if(u.origin!==self.location.origin)return;
 if(r.mode==='navigate'||r.destination==='document'){
  e.respondWith((async()=>{try{
   const red=await fetch(r);
   if(red&&red.ok){const c=await caches.open(VERSION);c.put('/index.html',red.clone())}
   return red}catch(err){
   const c=await caches.open(VERSION);
   return (await c.match('/index.html'))||(await c.match('/'))||Response.error()}})());
  return}
 e.respondWith((async()=>{
  const c=await caches.open(VERSION);
  const g=await c.match(r,{ignoreSearch:true});
  const red=fetch(r).then(x=>{if(x&&x.ok)c.put(r,x.clone());return x}).catch(()=>null);
  return g||(await red)||Response.error()})());
});
