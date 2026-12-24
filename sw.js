'use strict';
const CACHE='hibi-log-static-v1.24.0';
const CORE=['./index.html','./forms.js?v=1.24.0','./reports.js?v=1.24.0','./manifest.webmanifest','./icon-192.png','./icon-512.png'];
self.addEventListener('install',e=>e.waitUntil(caches.open(CACHE).then(c=>c.addAll(CORE.map(p=>new Request(p,{cache:'reload'})))).then(()=>self.skipWaiting())));
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(keys=>Promise.all(keys.filter(k=>k.startsWith('hibi-log-static-')&&k!==CACHE).map(k=>caches.delete(k)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>{
  const u=new URL(e.request.url);if(e.request.method!=='GET'||u.origin!==self.location.origin)return;
  if(e.request.mode==='navigate'){
    e.respondWith((async()=>{
      try{const r=await fetch(e.request,{cache:'no-store'});if(r.ok){try{const c=await caches.open(CACHE);await c.put('./index.html',r.clone())}catch(_){}return r}
      const fallback=await caches.match('./index.html');return fallback||r}
      catch(error){const cached=await caches.match('./index.html');if(cached)return cached;throw error}
    })());return
  }
  if(CORE.map(p=>new URL(p,self.location.href).href).includes(u.href))e.respondWith(caches.match(e.request).then(r=>r||fetch(e.request)))
});
