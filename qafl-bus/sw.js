'use strict';
const CACHE='roma-qafl-bus-shell-v1.0.0';
const HOME=new URL('./index.html',self.location.href);
self.addEventListener('install',e=>e.waitUntil((async()=>{const c=await caches.open(CACHE);await c.add(new Request(HOME,{cache:'reload'}));await self.skipWaiting();})()));
self.addEventListener('activate',e=>e.waitUntil((async()=>{for(const k of await caches.keys())if(k.startsWith('roma-qafl-bus-shell-')&&k!==CACHE)await caches.delete(k);await self.clients.claim();})()));
self.addEventListener('fetch',e=>{const r=e.request,u=new URL(r.url);if(r.method==='GET'&&r.mode==='navigate'&&u.origin===HOME.origin&&(u.pathname===HOME.pathname||u.pathname===new URL('./',HOME).pathname))e.respondWith((async()=>{try{const res=await fetch(r);if(res.ok){try{const c=await caches.open(CACHE);await c.put(HOME,res.clone())}catch{}return res}return (await (await caches.open(CACHE)).match(HOME))||res;}catch{return (await (await caches.open(CACHE)).match(HOME))||Response.error();}})());});
