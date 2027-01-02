// 영어 공부 비서 — 앱 설치용. 항상 최신 화면을 받고, 인터넷이 끊기면 저장해 둔 화면을 보여 준다.
const C='engbuddy-v1';
self.addEventListener('install',e=>{self.skipWaiting();e.waitUntil(caches.open(C).then(c=>c.addAll(['./','manifest.webmanifest','icon-192.png'])))});
self.addEventListener('activate',e=>e.waitUntil(self.clients.claim()));
self.addEventListener('fetch',e=>{const r=e.request;if(r.method!=='GET')return;const u=new URL(r.url),font=/fonts\.(googleapis|gstatic)\.com$/.test(u.hostname);if(u.origin!==location.origin&&!font)return;
 if(font){e.respondWith(caches.match(r).then(m=>m||fetch(r).then(s=>{const k=s.clone();caches.open(C).then(c=>c.put(r,k));return s})));return}
 e.respondWith(fetch(r).then(s=>{if(s.ok){const k=s.clone();caches.open(C).then(c=>c.put(r,k))}return s}).catch(()=>caches.open(C).then(c=>c.match(r,{ignoreSearch:true}).then(m=>m||c.match('./')))))});
