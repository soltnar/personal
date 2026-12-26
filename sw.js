const SHELL='personnel-shell-v5.0.60';
const FILES=['./','./index.html','./styles.css?v=5.0.29','./script.js?v=5.0.49','./report-ui.js?v=5.0.53','./payroll-ui.js?v=5.0.49','./supabase/functions/_shared/payroll-workbook.mjs?v=2','./saby-login.js?v=5.0.59','./workspace.js?v=5.0.53','./access-ui.js?v=5.0.29','./telegram-ui.js?v=5.0.29','./role-workspace.css?v=5.0.55','./role-workspace.js?v=5.0.60','./staffing-model.js?v=1','./staffing-ui.js?v=3','./vendor/feather.min.js','./manifest.webmanifest','./icon.svg?v=5.0.29','./personnel-icon-32.png','./personnel-icon-180.png','./personnel-icon-192.png','./personnel-icon-new-year.svg','./personnel-icon-512.png','./personnel-icon-maskable-512.png'];
self.addEventListener('install',event=>{event.waitUntil(caches.open(SHELL).then(cache=>cache.addAll(FILES)));self.skipWaiting();});
self.addEventListener('activate',event=>{event.waitUntil(caches.keys().then(keys=>Promise.all(keys.filter(k=>k.startsWith('personnel-shell-')&&k!==SHELL).map(k=>caches.delete(k)))).then(()=>self.clients.claim()));});
self.addEventListener('fetch',event=>{
  const url=new URL(event.request.url);
  // Cache public UI only. Never persist tokens, API responses or reports.
  if(event.request.method!=='GET'||url.origin!==self.location.origin||!FILES.some(path=>new URL(path,self.registration.scope).href===url.href))return;
  event.respondWith(fetch(event.request).catch(()=>caches.match(event.request)));
});
