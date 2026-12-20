// Konstruktions-Hub: nur für die App-Installation; speichert nichts zwischen (immer aktuelle Version)
self.addEventListener('install',()=>self.skipWaiting());
self.addEventListener('activate',e=>e.waitUntil(self.clients.claim()));
