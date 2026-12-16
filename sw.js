// النسخة القديمة من التطبيق اتنقلت لـ https://ikaf-group.github.io/ikaf-catalog/
// الملف ده بيمسح الكاش القديم ويلغي نفسه ويحوّل أي شاشة مفتوحة للرابط الجديد
self.addEventListener('install', function(){ self.skipWaiting(); });
self.addEventListener('activate', function(e){
  e.waitUntil(
    caches.keys().then(function(ks){ return Promise.all(ks.map(function(k){ return caches.delete(k); })); })
      .then(function(){ return self.registration.unregister(); })
      .then(function(){ return self.clients.matchAll({type:'window'}); })
      .then(function(cs){ cs.forEach(function(c){ c.navigate('https://ikaf-group.github.io/ikaf-catalog/'); }); })
  );
});
