// 제일곳간 설치용 서비스 워커: 아무것도 저장하지 않고 늘 서버에서 새로 받아 옴 (옛 화면이 남지 않게)
self.addEventListener('install', function () { self.skipWaiting(); });
self.addEventListener('activate', function (e) { e.waitUntil(self.clients.claim()); });
self.addEventListener('fetch', function () {});
