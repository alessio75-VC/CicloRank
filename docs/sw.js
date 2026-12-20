const CACHE = "ciclorank-v1";
const ASSETS = ["./", "./index.html", "./style.css", "./i18n.js", "./excel.js", "./app.js", "./manifest.json"];

self.addEventListener("install", e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(ASSETS)));
});

self.addEventListener("fetch", e => {
  e.respondWith(caches.match(e.request).then(res => res || fetch(e.request)));
});
