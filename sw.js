"use strict";

const root = self.registration.scope;
const prefix = "warehouse-count:" + encodeURIComponent(root) + ":";
// 每次更新介面檔案時一併更改版本。舊分頁關閉後才啟用新版。
const cacheName = prefix + "v16";
const indexUrl = new URL("./index.html", root).href;
const shell = new Set([
  indexUrl,
  ...["./style.css", "./app.js", "./issues.js", "./stock.js", "./scanner.js", "./lib/xlsx.full.min.js",
    "./lib/zxing.min.js", "./lib/zxing.LICENSE.txt",
    "./manifest.webmanifest", "./icon.svg"].map(path => new URL(path, root).href)
]);

self.addEventListener("install", event => {
  const requests = Array.from(shell, url => new Request(url, {
    cache: "reload", mode: "same-origin", redirect: "error"
  }));
  event.waitUntil(caches.open(cacheName).then(cache => cache.addAll(requests)));
});

self.addEventListener("activate", event => {
  event.waitUntil((async () => {
    const names = await caches.keys();
    await Promise.all(names
      .filter(name => name.startsWith(prefix) && name !== cacheName)
      .map(name => caches.delete(name)));
    await self.clients.claim();
  })());
});

self.addEventListener("fetch", event => {
  if (event.request.method !== "GET") return;
  const url = new URL(event.request.url);
  url.search = "";
  url.hash = "";
  // 目錄首頁和 index.html 共用一份快取，其他網址不攔截。
  const key = url.href === root ? indexUrl : url.href;
  if (!shell.has(key)) return;
  event.respondWith(caches.match(key, { cacheName })
    .catch(() => undefined)
    .then(hit => hit || fetch(event.request)));
});
