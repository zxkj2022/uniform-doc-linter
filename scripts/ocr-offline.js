// files 和 version 由 Vite 构建时注入。模型另由推理 Worker 校验和缓存。
const base = self.registration.scope;
const prefix = `uniform-ocr-shell-${new URL(base).pathname}-`;
const cacheName = prefix + version;
const shell = new Set(files.map((path) => new URL(path, base).href));
const runtime = new Set(['wasm', 'mjs'].map((ext) => new URL(`ocr-wasm/ort-wasm-simd-threaded.${ext}`, base).href));

self.addEventListener('install', (event) => {
  event.waitUntil((async () => {
    const cache = await caches.open(cacheName);
    await cache.addAll([...shell]);
    await self.skipWaiting();
  })());
});

self.addEventListener('activate', (event) => {
  event.waitUntil((async () => {
    await self.clients.claim();
    for (const name of await caches.keys()) {
      if (name.startsWith(prefix) && name !== cacheName) await caches.delete(name);
    }
  })());
});

self.addEventListener('fetch', (event) => {
  const { request } = event;
  if (request.method !== 'GET') return;
  const url = new URL(request.url);
  if (request.mode === 'navigate' && [base, base + 'index.html'].includes(url.origin + url.pathname)) {
    event.respondWith(fetch(request).catch(() => caches.match(base, { cacheName })));
    return;
  }
  if (!shell.has(url.href) && !runtime.has(url.href)) return;
  event.respondWith((async () => {
    const cache = await caches.open(cacheName);
    // 安装预缓存不带 Origin，而同源 modulepreload 带 Origin。仅对上述固定静态 URL 忽略 Vary。
    const hit = await cache.match(request, { ignoreVary: true });
    if (hit) return hit;
    const response = await fetch(request);
    if (runtime.has(url.href) && response.ok && !/html/i.test(response.headers.get('content-type'))) {
      await cache.put(request, response.clone()).catch(() => {});
    }
    return response;
  })());
});
