// Only the NSR crew page is offline-capable. Never cache /office/ or API requests.
const ROOT = new URL(self.registration.scope);
const BASE = new URL("../", ROOT);
const PREFIX = "nsr-snowlog-crew-";
const CACHE = PREFIX + "v5-20261221-lists2";
function asset(url) {
  return url.origin === ROOT.origin && ["_next/static/", "fonts/", "t/national-snow-removal-pro/", "brand/"].some(p => url.pathname.startsWith(BASE.pathname + p));
}
async function save(cache, key, request) {
  const res = await fetch(request, { cache: "no-cache" });
  if (res.ok) await cache.put(key, res.clone()).catch(() => {});
  return res;
}
async function warm() {
  const cache = await caches.open(CACHE);
  const page = await save(cache, ROOT.href, ROOT.href);
  if (!page.ok) throw Error("Crew page unavailable");
  const urls = [...(await page.text()).matchAll(/(?:href|src)="([^"]+)"/g)].map(m => new URL(m[1], ROOT));
  for (const weight of ["Regular", "Medium", "SemiBold"]) urls.push(new URL(`fonts/InstrumentSans-${weight}.ttf`, BASE));
  await Promise.all([...new Set(urls.filter(asset).map(u => u.href))].map(u => cache.add(u)));
}
self.addEventListener("install", e => e.waitUntil(warm().then(() => self.skipWaiting())));
self.addEventListener("activate", e => e.waitUntil((async () => {
  for (const k of await caches.keys()) if (k.startsWith(PREFIX) && k !== CACHE) await caches.delete(k);
  await self.clients.claim();
})()));
self.addEventListener("fetch", e => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== "GET" || url.origin !== ROOT.origin) return;
  if (req.mode === "navigate" && url.pathname === ROOT.pathname) {
    e.respondWith(caches.open(CACHE).then(c => save(c, ROOT.href, req).catch(() => c.match(ROOT.href))));
  } else if (asset(url)) {
    e.respondWith(caches.open(CACHE).then(async c => await c.match(req) || save(c, req, req)));
  }
});
self.addEventListener("message", e => {
  if (e.data?.type !== "warm" || !Array.isArray(e.data.urls)) return;
  e.waitUntil(caches.open(CACHE).then(c => Promise.allSettled(e.data.urls.slice(0, 100).map(async u => {
    const url = new URL(u, ROOT);
    if (asset(url) && !(await c.match(url))) await c.add(url);
  }))));
});
