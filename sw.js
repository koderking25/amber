// Amber service worker: keeps the app working offline and streams audio + covers from OneDrive.
//  • app files: served from cache, refreshed in the background (the app opens with no signal)
//  • audio/ID?o=path: a downloaded copy if there is one, otherwise streamed from OneDrive (range by range, so seeking is instant)
//  • art/ID.jpg: album covers from "Amber App Data/art", cached for good
const VERSION = '20261225230556';
const SHELL = `amber-shell-${VERSION}`;
const FOLDER = 'Amber App Data';
const BASE = new URL('./', self.registration.scope).href;
const SHELL_FILES = ['./', 'index.html', 'phone.js', 'phone.css', 'config.js', 'app.js', 'store.js', 'ui.js', 'views.js', 'player.js', 'icons.js', 'styles.css', 'favicon.svg', 'manifest.webmanifest', 'icon-180.png', 'icon-512.png'];
const enc = (p) => p.split('/').map(encodeURIComponent).join('/');

self.addEventListener('install', (e) => { e.waitUntil(caches.open(SHELL).then((c) => c.addAll(SHELL_FILES)).then(() => self.skipWaiting())); });
self.addEventListener('activate', (e) => {
  e.waitUntil((async () => {
    for (const k of await caches.keys()) if (k.startsWith('amber-shell-') && k !== SHELL) await caches.delete(k);
    await self.clients.claim();
  })());
});

// ---- token: written by the page into IndexedDB; if it's stale, ask an open page for a fresh one
const idb = () => new Promise((ok, no) => { const r = indexedDB.open('amber', 1); r.onupgradeneeded = () => r.result.createObjectStore('kv'); r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); });
async function kvGet(k) { const db = await idb(); return new Promise((ok) => { const q = db.transaction('kv').objectStore('kv').get(k); q.onsuccess = () => ok(q.result); q.onerror = () => ok(null); }); }
let askN = 0; const waiting = new Map();
self.addEventListener('message', (e) => {
  const d = e.data || {};
  if (d.type === 'token' && waiting.has(d.id)) { waiting.get(d.id)(d.token); waiting.delete(d.id); }
  if (d.type === 'resolve') for (const it of d.items || []) downloadUrl(it.op).catch(() => {});
});
async function token() {
  const t = await kvGet('token');
  if (t?.access && t.exp > Date.now()) return t.access;
  for (const c of await self.clients.matchAll()) {
    const id = ++askN;
    const got = await new Promise((ok) => { waiting.set(id, ok); c.postMessage({ type: 'need-token', id }); setTimeout(() => ok(null), 8000); });
    if (got) return got;
  }
  return t?.access || null;
}
async function graphMeta(path) {
  const mock = await kvGet('mock');
  if (mock) return `${mock}/api/phone/dev/file?p=${encodeURIComponent(path)}`;
  const tk = await token(); if (!tk) throw new Error('no token');
  const r = await fetch(`https://graph.microsoft.com/v1.0/me/drive/root:/${enc(path)}?select=@microsoft.graph.downloadUrl`, { headers: { Authorization: 'Bearer ' + tk } });
  if (r.status === 404) return null;
  if (!r.ok) throw new Error('graph ' + r.status);
  return (await r.json())['@microsoft.graph.downloadUrl'];
}
// pre-signed download links last about an hour; keep them 40 minutes
const urls = new Map();
async function downloadUrl(op, force = false) {
  const hit = urls.get(op);
  if (!force && hit && hit.exp > Date.now()) return hit.url;
  const p = graphMeta(op).then((url) => { if (url) urls.set(op, { url, exp: Date.now() + 40 * 60e3 }); else urls.delete(op); return url; });
  urls.set(op, { url: null, exp: 0, p });
  return p;
}

// ---- a full cached file, sliced for whatever range the player asks for
async function sliced(resp, req) {
  const blob = await resp.blob();
  const m = /bytes=(\d*)-(\d*)/.exec(req.headers.get('range') || '');
  const type = resp.headers.get('Content-Type') || 'audio/mpeg';
  if (!m) return new Response(blob, { status: 200, headers: { 'Content-Type': type, 'Content-Length': String(blob.size), 'Accept-Ranges': 'bytes' } });
  let a = m[1] === '' ? blob.size - Number(m[2]) : Number(m[1]);
  let b = m[1] !== '' && m[2] !== '' ? Number(m[2]) : blob.size - 1;
  a = Math.max(0, a); b = Math.min(blob.size - 1, b);
  return new Response(blob.slice(a, b + 1), { status: 206, headers: { 'Content-Type': type, 'Content-Length': String(b - a + 1), 'Content-Range': `bytes ${a}-${b}/${blob.size}`, 'Accept-Ranges': 'bytes' } });
}

async function audio(req, url) {
  const id = url.pathname.split('/').pop();
  const hit = await (await caches.open('amber-audio')).match(BASE + 'audio/' + id);
  if (hit) return sliced(hit, req);
  const op = (url.searchParams.get('o') || '').replace(/\?r=\d+$/, '');
  if (!op) return new Response('not on OneDrive', { status: 404 });
  const range = req.headers.get('range');
  for (let attempt = 0; attempt < 2; attempt++) {
    const dl = await downloadUrl(op, attempt > 0);
    if (!dl) return new Response('not found', { status: 404 });
    const r = await fetch(dl, { headers: range ? { Range: range } : {} });
    if (r.ok) {
      const h = new Headers();
      for (const k of ['Content-Length', 'Content-Range', 'Accept-Ranges']) if (r.headers.get(k)) h.set(k, r.headers.get(k));
      h.set('Content-Type', 'audio/mpeg'); if (!h.has('Accept-Ranges')) h.set('Accept-Ranges', 'bytes');
      return new Response(r.body, { status: r.status, headers: h });
    }
    if (![401, 403, 404, 410].includes(r.status)) return new Response('stream failed', { status: 502 });
  }
  return new Response('stream failed', { status: 502 });
}

// covers: ask OneDrive in small groups so a page full of albums doesn't fire hundreds of calls at once
let active = 0; const q = [];
const slot = () => new Promise((ok) => { if (active < 6) { active++; ok(); } else q.push(ok); });
const free = () => { active--; const n = q.shift(); if (n) { active++; n(); } };
async function art(req, url) {
  const cache = await caches.open('amber-art');
  const key = BASE + 'art/' + url.pathname.split('/').pop();
  const hit = await cache.match(key);
  if (hit) return hit;
  await slot();
  try {
    const dl = await graphMeta(`${FOLDER}/art/${url.pathname.split('/').pop()}`);
    if (!dl) return new Response('', { status: 404 });
    const r = await fetch(dl);
    if (!r.ok) return new Response('', { status: 404 });
    const blob = await r.blob();
    const resp = new Response(blob, { headers: { 'Content-Type': 'image/jpeg', 'Cache-Control': 'max-age=31536000' } });
    cache.put(key, resp.clone());
    return resp;
  } catch { return new Response('', { status: 503 }); }
  finally { free(); }
}

self.addEventListener('fetch', (e) => {
  const url = new URL(e.request.url);
  if (url.origin !== location.origin || e.request.method !== 'GET') return;
  const rel = url.href.slice(BASE.length);
  if (rel.startsWith('audio/')) return e.respondWith(audio(e.request, url));
  if (rel.startsWith('art/')) return e.respondWith(art(e.request, url));
  // app files: cache first, update in the background
  e.respondWith((async () => {
    const c = await caches.open(SHELL);
    const hit = await c.match(e.request, { ignoreSearch: true });
    const net = fetch(e.request).then((r) => { if (r.ok) c.put(e.request, r.clone()); return r; }).catch(() => null);
    return hit || (await net) || (await c.match('index.html')) || new Response('Offline', { status: 503 });
  })());
});
