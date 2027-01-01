// Amber for iPhone — the same app as on the Mac, running in Safari as a home-screen web app.
// There's no Mac engine to talk to, so this file plays its part: it signs in to your OneDrive,
// answers the app's /api/* requests itself, and hands audio + covers to the service worker (sw.js),
// which streams them straight from OneDrive. Your Mac keeps "Amber App Data" in OneDrive up to date.
import { lookupLyrics } from './lrclib.js';
const BASE = new URL('./', location.href).href;
const FOLDER = 'Amber App Data';
const AUTH = 'https://login.microsoftonline.com/consumers/oauth2/v2.0';
const SCOPES = 'openid offline_access User.Read Files.ReadWrite';
const G = 'https://graph.microsoft.com/v1.0/me/drive/root:/';
const enc = (p) => p.split('/').map(encodeURIComponent).join('/');
const LS = {
  get: (k, d = null) => { try { const v = localStorage.getItem('amber.' + k); return v == null ? d : JSON.parse(v); } catch { return d; } },
  set: (k, v) => localStorage.setItem('amber.' + k, JSON.stringify(v)),
  del: (k) => localStorage.removeItem('amber.' + k),
};
// test mode (localhost only): read from a test copy of the Mac engine instead of OneDrive
const MOCK = /^(localhost|127\.0\.0\.1)$/.test(location.hostname) ? new URLSearchParams(location.search).get('mock') || LS.get('mock') : null;
if (MOCK) LS.set('mock', MOCK);
const clientId = () => MOCK ? 'mock' : (window.AMBER_CONFIG?.clientId || LS.get('clientId') || '').trim();
const $ = (s) => document.querySelector(s);

// ------------------------------------------------------------------ tiny key/value store the service worker can read too
const idb = () => new Promise((ok, no) => { const r = indexedDB.open('amber', 1); r.onupgradeneeded = () => r.result.createObjectStore('kv'); r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); });
async function kvSet(k, v) { const db = await idb(); return new Promise((ok) => { const t = db.transaction('kv', 'readwrite'); t.objectStore('kv').put(v, k); t.oncomplete = ok; t.onerror = ok; }); }
async function kvGet(k) { const db = await idb(); return new Promise((ok) => { const q = db.transaction('kv').objectStore('kv').get(k); q.onsuccess = () => ok(q.result); q.onerror = () => ok(null); }); }

// ------------------------------------------------------------------ Microsoft sign-in (PKCE, no secrets anywhere)
const b64url = (buf) => btoa(String.fromCharCode(...new Uint8Array(buf))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
async function signIn(silent = false) {
  const verifier = b64url(crypto.getRandomValues(new Uint8Array(48)));
  const challenge = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
  const st = b64url(crypto.getRandomValues(new Uint8Array(12)));
  LS.set('pkce', { verifier, state: st, silent });
  const q = new URLSearchParams({ client_id: clientId(), response_type: 'code', redirect_uri: BASE, scope: SCOPES, code_challenge: challenge, code_challenge_method: 'S256', state: st, response_mode: 'query' });
  if (silent) q.set('prompt', 'none');
  const hint = LS.get('who'); if (hint) q.set('login_hint', hint);
  location.href = `${AUTH}/authorize?${q}`;
}
// the streaming worker renews the sign-in itself with this, because a locked iPhone freezes this page
const saveAuth = (rt) => rt ? kvSet('auth', { rt, cid: clientId(), url: `${AUTH}/token`, scope: SCOPES }) : null;
async function tokenCall(params) {
  const r = await fetch(`${AUTH}/token`, { signal: AbortSignal.timeout(20000), method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body: new URLSearchParams({ client_id: clientId(), scope: SCOPES, ...params }) });
  const j = await r.json();
  if (!r.ok) throw Object.assign(new Error(j.error_description || j.error || 'sign-in failed'), { code: j.error });
  const tok = { access: j.access_token, exp: Date.now() + (j.expires_in - 120) * 1000, refresh: j.refresh_token || LS.get('tok')?.refresh };
  LS.set('tok', tok); await kvSet('token', { access: tok.access, exp: tok.exp }); await saveAuth(tok.refresh);
  return tok;
}
async function finishRedirect() {
  const q = new URLSearchParams(location.search);
  if (!q.has('code') && !q.has('error')) return null;
  const pk = LS.get('pkce'); LS.del('pkce');
  history.replaceState(null, '', BASE + location.hash);
  if (q.has('error')) return { error: q.get('error'), silent: pk?.silent };
  if (!pk || pk.state !== q.get('state')) return { error: 'state_mismatch' };
  await tokenCall({ grant_type: 'authorization_code', code: q.get('code'), redirect_uri: BASE, code_verifier: pk.verifier });
  return { ok: true };
}
let refreshing = null;
async function token() {
  { const t0 = LS.get('tok'); if (!(t0?.access && t0.exp > Date.now())) { const k = await kvGet('token'), a = await kvGet('auth'); if (k?.access && k.exp > Date.now()) { LS.set('tok', { ...t0, access: k.access, exp: k.exp, refresh: a?.rt || t0?.refresh }); return k.access; } } }
  if (MOCK) return 'mock';
  const t = LS.get('tok');
  if (t?.access && t.exp > Date.now()) return t.access;
  if (!t?.refresh || !navigator.onLine) return t?.access || null;
  refreshing ||= tokenCall({ grant_type: 'refresh_token', refresh_token: t.refresh }).catch((e) => { if (e.code === 'invalid_grant') LS.set('tok', { ...t, refresh: null }); return null; }).finally(() => { refreshing = null; });
  return (await refreshing)?.access || null;
}

// ------------------------------------------------------------------ OneDrive (Graph)
async function graph(path, opts = {}) {
  const tk = await token(); if (!tk) throw new Error('signed-out');
  const r = await fetch(path.startsWith('http') ? path : 'https://graph.microsoft.com/v1.0' + path, { signal: opts.body ? AbortSignal.timeout(60000) : AbortSignal.timeout(20000), ...opts, headers: { Authorization: 'Bearer ' + tk, ...(opts.headers || {}) } });
  return r;
}
async function meta(name) {
  if (MOCK) return { etag: String(Date.now()), size: 0, url: `${MOCK}/api/phone/dev/${name}` };
  const r = await graph(`/me/drive/root:/${enc(FOLDER + '/' + name)}?select=eTag,size,@microsoft.graph.downloadUrl`);
  if (r.status === 404) return null;
  if (!r.ok) throw new Error(`OneDrive said ${r.status}`);
  const j = await r.json(); return { etag: j.eTag, size: j.size, url: j['@microsoft.graph.downloadUrl'] };
}
// Lock-screen / Control Center artwork. iOS fetches it itself, outside the app's background
// worker, so it needs a real link it can download: the cover's own (temporary) OneDrive link,
// plus a copy of the picture embedded in the data as a fallback.
const artLinks = new Map();
window.AmberArtFor = async (albumId) => {
  const hit = artLinks.get(albumId);
  if (hit && hit.exp > Date.now()) return hit.list;
  const list = [];
  try {
    const m = MOCK ? { url: `${MOCK}/api/phone/dev/file?p=${encodeURIComponent('art/' + albumId + '.jpg')}` } : await meta('art/' + albumId + '.jpg');
    if (m?.url) list.push({ src: m.url, sizes: '600x600', type: 'image/jpeg' });
  } catch {}
  try {
    const blob = await (await fetch(`art/${albumId}.jpg`)).blob();   // via the worker's cache: works offline too
    if (blob.size) list.push({ src: await new Promise((ok) => { const fr = new FileReader(); fr.onload = () => ok(fr.result); fr.readAsDataURL(blob); }), sizes: '600x600', type: 'image/jpeg' });
  } catch {}
  artLinks.set(albumId, { list, exp: Date.now() + 45 * 60e3 });   // OneDrive links last about an hour
  return list;
};
const gunzipJSON = async (blob) => new Response(blob.stream().pipeThrough(new DecompressionStream('gzip'))).json();

// files from "Amber App Data", kept in Cache Storage so the app opens offline
async function fetchData(name, onProgress) {
  const cache = await caches.open('amber-data');
  const key = BASE + '__data/' + name;
  const have = await cache.match(key);
  const fresh = async (onProgress) => {
    const m = await meta(name); if (!m) return null;
    const cur = await cache.match(key);
    if (cur && cur.headers.get('x-etag') === m.etag) return null;
    let blob;
    for (let attempt = 1; ; attempt++) {
      const ac = new AbortController(); let stall = setTimeout(() => ac.abort(), 20000);
      try {
        const r = await fetch(m.url, { signal: ac.signal, cache: 'no-store' });
        if (!r.ok) throw new Error(`download ${name}: ${r.status}`);
        if (r.body) {
          const rd = r.body.getReader(); const parts = []; let got = 0;
          for (;;) {
            const { done, value } = await rd.read(); if (done) break;
            parts.push(value); got += value.length;
            clearTimeout(stall); stall = setTimeout(() => ac.abort(), 20000);   // still moving: keep waiting
            if (onProgress && m.size) onProgress(Math.min(1, got / m.size));
          }
          blob = new Blob(parts);
        } else blob = await r.blob();
        clearTimeout(stall);
        break;
      } catch (e) {
        clearTimeout(stall);
        if (attempt >= 3) throw new Error(e.name === 'AbortError' || e.name === 'TimeoutError' ? 'the download from OneDrive stalled' : e.message);
        if (onProgress) onProgress(0);
        await new Promise((ok) => setTimeout(ok, 1500 * attempt));
      }
    }
    await cache.put(key, new Response(blob, { headers: { 'x-etag': m.etag } }));
    return blob;
  };
  // background refreshes never show progress: only the very first download has a loading screen
  const refresh = () => fresh(null);
  if (have) return { blob: await have.blob(), refresh };
  const blob = await fresh(onProgress); return { blob, refresh };
}

// ------------------------------------------------------------------ library + state
let LIB = null, libStats = null, pathOf = new Map(), notHere = [], libRev = 0;
function useLibrary(data) {
  const p = new Map(); for (const t of data.tracks) { if (t.op) p.set(t.i, t.op); }
  pathOf = p;
  notHere = data.tracks.filter((t) => t.x).map((t) => t.i);
  libStats = { ...(data.stats || {}), scannedAt: data.scannedAt, rev: ++libRev };
  LIB = JSON.stringify(data);
}
const LOCAL_KEYS = ['recent', 'settings', 'session', 'positions', 'recentSearches', 'mixCache', 'mixGen', 'pins'];
const SHARED_KEYS = ['likes', 'playlists', 'plays', 'lastPlayed', 'hidden', 'skips'];
const DEFAULTS = { likes: [], playlists: [], plays: {}, lastPlayed: {}, recent: [], pins: [], history: [], hidden: [], positions: {}, mixCache: null, settings: { crossfade: 0, shuffleMode: 'fresh' }, session: null };
let mac = {};       // the Mac's published state
let view = {};      // what the app currently holds (to work out what you changed)
let pending = LS.get('pending', { seq: 0, batches: [], cur: [] });
const local = LS.get('local', {});

function applyOps(s, ops) {
  for (const [k, a, b, c] of ops) {
    if (k === 'like') { if (!s.likes.includes(a)) s.likes.push(a); }
    else if (k === 'unlike') s.likes = s.likes.filter((x) => x !== a);
    else if (k === 'pl') { const i = s.playlists.findIndex((p) => p.id === a.id); if (i >= 0) s.playlists[i] = a; else s.playlists.push(a); }
    else if (k === 'pldel') s.playlists = s.playlists.filter((p) => p.id !== a);
    else if (k === 'play') { s.plays[a] = (s.plays[a] || 0) + (b || 1); if (c) s.lastPlayed[a] = Math.max(s.lastPlayed[a] || 0, c); }
    else if (k === 'hide') { if (!s.hidden.includes(a)) s.hidden.push(a); }
    else if (k === 'unhide') s.hidden = s.hidden.filter((x) => x !== a);
    else if (k === 'hist') s.history.push(a);
    else if (k === 'skip') { const o = (s.skips ||= {})[a] || [0, 0]; s.skips[a] = [Math.max(o[0], b || 1), Math.max(o[1], c || 0)]; }
  }
}
function mergedState() {
  const s = structuredClone({ ...DEFAULTS, ...mac, ...local });
  for (const k of SHARED_KEYS) s[k] ||= structuredClone(DEFAULTS[k]);
  s.history ||= [];
  for (const b of pending.batches) applyOps(s, b.ops);
  applyOps(s, pending.cur);
  s.settings = { ...DEFAULTS.settings, ...(local.settings || {}) };
  return s;
}
function diff(k, nv) {
  const ov = view[k], ops = [];
  if (k === 'likes' || k === 'hidden') {
    const o = new Set(ov || []), n = new Set(nv || []);
    for (const id of n) if (!o.has(id)) ops.push([k === 'likes' ? 'like' : 'hide', id]);
    for (const id of o) if (!n.has(id)) ops.push([k === 'likes' ? 'unlike' : 'unhide', id]);
  } else if (k === 'playlists') {
    const o = new Map((ov || []).map((p) => [p.id, JSON.stringify(p)]));
    for (const p of nv || []) if (o.get(p.id) !== JSON.stringify(p)) ops.push(['pl', p]);
    const n = new Set((nv || []).map((p) => p.id));
    for (const id of o.keys()) if (!n.has(id)) ops.push(['pldel', id]);
  } else if (k === 'skips') {
    for (const [id, v] of Object.entries(nv || {})) { const o = (ov || {})[id]; if (!o || v[0] > o[0]) ops.push(['skip', id, v[0], v[1]]); }
  } else if (k === 'plays') {
    for (const [id, n] of Object.entries(nv || {})) { const d = n - ((ov || {})[id] || 0); if (d > 0) ops.push(['play', id, d, nv && view.lastPlayedNext?.[id]]); }
  }
  return ops;
}
let upT = null, lastSessSig = '';
function queueOps(ops) {
  if (!ops.length) return;
  pending.cur.push(...ops); LS.set('pending', pending);
  clearTimeout(upT); upT = setTimeout(uploadPending, 1500);
}
async function uploadPending() {
  if (!navigator.onLine) { clearTimeout(upT); upT = setTimeout(uploadPending, 60000); return; }
  if (pending.cur.length) { pending.batches.push({ seq: ++pending.seq, ops: pending.cur }); pending.cur = []; LS.set('pending', pending); }
  if (!pending.batches.length) return;
  try {
    const payload = JSON.stringify({ at: Date.now(), batches: pending.batches });
    const r = MOCK ? await fetch(`${MOCK}/api/phone/dev/changes`, { method: 'PUT', body: payload })
      : await graph(`/me/drive/root:/${enc(FOLDER + '/phone-changes.json')}:/content`, { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: payload });
    if (!r.ok) throw new Error(r.status);
    LS.set('lastUpload', Date.now());
  } catch { clearTimeout(upT); upT = setTimeout(uploadPending, 60000); }
}

async function loadMacState(blob) {
  if (!blob) return;
  mac = await gunzipJSON(blob);
  const ack = mac.phoneAck || 0;
  const before = pending.batches.length;
  pending.batches = pending.batches.filter((b) => b.seq > ack);
  if (pending.seq < ack) pending.seq = ack;
  if (pending.batches.length !== before) LS.set('pending', pending);
}

async function handleApi(url, init) {
  const p = new URL(url, location.href).pathname.replace(/^.*\/api\//, '/api/');
  const method = (init?.method || 'GET').toUpperCase();
  const body = init?.body ? JSON.parse(init.body) : null;
  const J = (o) => new Response(JSON.stringify(o), { headers: { 'Content-Type': 'application/json' } });
  if (p === '/api/library') return LIB ? new Response(LIB, { headers: { 'Content-Type': 'application/json' } }) : J({ empty: true });
  if (p === '/api/state' && method === 'GET') { const s = mergedState(); view = structuredClone(s); return J(s); }
  if (p === '/api/state' && method === 'PUT') {
    const ops = [];
    if (body.lastPlayed) view.lastPlayedNext = body.lastPlayed;
    for (const k of ['likes', 'playlists', 'plays', 'hidden', 'skips']) if (k in body) { ops.push(...diff(k, body[k])); view[k] = structuredClone(body[k]); }
    // what's playing, so the Mac can offer to pick it up — sent when the song changes or you pause/play
    const ss = body.session;
    if (ss?.current) {
      const sig = ss.current + (ss.playing ? 1 : 0);
      if (sig !== lastSessSig) {
        lastSessSig = sig;
        const order = ss.order || ss.seq || [], i = Math.max(0, order.indexOf(ss.current));
        // only the newest "now playing" matters: drop any older one that hasn't been sent yet
        pending.cur = pending.cur.filter((o) => o[0] !== 'session');
        for (const b of pending.batches) b.ops = b.ops.filter((o) => o[0] !== 'session');
        pending.batches = pending.batches.filter((b) => b.ops.length);
        const seq = ss.seq || order, at = Math.max(0, seq.indexOf(ss.current));
        ops.push(['session', { current: ss.current, time: ss.time || 0, playing: !!ss.playing, ctx: ss.ctx, seq: seq.slice(at, at + 60), up: (ss.up || []).slice(0, 30), shuffle: !!ss.shuffle, at: Date.now() }]);
      }
    }
    if ('lastPlayed' in body) view.lastPlayed = body.lastPlayed;
    for (const row of body.historyAppend || []) ops.push(['hist', row]);
    let lc = false; for (const k of LOCAL_KEYS) if (k in body) { local[k] = body[k]; lc = true; }
    if (lc) LS.set('local', local);
    queueOps(ops);
    return J({ ok: true });
  }
  if (p === '/api/status') return J(status());
  if (p.startsWith('/api/lyrics/')) {   // lyrics come straight from LRCLIB and are kept on the phone
    const u = new URL(url, location.href), id = p.split('/').pop(), key = BASE + 'lyrics/' + id;
    const c = await caches.open('amber-lyrics');
    const hit = await c.match(key);
    let old = null;
    // word-by-word timing from the Mac's AI is final; anything else is looked at again now and then,
    // so an AI-timed version shows up here once the Mac has made it
    if (hit) { old = await hit.json(); if (old.ai || (old.none && Date.now() - old.at < 14 * 864e5) || Date.now() - (old.checked || old.at) < (old.aligned || old.plain ? 3 * 3600e3 : 6 * 3600e3)) return J(old); }
    // the Mac lines lyrics up with your own recording and shares them in OneDrive — use those when there
    try {
      const m = await meta('lyrics/' + id + '.json');
      if (m) {
        const j = await (await fetch(m.url, { signal: AbortSignal.timeout(10000) })).json();
        if (j && (j.synced || j.plain || j.none || j.instrumental)) { j.checked = Date.now(); await c.put(key, new Response(JSON.stringify(j))); return J(j); }
      }
    } catch {}
    if (old) { old.checked = Date.now(); await c.put(key, new Response(JSON.stringify(old))); return J(old); }
    try {
      const r = { ...(await lookupLyrics({ a: u.searchParams.get('a'), t: u.searchParams.get('t'), d: +u.searchParams.get('d') || 0 })), at: Date.now() };
      await c.put(key, new Response(JSON.stringify(r)));
      return J(r);
    } catch { return J({ none: true, offline: true }); }
  }
  if (p === '/api/available') {
    if (navigator.onLine) return J({ all: true, except: notHere });
    return J({ all: false, ids: [...downloaded] });
  }
  if (p === '/api/pin') { setPins(body.ids, body.pinned); return J({ ok: true }); }
  if (p === '/api/pins') { const pins = local.pins || []; return J({ pins, done: pins.filter((i) => downloaded.has(i)), queued: dlQueue.slice(), active: dlActive }); }
  if (p === '/api/prefetch') { warm(body?.ids || []); return J({ ok: true }); }
  if (p === '/api/genres') return J({ running: false, done: 0, total: 0, finishedAt: 0, enabled: true, rows: [], counts: {} });
  return J({ ok: true });
}
function status() {
  const on = navigator.onLine;
  return { ssd: false, phone: true, mode: on ? 'cloud' : 'offline', cloud: { installed: true, connected: true, online: on, account: LS.get('who') || '' },
    scan: { phase: 'done' }, library: libStats, stateRev: 0,
    downloads: { queued: dlQueue.length, active: dlActive, failed: 0, pinned: (local.pins || []).length },
    cache: { bytes: 0, pinnedBytes: dlBytes, budget: 0 } };
}

// ------------------------------------------------------------------ downloads (kept in Cache Storage, played by the service worker)
let downloaded = new Set(), dlQueue = [], dlActive = 0, dlBytes = 0;
async function scanDownloads() {
  const c = await caches.open('amber-audio');
  downloaded = new Set((await c.keys()).map((r) => r.url.split('/').pop()));
}
function setPins(ids, on) {
  const pins = new Set(local.pins || []);
  for (const id of ids) on ? pins.add(id) : pins.delete(id);
  local.pins = [...pins]; LS.set('local', local);
  if (on) { for (const id of ids) if (!downloaded.has(id) && !dlQueue.includes(id)) dlQueue.push(id); pumpDownloads(); }
  else caches.open('amber-audio').then((c) => Promise.all(ids.map((id) => c.delete(BASE + 'audio/' + id).then(() => downloaded.delete(id)))));
}
const dlTries = new Map();
async function pumpDownloads() {
  while (dlActive < 2 && dlQueue.length && navigator.onLine) {
    const id = dlQueue.shift(); dlActive++;
    (async () => {
      try {
        const op = pathOf.get(id); if (!op) return;
        const url = MOCK ? `${MOCK}/api/phone/dev/file?p=${encodeURIComponent(op)}` : (await (await graph(`/me/drive/root:/${enc(op)}?select=@microsoft.graph.downloadUrl`)).json())['@microsoft.graph.downloadUrl'];
        const a = await fetch(url); if (!a.ok) throw new Error(a.status);
        const blob = await a.blob();
        await (await caches.open('amber-audio')).put(BASE + 'audio/' + id, new Response(blob, { headers: { 'Content-Type': 'audio/mpeg', 'Content-Length': String(blob.size) } }));
        downloaded.add(id); dlBytes += blob.size;
      } catch { dlTries.set(id, (dlTries.get(id) || 0) + 1); if (dlTries.get(id) < 3) setTimeout(() => { if (!downloaded.has(id) && !dlQueue.includes(id)) { dlQueue.push(id); pumpDownloads(); } }, 30000 * dlTries.get(id)); }
      finally { dlActive--; pumpDownloads(); }
    })();
  }
}
function warm(ids) {
  const items = ids.map((id) => ({ id, op: pathOf.get(id) })).filter((x) => x.op && !downloaded.has(x.id));
  if (items.length) navigator.serviceWorker?.controller?.postMessage({ type: 'resolve', items });
}

// ------------------------------------------------------------------ screens shown before the app
function screen(html) { let el = $('#phone-gate'); if (!el) { el = document.createElement('div'); el.id = 'phone-gate'; document.body.appendChild(el); } el.innerHTML = `<div class="pg-in"><div class="pg-logo"></div>${html}</div>`; return el; }
function setupScreen(msg = '') {
  const el = screen(`<h1>Amber</h1><p>Your music, from your own OneDrive.</p>
    ${clientId() ? `<button class="pg-btn" id="pg-signin">Sign in with Microsoft</button>` : `<p class="pg-small">Paste the <b>Application (client) ID</b> from your Microsoft app registration:</p><input id="pg-cid" placeholder="00000000-0000-0000-0000-000000000000" autocapitalize="off" autocomplete="off" spellcheck="false"><button class="pg-btn" id="pg-save">Continue</button>`}
    ${msg ? `<p class="pg-err">${msg}</p>` : ''}
    <p class="pg-small">Amber only reads your music and the “${FOLDER}” folder your Mac keeps up to date. Nothing leaves your OneDrive.</p>`);
  el.querySelector('#pg-signin')?.addEventListener('click', () => signIn(false));
  el.querySelector('#pg-save')?.addEventListener('click', () => { const v = el.querySelector('#pg-cid').value.trim(); if (/^[0-9a-f-]{36}$/i.test(v)) { LS.set('clientId', v); setupScreen(); } else el.querySelector('#pg-cid').style.borderColor = '#ff6b6b'; });
}
let slowT = null;
function loadingScreen(text, pct) {
  // if it's taking far too long, offer a way out instead of a spinner forever
  clearTimeout(slowT);
  slowT = setTimeout(() => { const g = $('#phone-gate .pg-in'); if (g && !$('#pg-retry')) g.insertAdjacentHTML('beforeend', '<p class="pg-small">This is taking longer than usual — your connection may be slow.</p><button class="pg-btn" id="pg-retry" onclick="location.reload()">Try again</button>'); }, 30000); screen(`<h1>Amber</h1><p>${text}</p>${pct != null ? `<div class="pg-bar"><i style="width:${Math.round(pct * 100)}%"></i></div>` : '<div class="pg-spin"></div>'}`); }

// ------------------------------------------------------------------ phone settings page
window.AmberPhone = {
  settings() {
    const t = LS.get('tok');
    const lastUp = LS.get('lastUpload');
    const unsynced = pending.cur.length + pending.batches.reduce((n, b) => n + b.ops.length, 0);
    const mb = (b) => (b / 1e6).toFixed(0) + ' MB';
    return `<div class="bg-wash"></div><div class="page-top pad"><h1 class="h1">Settings</h1>
      <section class="set-card"><h3>OneDrive</h3><p>${t ? `Signed in${LS.get('who') ? ' as ' + LS.get('who') : ''}.` : 'Not signed in.'} Songs stream straight from your OneDrive, the original files, untouched.</p>
        <div class="set-row"><button class="pill-btn" data-phone-signout>Sign out</button></div></section>
      <section class="set-card"><h3>Sync with your Mac</h3><p>Likes, playlists and plays go to your Mac through OneDrive. Your Mac picks them up within a couple of minutes while Amber is open there.</p>
        <p>${unsynced ? `${unsynced} change${unsynced === 1 ? '' : 's'} waiting for your Mac` : 'Everything is in sync'}${lastUp ? ` · last sent ${new Date(lastUp).toLocaleString()}` : ''}.</p>
        <p>Library from your Mac: ${libStats?.scannedAt ? new Date(libStats.scannedAt).toLocaleString() : '—'}</p>
        <div class="set-row"><button class="pill-btn" data-phone-refresh>Check for updates now</button></div></section>
      <section class="set-card"><h3>Downloads</h3><p>${downloaded.size} song${downloaded.size === 1 ? '' : 's'} saved on this phone${dlBytes ? ` (${mb(dlBytes)})` : ''}. iPhone can clear these if you don’t open Amber for a few weeks.</p>
        <div class="set-row"><a class="pill-btn" href="#/downloads">See downloads</a></div></section>
    </div>`;
  },
};
document.addEventListener('click', async (e) => {
  // tapping anywhere on the mini player (not its buttons) opens Now Playing
  const np = e.target.closest('body.phone #player .np');
  if (np && !e.target.closest('button') && !e.target.closest('[data-fullplayer]')) { e.preventDefault(); np.querySelector('[data-fullplayer]')?.click(); return; }
  if (e.target.closest('[data-phone-signout]')) { LS.del('tok'); await kvSet('token', null); await kvSet('auth', null); location.reload(); }
  if (e.target.closest('[data-phone-refresh]')) { await uploadPending(); await checkUpdates(true); }
});

// ------------------------------------------------------------------ keep in step with the Mac
let refreshers = {};
async function checkUpdates(announce = false) {
  if (!navigator.onLine) return;
  try {
    const st = await refreshers.state?.();
    if (st) {
      await loadMacState(st);
      const store = await import('./store.js');
      const s = mergedState();
      const changed = SHARED_KEYS.filter((k) => JSON.stringify(store.S.state[k]) !== JSON.stringify(s[k]));
      for (const k of SHARED_KEYS) { store.S.state[k] = s[k]; view[k] = structuredClone(s[k]); }
      store.S.state.macSession = mac.macSession || null;
      store.S.likes = new Set(s.likes); store.S.hidden = new Set(s.hidden);
      if (changed.includes('likes')) store.emit('likes');
      if (changed.includes('playlists')) store.emit('playlists');
      if (changed.includes('hidden')) store.emit('hidden');
      store.emit('handoff');
    }
    const lib = await refreshers.library?.();
    if (lib) { useLibrary(await gunzipJSON(lib)); } // the app notices within a few seconds and refreshes in place
    else if (announce) { const ui = await import('./ui.js'); ui.toast?.(st ? 'Synced with your Mac' : 'Already up to date'); }
  } catch (e) {
    const ui = await import('./ui.js');
    if (e?.message === 'signed-out') ui.toast?.('Your Microsoft sign-in ran out — go to Settings and tap Sign out, then sign in again', 'offline');
    else if (announce) ui.toast?.('Couldn’t reach OneDrive — check your connection and try again', 'offline');
  }
}

// ------------------------------------------------------------------ start
(async () => {
  document.body.classList.add('phone');
  // iPhone home-screen apps lay the page out one status-bar-height short of the real screen, which
  // leaves a strip under the tab bar. Measure the actual screen and fill all of it.
  const fitScreen = () => {
    const portrait = innerHeight >= innerWidth;
    const sc = window.screen;   // (this file has its own function called screen)
    const full = portrait ? Math.max(sc.height, sc.width) : Math.min(sc.height, sc.width);
    const gap = full - innerHeight;
    const fix = navigator.standalone && gap > 0 && gap < 90;
    document.documentElement.style.setProperty('--app-h', fix ? full + 'px' : '100%');
    document.documentElement.style.setProperty('--app-gap', fix ? gap + 'px' : '0px');
  };
  fitScreen(); addEventListener('resize', fitScreen); addEventListener('orientationchange', () => setTimeout(fitScreen, 300));
  if (!('serviceWorker' in navigator)) return setupScreen('This browser can’t run Amber. On iPhone, open it in Safari and use Share → Add to Home Screen.');
  {
    // Updates: iPhone home-screen apps usually resume instead of relaunching, so look for a new
    // version whenever Amber comes back to the front, and switch to it as soon as that won't cut the music.
    const hadWorker = !!navigator.serviceWorker.controller, t0 = Date.now();
    let updatePending = false;
    const applyUpdate = async () => { const pl = await import('./player.js').catch(() => null); if (!pl?.P?.playing) location.reload(); };
    navigator.serviceWorker.addEventListener('controllerchange', () => { if (!hadWorker) return; updatePending = true; if (Date.now() - t0 < 5000) location.reload(); else applyUpdate(); });
    document.addEventListener('visibilitychange', async () => {
      if (document.visibilityState !== 'visible') return;
      if (updatePending) return applyUpdate();
      (await navigator.serviceWorker.getRegistration())?.update().catch(() => {});
    });
    try { const reg = await navigator.serviceWorker.register('sw.js', { scope: './', updateViaCache: 'none' }); if (hadWorker) reg.update().catch(() => {}); }
    catch (e) { return setupScreen(`Amber couldn’t start its player (${e.message}). Try reopening it from your home screen.`); }
    if (!navigator.serviceWorker.controller) await new Promise((ok) => { navigator.serviceWorker.addEventListener('controllerchange', ok, { once: true }); setTimeout(ok, 3000); });
    navigator.serviceWorker.addEventListener('message', async (e) => {
      if (e.data?.type === 'need-token') e.source?.postMessage({ type: 'token', id: e.data.id, token: await token() });
    });
  }
  try {
    const r = await finishRedirect();
    if (r?.error && !(r.silent && LS.get('tok')?.access)) return setupScreen(r.silent ? '' : `Sign-in didn’t finish (${r.error}).`);
  } catch (e) { return setupScreen(e.message); }
  if (!clientId()) return setupScreen();
  let tk = await token();
  if (!tk && navigator.onLine) {
    // the sign-in lasts a day on the web; after that a quick bounce through Microsoft renews it (no typing if you're still signed in there)
    if (LS.get('tok')) return signIn(true);
    return setupScreen();
  }
  if (MOCK) await kvSet('mock', MOCK);
  if (!LS.get('who') && tk && !MOCK) graph('/me?$select=userPrincipalName,mail').then((r) => r.json()).then((j) => j.userPrincipalName && LS.set('who', j.userPrincipalName)).catch(() => {});
  await kvSet('token', { access: tk, exp: LS.get('tok')?.exp || 0 }); await saveAuth(LS.get('tok')?.refresh);

  try {
    loadingScreen('Opening your library…');
    const lib = await fetchData('library.json.gz', (p) => loadingScreen('Downloading your library — first time only', p));
    if (!lib.blob) return setupScreen(`Couldn’t find your library in OneDrive yet. Open Amber on your Mac (with OneDrive connected) and wait a minute while it publishes “${FOLDER}”.`);
    useLibrary(await gunzipJSON(lib.blob));
    refreshers.library = lib.refresh;
    const st = await fetchData('state.json.gz').catch(() => ({ blob: null, refresh: () => fetchData('state.json.gz').then((x) => x.blob).catch(() => null) }));
    await loadMacState(st.blob);
    refreshers.state = st.refresh;
  } catch (e) {
    if (e.message === 'signed-out') return setupScreen();
    return setupScreen(`Couldn’t open your library: ${e.message}`);
  }
  await scanDownloads();

  window.AmberSrc = (id) => `audio/${id}?o=${encodeURIComponent(pathOf.get(id) || '')}`;
  const realFetch = window.fetch.bind(window);
  window.fetch = (input, init) => {
    const u = typeof input === 'string' ? input : input.url;
    if (/^\/api\//.test(u) || u.startsWith(location.origin + '/api/')) return handleApi(u, init);
    return realFetch(input, init);
  };
  $('#phone-gate')?.remove();
  await import('./app.js');
  await import('./touch.js');
  if (location.hash === '' || location.hash === '#/') location.hash = '/home';
  pumpDownloads();
  for (const id of local.pins || []) if (!downloaded.has(id) && !dlQueue.includes(id)) dlQueue.push(id);
  pumpDownloads();
  uploadPending();
  setTimeout(() => checkUpdates(), 4000);
  setInterval(() => { if (document.visibilityState === 'visible') checkUpdates(); }, 15000); // pick up changes from the Mac within ~15 s
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') checkUpdates(); else uploadPending(); });
  addEventListener('online', () => { uploadPending(); pumpDownloads(); });
})();
