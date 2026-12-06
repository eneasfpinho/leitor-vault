const C = 'leitor-vault-v17';
const SHELL = ['./', 'index.html', 'app.js', 'style.css', 'marked.min.js', 'js-yaml.min.js', 'bases.js', 'calendario.js', 'config.js', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'pdf.min.js', 'pdf.worker.min.js'];
self.addEventListener('install', e => { e.waitUntil(caches.open(C).then(c => c.addAll(SHELL.map(u => new Request(u, { cache: 'reload' }))))); self.skipWaiting(); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== C).map(k => caches.delete(k))))); self.clients.claim(); });
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (u.origin !== location.origin || e.request.method !== 'GET') return;
  // Sempre pergunta ao servidor se há versão nova; a cópia guardada só é usada sem internet.
  e.respondWith(fetch(e.request, { cache: 'no-cache' }).then(r => { const cp = r.clone(); caches.open(C).then(c => c.put(e.request, cp)); return r; })
    .catch(() => caches.match(e.request, { ignoreSearch: true })));
});

/* ---------- Atualização em segundo plano ----------
   Com o aplicativo fechado, o navegador acorda este service worker de tempos em tempos
   (Periodic Background Sync). Ele baixa o índice gravado pelo Obsidian do computador
   (.leitor-indice/indice.json.gz) e o guarda no aparelho; ao abrir, o aplicativo já o encontra pronto. */
const AUTH = 'https://login.microsoftonline.com/common/oauth2/v2.0';
const GRAPH = 'https://graph.microsoft.com/v1.0';

function idbOpen() {
  return new Promise((res, rej) => {
    const r = indexedDB.open('leitor-vault', 3);
    r.onupgradeneeded = () => { const db = r.result; for (const s of ['kv', 'img', 'att']) if (!db.objectStoreNames.contains(s)) db.createObjectStore(s); };
    r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
  });
}
async function kvGet(k) { const db = await idbOpen(); return new Promise((res, rej) => { const q = db.transaction('kv').objectStore('kv').get(k); q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error); }); }
async function kvSet(k, v) { const db = await idbOpen(); return new Promise((res, rej) => { const t = db.transaction('kv', 'readwrite'); t.objectStore('kv').put(v, k); t.oncomplete = () => res(); t.onerror = () => rej(t.error); }); }

async function swToken(cfg) {
  const t = await kvGet('tok');
  if (!t) throw new Error('sem login');
  if (t.at && Date.now() < t.exp) return t.at;
  if (!t.rt) throw new Error('sem token de renovação');
  const body = new URLSearchParams({ client_id: cfg.clientId, scope: cfg.scope, grant_type: 'refresh_token', refresh_token: t.rt });
  const r = await fetch(AUTH + '/token', { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body });
  const j = await r.json().catch(() => ({}));
  if (!r.ok || !j.access_token) throw new Error(j.error || ('token ' + r.status));
  const n = { at: j.access_token, rt: j.refresh_token || t.rt, exp: Date.now() + (j.expires_in - 120) * 1000, iat: Date.now() };
  await kvSet('tok', n); // o aplicativo adota este token ao abrir
  return n.at;
}

const sigOf = j => (j.file && j.file.hashes && j.file.hashes.quickXorHash) || ((Date.parse(j.lastModifiedDateTime) || 0) + '|' + (j.size || 0));

async function atualizarIndice() {
  const cfg = await kvGet('sw:cfg');
  if (!cfg || !cfg.vaultId || !cfg.idxId || !cfg.clientId) return;
  const at = await swToken(cfg);
  const r = await fetch(GRAPH + '/me/drive/items/' + encodeURIComponent(cfg.idxId), { headers: { Authorization: 'Bearer ' + at } });
  if (!r.ok) return;
  const j = await r.json();
  const sig = sigOf(j), key = 'idxgz:' + cfg.vaultId;
  const old = await kvGet(key);
  if (old && old.sig === sig) return; // nada mudou no computador desde o último download
  const dl = j['@microsoft.graph.downloadUrl'] || j['@content.downloadUrl'];
  if (!dl) return;
  const b = await fetch(dl);
  if (!b.ok) return;
  await kvSet(key, { sig, buf: await b.arrayBuffer(), t: Date.now(), bg: true });
}

self.addEventListener('periodicsync', e => {
  if (e.tag === 'atualizar-indice') e.waitUntil(atualizarIndice().catch(err => console.warn('atualização em segundo plano', err)));
});
