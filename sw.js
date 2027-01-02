const C = 'leitor-vault-v49';
const SHELL = ['./', 'index.html', 'app.js', 'style.css', 'marked.min.js', 'js-yaml.min.js', 'bases.js', 'calendario.js', 'contabilidade-nucleo.js', 'contabilidade.js', 'config.js', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'fontes/inconsolata-condensada-400.woff2', 'fontes/inconsolata-condensada-700.woff2', 'pdf.min.js', 'pdf.worker.min.js'];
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
   (Periodic Background Sync). Ele atualiza a lista de arquivos do vault e baixa o índice gravado pelo
   Obsidian do computador (.leitor-indice/indice.json.gz); ao abrir, o aplicativo já encontra tudo pronto. */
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

/* Grava a lista de arquivos e as notas alteradas numa única transação, e só se ninguém (o aplicativo,
   por exemplo) tiver gravado outra versão desde a última leitura ou gravação feita aqui. */
async function gravarLista(vaultId, esperado, reg, mud) {
  const db = await idbOpen();
  return new Promise((res, rej) => {
    const t = db.transaction('kv', 'readwrite'), s = t.objectStore('kv'), key = 'ix:' + vaultId;
    let ok = false;
    const q = s.get(key);
    q.onsuccess = () => {
      if (!q.result || q.result.deltaLink !== esperado) return;
      s.put(mud, 'sw:changes:' + vaultId); s.put(reg, key); ok = true;
    };
    t.oncomplete = () => res(ok); t.onerror = t.onabort = () => rej(t.error);
  });
}
const appAberto = async () => (await self.clients.matchAll({ type: 'window', includeUncontrolled: true })).length > 0;

/* Lê no OneDrive as alterações do vault desde a última vez (consulta delta) e atualiza a lista de
   arquivos guardada no aparelho, para que a abertura do aplicativo encontre quase nada a verificar.
   As notas alteradas ficam anotadas em sw:changes, para o aplicativo reanalisá-las ao abrir.
   O ponto da leitura é gravado a cada 5 segundos: se o navegador interromper o trabalho no meio, a
   próxima execução, ou o próprio aplicativo ao abrir, continua dali (mesmo formato de ixDelta). */
const GRAVAR_A_CADA = 5000;
async function atualizarItens(cfg, at) {
  const d = await kvGet('ix:' + cfg.vaultId);
  if (!d || !d.deltaLink || (d.mode && d.mode !== 'delta')) return; // sem consulta delta em andamento: o aplicativo cuida
  const mapa = new Map(d.items.map(t => [t[0], t]));
  const mud = new Map(((await kvGet('sw:changes:' + cfg.vaultId)) || []).map(m => [m[0], m]));
  const base = d.prog ? d.prog.n : 0, total = d.prog ? d.prog.total : d.items.length;
  const vistos = new Set(); // o OneDrive pode repetir o mesmo item em páginas diferentes
  let url = d.deltaLink, gravado = d.deltaLink, ultima = Date.now(), pags = 0;
  const gravar = async (link, fim) => {
    const reg = Object.assign({}, d, { items: [...mapa.values()], deltaLink: link, mode: 'delta', v: 3,
      prog: fim ? null : { n: base + vistos.size, total }, t: fim ? Date.now() : d.t });
    const ok = await gravarLista(cfg.vaultId, gravado, reg, [...mud.values()]);
    if (ok) { gravado = link; ultima = Date.now(); }
    return ok;
  };
  const parar = async () => { if (url !== gravado) await gravar(url, false); };
  while (pags++ < 300) {
    let r, j;
    try {
      r = await fetch(url, { headers: { Authorization: 'Bearer ' + at } });
      if (r.ok) j = await r.json();
    } catch (e) { await parar(); throw e; } // a conexão caiu: guarda o que já foi lido
    if (!r.ok) { // link expirado: o aplicativo resolve quando abrir; nas outras falhas, guarda o que já foi lido
      if (![400, 404, 410].includes(r.status)) await parar();
      return;
    }
    for (const it of j.value || []) {
      if (it.id === cfg.vaultId) continue;
      vistos.add(it.id);
      mud.set(it.id, [it.id, it.deleted ? 1 : 0, !it.folder && /\.md$/i.test(it.name || '') ? 1 : 0]);
      if (it.deleted) { mapa.delete(it.id); continue; }
      mapa.set(it.id, [it.id, it.name, it.parentReference && it.parentReference.id, it.folder ? 1 : 0,
        Date.parse(it.createdDateTime) || 0, Date.parse(it.lastModifiedDateTime) || 0, it.size || 0,
        (it.file && it.file.hashes && it.file.hashes.quickXorHash) || '']);
    }
    if (!j['@odata.nextLink']) {
      if (j['@odata.deltaLink']) await gravar(j['@odata.deltaLink'], true);
      return;
    }
    url = j['@odata.nextLink'];
    if (Date.now() - ultima >= GRAVAR_A_CADA) {
      if (!(await gravar(url, false))) return; // o aplicativo gravou outra versão enquanto isso
      if (await appAberto()) return; // o aplicativo foi aberto: ele continua a leitura
    }
  }
  await parar();
}

async function segundoPlano() {
  // com o aplicativo aberto, quem atualiza é ele
  if (await appAberto()) return;
  const cfg = await kvGet('sw:cfg');
  if (!cfg || !cfg.vaultId || !cfg.clientId) return;
  const at = await swToken(cfg);
  // o índice vem primeiro: é um arquivo só, e a lista pode ser interrompida depois de uma alteração grande
  await atualizarIndice().catch(err => console.warn('índice em segundo plano', err));
  await atualizarItens(cfg, at);
}

self.addEventListener('periodicsync', e => {
  if (e.tag === 'atualizar-indice') e.waitUntil(segundoPlano().catch(err => console.warn('atualização em segundo plano', err)));
});
