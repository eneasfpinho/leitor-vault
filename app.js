'use strict';
/* Leitor do Vault: lê notas Markdown de um vault do Obsidian guardado no OneDrive. */

const AUTH = 'https://login.microsoftonline.com/common/oauth2/v2.0';
const GRAPH = 'https://graph.microsoft.com/v1.0';
const scopes = () => (localStorage.getItem('vl_canWrite') === 'true' ? 'Files.ReadWrite' : 'Files.Read') + ' offline_access';
const REDIRECT = location.origin + location.pathname;
const IMG = /\.(png|jpe?g|gif|webp|svg|bmp|avif)$/i;
const AUD = /\.(mp3|m4a|ogg|oga|wav|flac|webm|3gp)$/i;
const VID = /\.(mp4|mov|m4v|ogv)$/i;
const OFFICE = /\.(docx?|xlsx?|pptx?|odt|ods|odp)$/i;
const $ = s => document.querySelector(s);
const sleep = ms => new Promise(r => setTimeout(r, ms));
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fold = s => String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
const norm = s => String(s).normalize('NFC').toLowerCase();

const LS = {
  get(k, d = null) { try { const v = localStorage.getItem('vl_' + k); return v === null ? d : JSON.parse(v); } catch { return d; } },
  set(k, v) { try { localStorage.setItem('vl_' + k, JSON.stringify(v)); } catch { } },
  del(k) { try { localStorage.removeItem('vl_' + k); } catch { } }
};
const clientId = () => (window.LEITOR_CLIENT_ID || '').trim() || LS.get('clientId', '');

class Redirecting extends Error { }

/* ---------- Autenticação (OAuth 2.0 com PKCE, sem bibliotecas) ---------- */
function b64url(bytes) { let s = ''; bytes.forEach(b => s += String.fromCharCode(b)); return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''); }
function randStr(n) { const a = new Uint8Array(n); crypto.getRandomValues(a); return b64url(a); }

async function login() {
  if (!clientId()) { location.hash = '#/config'; throw new Redirecting(); }
  const verifier = randStr(64), state = randStr(16);
  const digest = new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
  LS.set('pkce', { verifier, state, hash: location.hash, write: LS.get('canWrite', false) });
  const p = new URLSearchParams({
    client_id: clientId(), response_type: 'code', redirect_uri: REDIRECT, response_mode: 'query',
    scope: scopes(), code_challenge: b64url(digest), code_challenge_method: 'S256', state
  });
  location.assign(AUTH + '/authorize?' + p);
  throw new Redirecting();
}

async function handleRedirect() {
  const q = new URLSearchParams(location.search);
  if (!q.has('code') && !q.has('error')) return;
  const pk = LS.get('pkce'); LS.del('pkce');
  history.replaceState(null, '', REDIRECT + ((pk && pk.hash) || ''));
  if (q.has('error') && pk && pk.write) LS.set('canWrite', false);
  if (q.has('error')) throw new Error('Login recusado: ' + (q.get('error_description') || q.get('error')));
  if (!pk || pk.state !== q.get('state')) throw new Error('O login não pôde ser confirmado. Toque em Entrar novamente.');
  await tokenRequest({ grant_type: 'authorization_code', code: q.get('code'), redirect_uri: REDIRECT, code_verifier: pk.verifier });
}

async function tokenRequest(params) {
  const body = new URLSearchParams({ client_id: clientId(), scope: scopes(), ...params });
  const r = await fetch(AUTH + '/token', { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body });
  const j = await r.json().catch(() => ({}));
  if (!r.ok) { const e = new Error(j.error_description || j.error || ('Erro ' + r.status + ' ao obter o token')); e.oauth = true; throw e; }
  const old = LS.get('tok') || {};
  const t = { at: j.access_token, rt: j.refresh_token || old.rt, exp: Date.now() + (j.expires_in - 120) * 1000, iat: Date.now() };
  LS.set('tok', t);
  idb.set('tok', t).catch(() => { }); // cópia para a atualização em segundo plano (service worker)
}
function tokDel() { LS.del('tok'); idb.del('tok').catch(() => { }); }
// Se o service worker renovou o token em segundo plano, passa a usar o mais novo.
async function tokAdopt() {
  try {
    const i = await idb.get('tok'), l = LS.get('tok');
    if (i && i.rt && l && (i.iat || 0) > (l.iat || 0)) LS.set('tok', i);
    else if (l && l.rt && (!i || (l.iat || 0) > (i.iat || 0))) idb.set('tok', l).catch(() => { });
  } catch { }
}

let refreshing = null;
async function token() {
  const t = LS.get('tok');
  if (t && t.at && Date.now() < t.exp) return t.at;
  if (t && t.rt) {
    try {
      if (!refreshing) refreshing = tokenRequest({ grant_type: 'refresh_token', refresh_token: t.rt }).finally(() => { refreshing = null; });
      await refreshing;
      return LS.get('tok').at;
    } catch (e) {
      console.warn('Falha ao renovar token', e);
      if (!e.oauth) { const x = new Error('Sem conexão com a internet.'); x.offline = true; throw x; }
    }
  }
  tokDel();
  return login();
}
const loggedIn = () => !!(LS.get('tok') || {}).rt || !!(LS.get('tok') || {}).at;

/* ---------- Microsoft Graph ---------- */
async function g(path, opt = {}) {
  const url = path.startsWith('http') ? path : GRAPH + path;
  for (let i = 0; i < 5; i++) {
    let r;
    try { r = await fetch(url, { headers: { Authorization: 'Bearer ' + await token() } }); }
    catch (e) {
      if (e instanceof Redirecting || e.offline) throw e;
      if (i < 2 && navigator.onLine) { await sleep(1000); continue; }
      const x = new Error('Sem conexão com o OneDrive.'); x.offline = true; throw x;
    }
    if (r.status === 401 && i === 0) { const t = LS.get('tok'); if (t) { t.exp = 0; LS.set('tok', t); } continue; }
    if (r.status === 429 || r.status === 503 || r.status === 504) { await sleep((+r.headers.get('Retry-After') || 2 + i * 2) * 1000); continue; }
    if (!r.ok) {
      let m = 'Erro ' + r.status;
      try { const j = await r.json(); m = (j.error && (j.error.message || j.error.code)) || m; } catch { }
      const e = new Error(m); e.status = r.status; throw e;
    }
    return opt.text ? r.text() : r.json();
  }
  throw new Error('O OneDrive não respondeu. Tente de novo em instantes.');
}

const linkCache = new Map();
async function itemLinks(id) {
  const c = linkCache.get(id);
  if (c && Date.now() - c.t < 40 * 60e3) return c;
  const j = await g('/me/drive/items/' + encodeURIComponent(id));
  const v = { dl: j['@microsoft.graph.downloadUrl'] || j['@content.downloadUrl'], web: j.webUrl, t: Date.now() };
  linkCache.set(id, v);
  return v;
}

/* ---------- IndexedDB simples ---------- */
const idb = {
  _db: null,
  open() {
    return this._db || (this._db = new Promise((res, rej) => {
      const r = indexedDB.open('leitor-vault', 3);
      r.onupgradeneeded = () => {
        const db = r.result;
        if (!db.objectStoreNames.contains('kv')) db.createObjectStore('kv');
        if (!db.objectStoreNames.contains('img')) db.createObjectStore('img');
        if (!db.objectStoreNames.contains('att')) db.createObjectStore('att');
      };
      r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
    }));
  },
  async get(k, st = 'kv') { const db = await this.open(); return new Promise((res, rej) => { const q = db.transaction(st).objectStore(st).get(k); q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error); }); },
  async set(k, v, st = 'kv') { const db = await this.open(); return new Promise((res, rej) => { const t = db.transaction(st, 'readwrite'); t.objectStore(st).put(v, k); t.oncomplete = () => res(); t.onerror = () => rej(t.error); }); },
  async del(k, st = 'kv') { const db = await this.open(); return new Promise((res, rej) => { const t = db.transaction(st, 'readwrite'); t.objectStore(st).delete(k); t.oncomplete = () => res(); t.onerror = () => rej(t.error); }); },
  async clear(st) { const db = await this.open(); return new Promise((res, rej) => { const t = db.transaction(st, 'readwrite'); t.objectStore(st).clear(); t.oncomplete = () => res(); t.onerror = () => rej(t.error); }); }
};

/* ---------- Cache de imagens (LRU com limite de espaço) ---------- */
const MB = 1024 * 1024;
const imgLimit = () => LS.get('imgLimitMB', 300) * MB;
const IC = {
  meta: null, // { id: [tamanho, últimoUso] }
  async load() { if (!this.meta) this.meta = (await idb.get('imgmeta').catch(() => null)) || {}; return this.meta; },
  _saveT: null,
  save() { clearTimeout(this._saveT); this._saveT = setTimeout(() => idb.set('imgmeta', this.meta).catch(() => { }), 800); },
  total() { let t = 0; for (const k in this.meta || {}) t += this.meta[k][0]; return t; },
  async get(id) {
    await this.load(); if (!this.meta[id]) return null;
    const b = await idb.get(id, 'img').catch(() => null);
    if (!b) { delete this.meta[id]; this.save(); return null; }
    this.meta[id][1] = Date.now(); this.save(); return b;
  },
  async put(id, blob) {
    await this.load();
    const lim = imgLimit(); if (!lim || blob.size > lim / 4) return;
    await idb.set(id, blob, 'img');
    this.meta[id] = [blob.size, Date.now()];
    let tot = this.total();
    if (tot > lim) {
      const old = Object.entries(this.meta).sort((a, b) => a[1][1] - b[1][1]);
      for (const [k, [sz]] of old) { if (tot <= lim * 0.9) break; if (k === id) continue; await idb.del(k, 'img').catch(() => { }); delete this.meta[k]; tot -= sz; }
    }
    this.save();
  },
  async drop(id) { await this.load(); if (this.meta[id]) { delete this.meta[id]; this.save(); await idb.del(id, 'img').catch(() => { }); } },
  async clear() { this.meta = {}; await idb.clear('img'); await idb.set('imgmeta', {}); }
};

async function loadImage(img) {
  const id = img.dataset.img;
  if (OFF.have[id] != null) { const b = await idb.get(id, 'att').catch(() => null); if (b) { img.src = URL.createObjectURL(b); return; } }
  const cached = await IC.get(id);
  if (cached) { img.src = URL.createObjectURL(cached); return; }
  const L = await itemLinks(id);
  try {
    const r = await fetch(L.dl);
    if (!r.ok) throw new Error('HTTP ' + r.status);
    const blob = await r.blob();
    img.src = URL.createObjectURL(blob);
    IC.put(id, blob).catch(e => console.warn('cache de imagem', e));
  } catch (e) {
    console.warn('download direto falhou; exibindo sem guardar', e);
    img.src = L.dl;
  }
}

/* ---------- Árvore genealógica (imagens geradas pelo plugin arvore-genealogica-bk) ---------- */
// O plugin grava, na pasta oculta abaixo, um SVG para cada bloco ```arvore-genealogica;
// o nome do arquivo é calculado do caminho da nota e do texto do bloco (sem a linha "altura:").
const AG_PASTA = '.arvores-leitor';
const agFonte = src => String(src || '').replace(/\r/g, '').split('\n').map(l => l.trim()).filter(l => l && !/^altura\s*:/i.test(l)).join('\n');
function agFnv(str, seed) { let h = seed >>> 0; for (let i = 0; i < str.length; i++) { h ^= str.charCodeAt(i); h = Math.imul(h, 16777619) >>> 0; } return ('0000000' + h.toString(16)).slice(-8); }
function agChave(path, src) { const s = String(path || '').normalize('NFC') + '\n' + agFonte(src).normalize('NFC'); return agFnv(s, 2166136261) + agFnv(s, 0x811c9dc5 ^ 0x5bd1e995); }

async function blobDoItem(id) {
  if (OFF.have[id] != null) { const b = await idb.get(id, 'att').catch(() => null); if (b) return b; }
  const cached = await IC.get(id);
  if (cached) return cached;
  const L = await itemLinks(id);
  const r = await fetch(L.dl);
  if (!r.ok) throw new Error('HTTP ' + r.status);
  const blob = await r.blob();
  IC.put(id, blob).catch(e => console.warn('cache de imagem', e));
  return blob;
}

async function renderArvore(el) {
  const thisId = el.dataset.this || null, src = el.dataset.src || '';
  const caminho = thisId ? pathOf(thisId) : '';
  const fid = IX.byPath.get(norm(AG_PASTA + '/' + agChave(caminho, src) + '.svg'));
  if (!fid) {
    el.innerHTML = '<div class="ag-aviso">🌳 A imagem desta árvore genealógica ainda não foi gerada. Abra esta nota no Obsidian do computador (ou use o comando “Atualizar as imagens das árvores para o Leitor do Vault”) e espere o OneDrive sincronizar.</div>';
    return;
  }
  let svg;
  try {
    const txt = await (await blobDoItem(fid)).text();
    const doc = new DOMParser().parseFromString(txt, 'image/svg+xml');
    svg = doc.documentElement;
    if (!svg || svg.nodeName.toLowerCase() !== 'svg') throw new Error('arquivo de imagem inválido');
    svg.querySelectorAll('script,foreignObject,iframe').forEach(n => n.remove());
    svg.querySelectorAll('*').forEach(n => [...n.attributes].forEach(a => { if (/^on/i.test(a.name) || /^\s*javascript:/i.test(a.value)) n.removeAttribute(a.name); }));
    svg = document.importNode(svg, true);
  } catch (e) {
    if (e instanceof Redirecting) throw e;
    el.innerHTML = `<span class="err">Não foi possível carregar a árvore genealógica: ${esc(e.message)}</span>`;
    return;
  }
  const vb = (svg.getAttribute('viewBox') || '').split(/[\s,]+/).map(Number);
  const W = vb[2] || +svg.getAttribute('width') || 800, H = vb[3] || +svg.getAttribute('height') || 600, X0 = vb[0] || 0, Y0 = vb[1] || 0;
  const mAlt = /^\s*altura\s*:\s*(\d+)/im.exec(src);
  const altura = mAlt ? Math.max(150, +mAlt[1]) : 480;

  const wrap = document.createElement('div'); wrap.className = 'ag-wrap';
  wrap.innerHTML = `<div class="ag-bar"><button data-a="menos" title="Afastar">−</button><span class="ag-zoom">75%</span><button data-a="mais" title="Aproximar">+</button><button data-a="ajustar" title="Ajustar o desenho ao quadro">Ajustar</button><button data-a="pessoa" title="Centralizar na pessoa da nota">Pessoa</button><button data-a="cheia" title="Tela cheia">⛶</button></div><div class="ag-box"></div>`;
  const box = wrap.querySelector('.ag-box');
  box.style.height = `min(${altura}px, 70vh)`;
  box.appendChild(svg);
  el.replaceWith(wrap);

  let k = 0.75;
  const zoomEl = wrap.querySelector('.ag-zoom');
  const aplicar = (nk, cx, cy) => {
    // cx, cy: ponto do quadro (em px) que deve ficar parado
    nk = Math.min(4, Math.max(0.1, nk));
    if (cx == null) { cx = box.clientWidth / 2; cy = box.clientHeight / 2; }
    const dx = (box.scrollLeft + cx) / k, dy = (box.scrollTop + cy) / k;
    k = nk;
    svg.setAttribute('width', Math.round(W * k)); svg.setAttribute('height', Math.round(H * k));
    box.scrollLeft = dx * k - cx; box.scrollTop = dy * k - cy;
    zoomEl.textContent = Math.round(k * 100) + '%';
  };
  const centrar = () => {
    const r = svg.querySelector('.ag-root rect') || svg.querySelector('.ag-node rect');
    if (!r) { box.scrollLeft = (W * k - box.clientWidth) / 2; box.scrollTop = 0; return; }
    const cx = (+r.getAttribute('x') + +r.getAttribute('width') / 2 - X0) * k, cy = (+r.getAttribute('y') + +r.getAttribute('height') / 2 - Y0) * k;
    box.scrollLeft = cx - box.clientWidth / 2; box.scrollTop = cy - box.clientHeight / 2;
  };
  const ajustar = () => { aplicar(Math.min(box.clientWidth / W, box.clientHeight / H) * 0.98); box.scrollLeft = (W * k - box.clientWidth) / 2; box.scrollTop = (H * k - box.clientHeight) / 2; };
  svg.setAttribute('width', Math.round(W * k)); svg.setAttribute('height', Math.round(H * k));
  requestAnimationFrame(centrar);

  wrap.querySelector('.ag-bar').addEventListener('click', ev => {
    const a = ev.target.closest('button') && ev.target.closest('button').dataset.a;
    if (a === 'menos') aplicar(k * 0.8);
    else if (a === 'mais') aplicar(k * 1.25);
    else if (a === 'ajustar') ajustar();
    else if (a === 'pessoa') centrar();
    else if (a === 'cheia') { wrap.classList.toggle('ag-cheia'); document.body.classList.toggle('ag-sem-rolagem', wrap.classList.contains('ag-cheia')); requestAnimationFrame(centrar); }
  });

  // Pinça com dois dedos para zoom
  let pinca = null;
  const dist = t => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
  box.addEventListener('touchstart', ev => { if (ev.touches.length === 2) { const b = box.getBoundingClientRect(); pinca = { d: dist(ev.touches), k, cx: (ev.touches[0].clientX + ev.touches[1].clientX) / 2 - b.left, cy: (ev.touches[0].clientY + ev.touches[1].clientY) / 2 - b.top }; } }, { passive: true });
  box.addEventListener('touchmove', ev => { if (pinca && ev.touches.length === 2) { ev.preventDefault(); aplicar(pinca.k * dist(ev.touches) / pinca.d, pinca.cx, pinca.cy); } }, { passive: false });
  box.addEventListener('touchend', ev => { if (ev.touches.length < 2) pinca = null; });
  box.addEventListener('wheel', ev => { if (!ev.ctrlKey) return; ev.preventDefault(); const b = box.getBoundingClientRect(); aplicar(k * (ev.deltaY < 0 ? 1.1 : 0.9), ev.clientX - b.left, ev.clientY - b.top); }, { passive: false });

  // Tocar numa pessoa abre a nota dela; tocar numa data ou cidade abre a nota correspondente
  svg.addEventListener('click', ev => {
    const lk = ev.target.closest('.ag-link');
    if (lk && lk.getAttribute('data-link')) {
      const id = resolve(parseLink(lk.getAttribute('data-link')).file, thisId);
      if (id) { ev.stopPropagation(); wrap.classList.remove('ag-cheia'); document.body.classList.remove('ag-sem-rolagem'); location.hash = noteHref(id); }
      return;
    }
    const nd = ev.target.closest('.ag-node');
    const pid = nd && nd.getAttribute('data-id');
    if (!pid || pid.startsWith('ghost:')) return;
    const id = IX.byPath.get(norm(pid)) || resolve(pid.replace(/\.md$/i, ''), thisId);
    if (id) { wrap.classList.remove('ag-cheia'); document.body.classList.remove('ag-sem-rolagem'); location.hash = noteHref(id); }
  });
}

/* ---------- Índice do vault ---------- */
const IX = { vaultId: null, items: new Map(), byName: new Map(), byPath: new Map(), paths: new Map(), notes: [], deltaLink: null, mode: 'delta', ready: false, t: 0, prog: null };

function pathOf(id) {
  if (IX.paths.has(id)) return IX.paths.get(id);
  const parts = []; let cur = id, guard = 0;
  while (cur && cur !== IX.vaultId && guard++ < 80) { const it = IX.items.get(cur); if (!it) break; parts.unshift(it.n); cur = it.p; }
  const p = parts.join('/'); IX.paths.set(id, p); return p;
}
const dirOf = p => { const i = p.lastIndexOf('/'); return i < 0 ? '' : p.slice(0, i); };
const isMd = n => /\.md$/i.test(n || '');
const isBase = n => /\.base$/i.test(n || '');
const hidden = p => /(^|\/)\./.test(p);

function ixRebuild() {
  IX.byName.clear(); IX.byPath.clear(); IX.paths.clear(); IX.notes = [];
  for (const [id, it] of IX.items) {
    if (it.f) continue;
    const k = norm(it.n);
    let a = IX.byName.get(k); if (!a) IX.byName.set(k, a = []); a.push(id);
    const p = pathOf(id); IX.byPath.set(norm(p), id);
    if ((isMd(it.n) || isBase(it.n)) && !hidden(p)) { const nm = it.n.replace(/\.(md|base)$/i, ''); IX.notes.push({ id, name: nm, key: fold(nm), path: p, base: isBase(it.n) }); }
  }
  IX.notes.sort((a, b) => a.name.localeCompare(b.name, 'pt-BR'));
}

const ixTuple = (id, v) => [id, v.n, v.p, v.f ? 1 : 0, v.c || 0, v.m || 0, v.s || 0, v.h || ''];
const ixFromTuple = ([id, n, p, f, c, m, sz, h]) => [id, { n, p, f: !!f, c, m, s: sz, h: h || '' }];
async function ixSave() {
  await idb.set('ix:' + IX.vaultId, { items: [...IX.items].map(([id, v]) => ixTuple(id, v)), deltaLink: IX.deltaLink, mode: IX.mode, v: 3, t: Date.now() });
  IX.t = Date.now();
}

async function ixLoad() {
  IX.vaultId = LS.get('vaultId'); IX.items.clear(); IX.ready = false; IX.prog = null;
  const d = await idb.get('ix:' + IX.vaultId).catch(() => null);
  if (!d) return false;
  for (const t of d.items) { const [id, v] = ixFromTuple(t); IX.items.set(id, v); }
  IX.deltaLink = d.deltaLink; IX.mode = d.mode || 'delta'; IX.t = d.t || 0; IX.prog = d.prog || null;
  // índice muito antigo, sem datas: será refeito em segundo plano. O da versão 2 (sem os hashes do
  // OneDrive) continua valendo; os hashes chegam aos poucos, à medida que os arquivos mudam.
  if (d.v !== 3 && d.v !== 2) { IX.deltaLink = null; IX.t = 0; }
  ixRebuild(); IX.ready = true; return true;
}

const itemRec = (it, parent) => ({ n: it.name, p: parent, f: !!it.folder, c: Date.parse(it.createdDateTime) || 0, m: Date.parse(it.lastModifiedDateTime) || 0, s: it.size || 0, h: (it.file && it.file.hashes && it.file.hashes.quickXorHash) || '' });
async function ixDelta(progress) {
  const sel = '$select=id,name,parentReference,folder,file,deleted,size,createdDateTime,lastModifiedDateTime';
  const base = `/me/drive/items/${encodeURIComponent(IX.vaultId)}/delta`;
  // A leitura completa é retomada de onde parou se o aplicativo for fechado no meio dela.
  const vault = IX.vaultId, fullKey = 'ixfull:' + vault, mudKey = 'sw:changes:' + vault;
  const parada = await idb.get(fullKey).catch(() => null);
  const temParada = !!(parada && parada.next && Date.now() - parada.t < 12 * 3600e3);
  if (temParada) { IX.deltaLink = null; IX.prog = null; }
  const incremental = !!IX.deltaLink;
  // A leitura das alterações também: IX.prog guarda quantos itens já foram lidos e o total do início dela.
  const retomada = incremental && !!IX.prog, base0 = retomada ? IX.prog.n : 0, total0 = retomada ? IX.prog.total : IX.items.size;
  if (!incremental) IX.prog = null;
  const items = incremental ? IX.items : new Map(); // leitura completa: monta um índice novo e troca no fim
  let url = IX.deltaLink || `${base}?$top=1000&${sel}`;
  const vistos = new Set(); // o OneDrive pode repetir o mesmo item em páginas diferentes
  let changed = retomada, pages = 0, resumed = false, semTop = false;
  if (temParada) {
    for (const t of parada.items) { const [id, v] = ixFromTuple(t); items.set(id, v); vistos.add(id); }
    url = parada.next; resumed = true;
  }
  /* Grava o ponto da leitura a cada 5 segundos e quando o aplicativo sai da tela. As notas alteradas vão antes
     para sw:changes, para que nenhuma deixe de ser reanalisada se o aplicativo for fechado em seguida. */
  const mud = incremental ? (await idb.get(mudKey).catch(() => null)) || [] : [];
  let proximo = null, gravado = null, ultima = Date.now(), fila = Promise.resolve();
  const gravar = () => {
    if (!proximo || proximo === gravado || IX.vaultId !== vault) return fila;
    gravado = proximo; ultima = Date.now();
    const tuplas = [...items].map(([id, v]) => ixTuple(id, v));
    const m = incremental ? mud.slice() : null;
    const reg = incremental ? { items: tuplas, deltaLink: proximo, mode: 'delta', v: 3, t: IX.t, prog: IX.prog } : { items: tuplas, next: proximo, t: Date.now() };
    return fila = fila.then(async () => {
      if (incremental) { await idb.set(mudKey, m); await idb.set('ix:' + vault, reg); }
      else await idb.set(fullKey, reg);
    }).catch(e => console.warn('ponto da leitura', e));
  };
  const aoSair = () => { if (document.visibilityState === 'hidden') gravar(); };
  document.addEventListener('visibilitychange', aoSair);
  try {
    await IC.load();
    while (url) {
      let j;
      try { j = await g(url); }
      catch (e) {
        if (incremental && (e.status === 410 || (retomada && [400, 404].includes(e.status)))) { IX.deltaLink = null; IX.prog = null; await fila; return ixDelta(progress); }
        if (resumed && e.status >= 400 && e.status < 500) { await fila; await idb.del(fullKey).catch(() => { }); return ixDelta(progress); }
        if (!incremental && !resumed && !pages && !semTop && e.status === 400) { semTop = true; url = `${base}?${sel}`; continue; } // servidor recusou páginas de 1000 itens
        gravar(); throw e;
      }
      pages++;
      for (const it of j.value || []) {
        if (it.id === IX.vaultId) continue;
        vistos.add(it.id);
        if (incremental) mud.push([it.id, it.deleted ? 1 : 0, !it.folder && isMd(it.name) ? 1 : 0]);
        if (incremental && IC.meta && IC.meta[it.id]) IC.drop(it.id);
        if (incremental && OFF.have[it.id] != null) OFF.stale.add(it.id);
        if (it.deleted) { if (items.delete(it.id)) changed = true; continue; }
        items.set(it.id, itemRec(it, it.parentReference && it.parentReference.id)); changed = true;
        if (incremental && !it.folder && isMd(it.name)) BL.pending.add(it.id);
      }
      const lidos = base0 + vistos.size;
      if (progress && (!incremental || lidos > 500)) progress(lidos, total0);
      if (j['@odata.nextLink']) {
        url = proximo = j['@odata.nextLink'];
        if (incremental) { IX.deltaLink = url; IX.prog = { n: lidos, total: total0 }; }
        if (Date.now() - ultima > 5000) gravar();
      } else { IX.deltaLink = j['@odata.deltaLink'] || null; url = null; }
    }
  } finally { document.removeEventListener('visibilitychange', aoSair); }
  await fila; // nenhuma gravação parcial pode chegar depois da definitiva
  IX.prog = null;
  if (!incremental) { // compara com a lista anterior, para reanalisar as notas que mudaram nesse intervalo
    for (const [id, v] of items) {
      const a = IX.items.get(id);
      if (!a || v.f || (a.m === v.m && a.s === v.s)) continue;
      if (IC.meta && IC.meta[id]) IC.drop(id);
      if (OFF.have[id] != null) OFF.stale.add(id);
      if (isMd(v.n)) BL.pending.add(id);
      mud.push([id, 0, isMd(v.n) ? 1 : 0]);
    }
  }
  if (mud.length) await idb.set(mudKey, mud).catch(() => { });
  if (!incremental) { IX.items = items; changed = true; await idb.del(fullKey).catch(() => { }); }
  return changed;
}

/* Alterações que o service worker leu em segundo plano: o índice de arquivos já foi atualizado por ele;
   aqui só se marcam as notas a reanalisar e as cópias guardadas no aparelho que ficaram velhas. */
async function swChangesApply() {
  if (!IX.vaultId) return;
  const key = 'sw:changes:' + IX.vaultId;
  const ch = await idb.get(key).catch(() => null);
  if (!ch || !ch.length) return;
  await IC.load();
  for (const [id, del, md] of ch) {
    if (IC.meta && IC.meta[id]) IC.drop(id);
    if (OFF.have[id] != null) OFF.stale.add(id);
    if (!del && md && BL.vault === IX.vaultId) BL.pending.add(id);
  }
  await blSave(true); await offSave();
  await idb.del(key).catch(() => { });
}

async function ixCrawl(progress) {
  const items = new Map(); const queue = [IX.vaultId]; let active = 0, n = 0;
  async function worker() {
    for (; ;) {
      if (!queue.length) { if (!active) return; await sleep(80); continue; }
      const fid = queue.shift(); active++;
      try {
        let url = `/me/drive/items/${encodeURIComponent(fid)}/children?$select=id,name,folder,file,size,createdDateTime,lastModifiedDateTime&$top=999`;
        while (url) {
          const j = await g(url);
          for (const it of j.value || []) { items.set(it.id, itemRec(it, fid)); if (it.folder) queue.push(it.id); n++; }
          progress && progress(n);
          url = j['@odata.nextLink'];
        }
      } finally { active--; }
    }
  }
  await Promise.all([0, 1, 2, 3, 4, 5].map(worker));
  IX.items = items; IX.deltaLink = null;
}

let syncing = null;
function ixSync(full) {
  if (syncing) return syncing;
  syncing = (async () => {
    const prog = (n, total) => status(IX.ready ? `Atualizando arquivos do vault: ${Math.min(n, total).toLocaleString('pt-BR')}/${total.toLocaleString('pt-BR')}` : `Indexando o vault… ${n.toLocaleString('pt-BR')} itens lidos`);
    status(IX.ready ? 'Verificando alterações no vault…' : 'Indexando o vault pela primeira vez…');
    try {
      if (full) IX.deltaLink = null;
      if (IX.mode === 'crawl' && !full && Date.now() - IX.t < 12 * 3600e3) { status(''); return; }
      let changed;
      try { changed = await ixDelta(prog); IX.mode = 'delta'; }
      catch (e) {
        if (e instanceof Redirecting || e.status === 401 || e.status === 403) throw e;
        console.warn('delta indisponível, usando varredura', e);
        IX.mode = 'crawl'; await ixCrawl(prog); changed = true;
      }
      status(''); // a consulta ao OneDrive terminou; o resto é feito no aparelho
      if (changed || !IX.ready) { ixRebuild(); }
      await ixSave();
      const first = !IX.ready; IX.ready = true;
      if (BL.vault !== IX.vaultId) await blLoad();
      status('');
      if (changed || !IX.ready) BL.rev = null;
      if (first || changed) route();
      await idxApply();
      blSchedule();
      await blSave(true); await idb.del('sw:changes:' + IX.vaultId).catch(() => { }); // alterações já anotadas para análise
      if (OFF.vault !== IX.vaultId) await offLoad();
      offSave(); offRun();
    } finally { syncing = null; }
  })().catch(e => { if (!(e instanceof Redirecting)) status(navigator.onLine ? 'Falha ao atualizar o índice: ' + e.message : 'Sem internet: usando o que está guardado no aparelho.'); throw e; });
  return syncing;
}

/* ---------- Resolução de links ---------- */
function resolve(target, fromId) {
  let t = String(target || '').trim().replace(/\\/g, '/');
  if (!t) return null;
  t = t.replace(/^\.\//, '').replace(/^\//, '');
  const parts = t.split('/').filter(Boolean);
  const last = parts[parts.length - 1] || '';
  let cands = IX.byName.get(norm(last)) || [];
  if (!cands.length) cands = IX.byName.get(norm(last + '.md')) || [];
  if (!cands.length) return null;
  if (cands.length === 1) return cands[0];
  if (parts.length > 1) {
    const suf = norm(parts.join('/'));
    const f = cands.filter(id => { const p = norm(pathOf(id)); return p === suf || p.endsWith('/' + suf) || p === suf + '.md' || p.endsWith('/' + suf + '.md'); });
    if (f.length) cands = f;
  }
  const fromDir = fromId ? dirOf(pathOf(fromId)) : '';
  const score = id => { const p = pathOf(id); return (dirOf(p) === fromDir ? 0 : 1000) + p.split('/').length; };
  return cands.slice().sort((a, b) => score(a) - score(b))[0];
}

function resolveRelative(href, fromId) {
  let h = href.split('#')[0];
  try { h = decodeURIComponent(h); } catch { }
  if (!h) return fromId;
  const base = fromId ? dirOf(pathOf(fromId)).split('/').filter(Boolean) : [];
  const segs = h.startsWith('/') ? [] : base.slice();
  for (const s of h.split('/')) { if (!s || s === '.') continue; if (s === '..') segs.pop(); else segs.push(s); }
  const rel = norm(segs.join('/'));
  return IX.byPath.get(rel) || IX.byPath.get(rel + '.md') || IX.byPath.get(norm(h.replace(/^\//, ''))) || resolve(h, fromId);
}

function parseLink(raw) {
  let s = String(raw).replace(/\\$/, ''), alias = null, sub = null;
  const pi = s.search(/\\?\|/);
  if (pi >= 0) { alias = s.slice(pi).replace(/^\\?\|/, '').trim(); s = s.slice(0, pi); }
  const hi = s.indexOf('#');
  if (hi >= 0) { sub = s.slice(hi + 1).trim(); s = s.slice(0, hi); }
  return { file: s.trim(), sub, alias };
}

const noteHref = (id, sub) => '#/n/' + encodeURIComponent(id) + (sub ? '?h=' + encodeURIComponent(sub) : '');
const prettySub = s => s ? s.replace(/^\^/, '').split('#').join(' > ') : '';

/* ---------- Markdown (marked + extensões do Obsidian) ---------- */
let ctx = { id: null, depth: 0 };

function wikiHTML(raw) {
  const L = parseLink(raw);
  const label = L.alias || (L.file ? L.file.replace(/\.md$/i, '') + (L.sub ? ' > ' + prettySub(L.sub) : '') : prettySub(L.sub));
  const id = L.file ? resolve(L.file, ctx.id) : ctx.id;
  if (!id) return `<a class="wl missing" title="Arquivo não encontrado no vault">${esc(label)}</a>`;
  const n = (IX.items.get(id) || {}).n;
  if (isMd(n)) return `<a class="wl" href="${noteHref(id, L.sub)}">${esc(label)}</a>`;
  if (isBase(n)) return `<a class="wl" href="#/b/${encodeURIComponent(id)}${L.sub ? '?v=' + encodeURIComponent(L.sub) : ''}">🗃 ${esc(L.alias || label.replace(/\.base$/i, ''))}</a>`;
  return `<a class="wl att" href="#" data-att="${esc(id)}">📎 ${esc(L.alias || n)}</a>`;
}

function mediaHTML(id, name, alias) {
  if (IMG.test(name)) {
    let st = '';
    if (alias && /^\d+(x\d+)?$/.test(alias)) st = ` style="width:${alias.split('x')[0]}px"`;
    const alt = alias && !st ? alias : name;
    return `<img class="embed-img" data-img="${esc(id)}" alt="${esc(alt)}"${st}>`;
  }
  if (AUD.test(name)) return `<audio controls preload="none" data-media="${esc(id)}"></audio>`;
  if (VID.test(name)) return `<video controls preload="none" playsinline data-media="${esc(id)}" style="max-width:100%"></video>`;
  return `<a class="wl att" href="#" data-att="${esc(id)}">📎 ${esc(alias || name)}</a>`;
}

function embedHTML(raw) {
  const L = parseLink(raw);
  const id = L.file ? resolve(L.file, ctx.id) : ctx.id;
  if (!id) return `<a class="wl missing" title="Arquivo não encontrado no vault">${esc(L.file || raw)}</a>`;
  const name = (IX.items.get(id) || {}).n || '';
  if (isBase(name)) return `<span class="base-embed" data-base="${esc(id)}" data-view="${esc(L.sub || '')}" data-this="${esc(ctx.id || '')}"><span class="muted">Carregando a base…</span></span>`;
  if (isMd(name)) {
    if (ctx.depth >= 2 || (id === ctx.id && !L.sub)) return wikiHTML(raw);
    return `<span class="transclusion" data-note="${esc(id)}" data-sub="${esc(L.sub || '')}"><a class="wl" href="${noteHref(id, L.sub)}">${esc(name.slice(0, -3))}${L.sub ? ' > ' + esc(prettySub(L.sub)) : ''}</a><span class="tc-body muted"> carregando…</span></span>`;
  }
  return mediaHTML(id, name, L.alias);
}

const isExternal = h => /^[a-z][a-z0-9+.-]*:/i.test(h);

marked.use({
  gfm: true, breaks: true,
  extensions: [
    { name: 'embed', level: 'inline', start(s) { const i = s.indexOf('![['); return i < 0 ? undefined : i; },
      tokenizer(s) { const m = /^!\[\[([^\[\]\n]+?)\]\]/.exec(s); if (m) return { type: 'embed', raw: m[0], target: m[1] }; },
      renderer(t) { return embedHTML(t.target); } },
    { name: 'wikilink', level: 'inline', start(s) { const i = s.indexOf('[['); return i < 0 ? undefined : i; },
      tokenizer(s) { const m = /^\[\[([^\[\]\n]+?)\]\]/.exec(s); if (m) return { type: 'wikilink', raw: m[0], target: m[1] }; },
      renderer(t) { return wikiHTML(t.target); } },
    { name: 'hl', level: 'inline', start(s) { const i = s.indexOf('=='); return i < 0 ? undefined : i; },
      tokenizer(s) { const m = /^==(?=\S)([^=\n]*?\S)==/.exec(s); if (m) return { type: 'hl', raw: m[0], tokens: this.lexer.inlineTokens(m[1]) }; },
      renderer(t) { return '<mark>' + this.parser.parseInline(t.tokens) + '</mark>'; } },
    { name: 'tag', level: 'inline', start(s) { const m = /(^|[\s(])#[\p{L}\p{N}_\-\/]*[\p{L}_\-\/]/u.exec(s); return m ? m.index + m[1].length : undefined; },
      tokenizer(s) { const m = /^#([\p{L}\p{N}_\-\/]*[\p{L}_\-\/][\p{L}\p{N}_\-\/]*)/u.exec(s); if (m) return { type: 'tag', raw: m[0], tag: m[1] }; },
      renderer(t) { return `<span class="tag">#${esc(t.tag)}</span>`; } }
  ],
  renderer: {
    code(tok) {
      if (String(tok.lang || '').trim().toLowerCase() === 'calendario-mes') return `<div class="cm-embed" data-this="${esc(ctx.id || '')}"></div>`;
    if (String(tok.lang || '').trim().toLowerCase() === 'arvore-genealogica') return `<div class="ag-embed" data-this="${esc(ctx.id || '')}" data-src="${esc(tok.text)}"><span class="muted">Carregando a árvore genealógica…</span></div>`;
    if (String(tok.lang || '').trim().toLowerCase() === 'base') return `<div class="base-embed" data-yaml="${esc(tok.text)}" data-this="${esc(ctx.id || '')}"><span class="muted">Carregando a base…</span></div>`;
      return false;
    },
    link(tok) {
      const text = this.parser.parseInline(tok.tokens);
      const href = tok.href || '';
      if (isExternal(href)) return `<a href="${esc(href)}" target="_blank" rel="noopener">${text}</a>`;
      if (href.startsWith('#')) return `<a class="wl" href="${noteHref(ctx.id, decodeURIComponent(href.slice(1)))}">${text}</a>`;
      const id = resolveRelative(href, ctx.id);
      if (!id) return `<a class="wl missing" title="Arquivo não encontrado no vault">${text}</a>`;
      const n = (IX.items.get(id) || {}).n;
      const sub = href.includes('#') ? decodeURIComponent(href.split('#').slice(1).join('#')) : null;
      if (isMd(n)) return `<a class="wl" href="${noteHref(id, sub)}">${text}</a>`;
      return `<a class="wl att" href="#" data-att="${esc(id)}">📎 ${text}</a>`;
    },
    image(tok) {
      const href = tok.href || '';
      if (isExternal(href)) return `<img src="${esc(href)}" alt="${esc(tok.text)}">`;
      const id = resolveRelative(href, ctx.id);
      if (!id) return `<a class="wl missing">${esc(tok.text || href)}</a>`;
      return mediaHTML(id, (IX.items.get(id) || {}).n || '', tok.text);
    }
  }
});

function splitFM(md) {
  const m = /^\uFEFF?---[ \t]*\r?\n([\s\S]*?)\r?\n---[ \t]*(\r?\n|$)/.exec(md);
  return m ? { fm: m[1], body: md.slice(m[0].length) } : { fm: null, body: md.replace(/^\uFEFF/, '') };
}

const normH = s => fold(String(s).replace(/[#*_`=\[\]]/g, '').trim()).replace(/\s+/g, ' ');

function section(md, sub) {
  if (!sub) return md;
  const lines = md.split('\n');
  if (sub.startsWith('^')) {
    const i = lines.findIndex(l => l.trimEnd().endsWith('^' + sub.slice(1)));
    return i < 0 ? md : lines[i];
  }
  const target = normH(sub.split('#').pop());
  let start = -1, lvl = 0, fence = false;
  for (let i = 0; i < lines.length; i++) {
    if (/^\s*(```|~~~)/.test(lines[i])) fence = !fence;
    if (fence) continue;
    const m = /^(#{1,6})\s+(.*)$/.exec(lines[i]);
    if (!m) continue;
    if (start < 0) { if (normH(m[2]) === target) { start = i; lvl = m[1].length; } }
    else if (m[1].length <= lvl) return lines.slice(start, i).join('\n');
  }
  return start < 0 ? md : lines.slice(start).join('\n');
}

function renderMd(md, id, depth) {
  const prev = ctx; ctx = { id, depth };
  try { return marked.parse(md.replace(/%%[\s\S]*?%%/g, '')); }
  finally { ctx = prev; }
}

function fmHTML(fm, id) {
  const prev = ctx; ctx = { id, depth: 0 };
  try {
    const html = esc(fm).replace(/\[\[([^\[\]\n]+?)\]\]/g, (_, t) => wikiHTML(t.replace(/&amp;/g, '&').replace(/&#39;/g, "'").replace(/&quot;/g, '"')));
    return `<details class="fm"><summary>Propriedades</summary><pre>${html}</pre></details>`;
  } finally { ctx = prev; }
}

/* Legendas, como no plugin Moldura e Legenda do Obsidian:
   "Legenda: " logo abaixo de um arquivo de mídia vale para ele;
   "Legendas: " (plural) vale para todos os que estão acima dela no mesmo parágrafo, mostrados lado a lado.
   Opções entre parênteses, como no plugin: alinhamento e/ou tamanho da fonte, por exemplo Legenda(centro; 14): */
const RE_LEG = /^\s*Legenda(s?)\s*(?:\(([^)]*)\))?\s*:\s*/i;
const LEG_AL = {
  esquerda: 'left', e: 'left', left: 'left', direita: 'right', d: 'right', right: 'right',
  centro: 'center', centralizado: 'center', c: 'center', center: 'center', justificado: 'justify', j: 'justify', justify: 'justify'
};
function opcoesLegenda(cap, ops) {
  (ops || '').split(/[;\s]+/).filter(Boolean).forEach(op => {
    const al = LEG_AL[op.toLowerCase()];
    if (al) { cap.style.textAlign = al; return; }
    const t = /^(\d+(?:[.,]\d+)?)(px|%|em|rem|pt)?$/i.exec(op);
    if (t) cap.style.fontSize = t[1].replace(',', '.') + (t[2] || 'px');
  });
}
function legendar(p) {
  const vazio = n => n.nodeType === 8 || n.nodeType === 3 && !n.textContent.trim();
  const midia = n => n.nodeType === 1 && (n.matches('img,audio,video') || !!n.querySelector('img,audio,video'));
  const linhas = [[]];
  for (const n of p.childNodes) { if (n.nodeName === 'BR') linhas.push([]); else linhas[linhas.length - 1].push(n); }
  const tipos = linhas.map((l, i) => {
    const c = l.filter(n => !vazio(n));
    if (!c.length) return '';
    const m = c[0].nodeType === 3 && RE_LEG.exec(c[0].textContent);
    if (m) return m[1] ? 'conjunta' : 'legenda';
    if (c.every(midia)) return 'midia';
    return midia(c[c.length - 1]) ? 'texto+midia' : 'texto';
  });
  if (!tipos.some(t => t === 'legenda' || t === 'conjunta')) return;

  // Blocos do parágrafo: { t: tipo, nos }; figuras = arquivos com a respectiva legenda individual
  const blocos = [];
  for (let i = 0; i < linhas.length; i++) {
    const ant = blocos[blocos.length - 1];
    const cabe = tipos[i] === 'legenda' ? (!i || ant && (ant.t === 'figura' || ant.t === 'misto') && !ant.leg)
      : tipos[i] === 'conjunta' && ant && ant.t === 'figura';
    if (!cabe) { blocos.push({ t: tipos[i] === 'midia' ? 'figura' : tipos[i] === 'texto+midia' ? 'misto' : 'texto', nos: linhas[i] }); continue; }
    const cap = document.createElement('span');
    cap.className = 'legenda' + (tipos[i] === 'conjunta' ? ' conjunta' : '');
    const ini = linhas[i].find(n => !vazio(n));
    opcoesLegenda(cap, RE_LEG.exec(ini.textContent)[2]);
    ini.textContent = ini.textContent.replace(RE_LEG, '');
    cap.append(...linhas[i]);
    // A legenda segue até o próximo arquivo, a próxima legenda ou o fim do parágrafo
    while (i + 1 < linhas.length && !['midia', 'legenda', 'conjunta'].includes(tipos[i + 1])) cap.append(document.createElement('br'), ...linhas[++i]);
    if (!cap.classList.contains('conjunta')) {
      if (ant) ant.leg = cap; else blocos.push({ t: 'texto', nos: [], leg: cap });
      continue;
    }
    const figs = [];
    while (blocos.length && blocos[blocos.length - 1].t === 'figura') figs.unshift(blocos.pop());
    const grupo = document.createElement('span'); grupo.className = 'leg-grupo';
    const fila = document.createElement('span'); fila.className = 'leg-fila';
    figs.forEach(g => g.nos.filter(n => !vazio(n)).forEach((n, k, l) => {
      const c = document.createElement('span'); c.className = 'leg-fig'; c.append(n);
      if (g.leg && k === l.length - 1) c.append(g.leg);
      fila.append(c);
    }));
    grupo.append(fila, cap);
    blocos.push({ t: 'grupo', nos: [grupo] });
  }

  const novo = [];
  blocos.forEach((b, i) => {
    const a = blocos[i - 1];
    if (a && !a.leg && a.t !== 'grupo' && b.t !== 'grupo') novo.push(document.createElement('br'));
    novo.push(...b.nos); if (b.leg) novo.push(b.leg);
  });
  p.replaceChildren(...novo);
}

/* Pós-processamento: callouts, legendas, ids de blocos e de títulos */
function postProcess(root) {
  root.querySelectorAll('blockquote').forEach(bq => {
    const p = bq.firstElementChild;
    if (!p || p.tagName !== 'P' || !p.firstChild || p.firstChild.nodeType !== 3) return;
    const m = /^\s*\[!([\w-]+)\]([+-]?)[ \t]*/.exec(p.firstChild.textContent);
    if (!m) return;
    const type = m[1].toLowerCase();
    const title = document.createElement('div'); title.className = 'callout-title';
    p.firstChild.textContent = p.firstChild.textContent.slice(m[0].length);
    const head = [];
    while (p.firstChild && !(p.firstChild.nodeName === 'BR')) { head.push(p.firstChild); p.removeChild(p.firstChild); }
    if (p.firstChild && p.firstChild.nodeName === 'BR') p.removeChild(p.firstChild);
    head.forEach(n => title.appendChild(n));
    if (!title.textContent.trim()) title.textContent = type.charAt(0).toUpperCase() + type.slice(1);
    if (!p.childNodes.length || !p.textContent.trim() && !p.querySelector('img,a,span')) p.remove();
    bq.prepend(title);
    bq.classList.add('callout', 'callout-' + type);
    if (m[2]) { if (m[2] === '-') bq.classList.add('fechado'); title.addEventListener('click', () => bq.classList.toggle('fechado')); }
  });

  root.querySelectorAll('p').forEach(legendar);

  // Identificadores de bloco (^id) no fim de parágrafos e itens
  root.querySelectorAll('p, li').forEach(el => {
    const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT); let last = null, t;
    // num item de lista, o identificador vem antes dos subitens, que têm os seus próprios
    while ((t = w.nextNode())) if (t.textContent.trim() && (el.tagName !== 'LI' || t.parentElement.closest('li') === el)) last = t;
    if (!last) return;
    const m = /\s\^([\w-]+)\s*$/.exec(last.textContent);
    if (m) { last.textContent = last.textContent.slice(0, m.index); el.dataset.block = m[1]; }
  });
}

async function hydrate(root, depth) {
  root.querySelectorAll('.ag-embed').forEach(el => { if (!el.dataset.done) { el.dataset.done = '1'; renderArvore(el); } });
  root.querySelectorAll('.cm-embed').forEach(el => { if (!el.dataset.done) { el.dataset.done = '1'; CalMes.renderBloco(el, el.dataset.this); } });
  root.querySelectorAll('.base-embed').forEach(async el => {
    if (el.dataset.done) return; el.dataset.done = '1';
    try {
      const yaml = el.dataset.yaml != null ? el.dataset.yaml : await readNote(el.dataset.base);
      const box = document.createElement('div'); box.className = 'base-box';
      el.replaceWith(box);
      renderBaseInto(box, yaml, el.dataset.this || null, el.dataset.view || null, { single: !!el.dataset.view, showName: !!el.dataset.view });
    } catch (e) { if (!(e instanceof Redirecting)) el.innerHTML = `<span class="err">Não foi possível carregar a base: ${esc(e.message)}</span>`; }
  });
  root.querySelectorAll('img[data-img]').forEach(async img => {
    try {
      await loadImage(img);
      img.addEventListener('click', () => openAttachment(img.dataset.img));
    } catch (e) { img.alt = '⚠ ' + img.alt + ' (' + e.message + ')'; }
  });
  root.querySelectorAll('[data-media]').forEach(async m => {
    try {
      const id = m.dataset.media;
      const b = OFF.have[id] != null ? await idb.get(id, 'att').catch(() => null) : null;
      m.src = b ? URL.createObjectURL(b) : (await itemLinks(id)).dl;
    } catch { }
  });
  for (const tc of root.querySelectorAll('.transclusion[data-note]')) {
    const body = tc.querySelector('.tc-body');
    try {
      const md = splitFM(await readNote(tc.dataset.note)).body;
      const box = document.createElement('div');
      box.innerHTML = renderMd(section(md, tc.dataset.sub), tc.dataset.note, depth + 1);
      postProcess(box);
      body.replaceWith(box);
      hydrate(box, depth + 1);
    } catch (e) { body.textContent = ' (não foi possível carregar: ' + e.message + ')'; }
  }
}

/* ---------- Visualizador de anexos: abre dentro do app, sem baixar o arquivo ---------- */
const PDF = /\.pdf$/i;
const TXT = /\.(txt|csv|tsv|json|xml|log|ini|ya?ml|js|css|ahk|py|sql|canvas)$/i;
let pdfjsP = null;
function loadPdfJs() {
  return pdfjsP || (pdfjsP = new Promise((res, rej) => {
    const s = document.createElement('script'); s.src = 'pdf.min.js';
    s.onload = () => { pdfjsLib.GlobalWorkerOptions.workerSrc = 'pdf.worker.min.js'; res(pdfjsLib); };
    s.onerror = () => { pdfjsP = null; rej(new Error('o leitor de PDF não carregou')); };
    document.head.appendChild(s);
  }));
}
async function attBlob(id) {
  if (OFF.have[id] != null) { const b = await idb.get(id, 'att').catch(() => null); if (b) return b; }
  const L = await itemLinks(id);
  const r = await fetch(L.dl);
  if (!r.ok) throw new Error('HTTP ' + r.status);
  return r.blob();
}
let VW = null;
function closeViewer(fromPop) {
  if (!VW) return;
  const v = VW; VW = null;
  v.cleanup.forEach(f => { try { f(); } catch { } });
  v.el.remove(); document.body.classList.remove('vw-on');
  if (!fromPop && history.state && history.state.vw) history.back();
}
window.addEventListener('popstate', () => { if (VW) closeViewer(true); });
function openViewer(name) {
  closeViewer();
  const el = document.createElement('div'); el.id = 'viewer';
  el.innerHTML = `<div class="vw-bar"><button class="ico vw-x" aria-label="Fechar">✕</button><div class="vw-t">${esc(name)}</div></div><div class="vw-body"><p class="vw-msg">Abrindo…</p></div>`;
  document.body.appendChild(el); document.body.classList.add('vw-on');
  const v = VW = { el, cleanup: [] };
  history.pushState({ vw: 1 }, '', location.href);
  el.querySelector('.vw-x').onclick = () => closeViewer();
  return { body: el.querySelector('.vw-body'), v };
}
async function showPdf(body, blob, v) {
  const lib = await loadPdfJs();
  const doc = await lib.getDocument({ data: new Uint8Array(await blob.arrayBuffer()), isEvalSupported: false }).promise;
  v.cleanup.push(() => doc.destroy());
  if (VW !== v) return;
  body.replaceChildren(); body.classList.add('vw-pdf');
  const W = Math.max(200, body.clientWidth - 16), dpr = Math.min(window.devicePixelRatio || 1, 3);
  const vp1 = (await doc.getPage(1)).getViewport({ scale: 1 });
  const cs = [];
  for (let i = 1; i <= doc.numPages; i++) {
    const c = document.createElement('canvas'); c.className = 'vw-page'; c.dataset.p = i;
    c.style.width = W + 'px'; c.style.height = Math.round(W * vp1.height / vp1.width) + 'px';
    body.appendChild(c); cs.push(c);
  }
  const io = new IntersectionObserver(ents => ents.forEach(async en => {
    const c = en.target;
    if (!en.isIntersecting || c.dataset.done) return;
    c.dataset.done = '1';
    try {
      const pg = await doc.getPage(+c.dataset.p);
      const vp = pg.getViewport({ scale: W / pg.getViewport({ scale: 1 }).width * dpr });
      c.width = vp.width; c.height = vp.height; c.style.height = Math.round(vp.height / dpr) + 'px';
      await pg.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise;
    } catch (e) { if (VW === v) console.warn('página do PDF', e); }
  }), { root: body, rootMargin: '800px 0px' });
  cs.forEach(c => io.observe(c)); v.cleanup.push(() => io.disconnect());
}
function downloadAttachment(id, name, b) {
  const u = URL.createObjectURL(b), a = document.createElement('a');
  a.href = u; a.download = name; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(u), 120000);
}
async function openAttachment(id) {
  const name = (IX.items.get(id) || {}).n || '';
  const media = AUD.test(name) || VID.test(name);
  if (IMG.test(name) || PDF.test(name) || TXT.test(name) || media) {
    const { body, v } = openViewer(name);
    try {
      let src = null, blob = null;
      if (media && OFF.have[id] == null) src = (await itemLinks(id)).dl; // vídeo e áudio tocam direto do OneDrive
      else blob = IMG.test(name) ? await blobDoItem(id) : await attBlob(id);
      if (VW !== v) return;
      if (PDF.test(name)) return await showPdf(body, blob, v);
      if (TXT.test(name)) { const pre = document.createElement('pre'); pre.className = 'vw-txt'; pre.textContent = await blob.text(); body.replaceChildren(pre); return; }
      if (blob) { src = URL.createObjectURL(blob); v.cleanup.push(() => URL.revokeObjectURL(src)); }
      const m = document.createElement(IMG.test(name) ? 'img' : AUD.test(name) ? 'audio' : 'video');
      if (media) { m.controls = true; m.playsInline = true; m.autoplay = true; v.cleanup.push(() => { m.pause(); m.removeAttribute('src'); m.load(); }); }
      m.src = src; body.replaceChildren(m);
    } catch (e) {
      if (e instanceof Redirecting) return;
      if (VW === v) body.innerHTML = `<p class="err">Não foi possível abrir o anexo: ${esc(e.message)}</p>`;
    }
    return;
  }
  // Word, Excel e PowerPoint abrem no visualizador do Office na web (sem baixar);
  // os demais tipos (e os do Office sem internet) não têm como ser exibidos no navegador e são baixados.
  if (OFF.have[id] != null && !(OFFICE.test(name) && navigator.onLine)) {
    const b = await idb.get(id, 'att').catch(() => null);
    if (b) return downloadAttachment(id, name, b);
  }
  const w = window.open('', '_blank');
  try {
    const L = await itemLinks(id);
    const url = OFFICE.test(name) && L.web ? L.web : L.dl;
    if (w) w.location.href = url; else location.href = url;
  } catch (e) { if (w) w.close(); alert('Não foi possível abrir o anexo: ' + e.message); }
}

async function readNote(id) {
  if (!navigator.onLine) {
    const c = await idb.get('note:' + id).catch(() => null);
    if (c != null) { status('Sem internet: exibindo a cópia guardada no aparelho.'); return c; }
  }
  try {
    const txt = await g('/me/drive/items/' + encodeURIComponent(id) + '/content', { text: true });
    idb.set('note:' + id, txt).catch(() => { });
    if (OFF.have[id] != null) { OFF.have[id] = txt.length; OFF.stale.delete(id); offSave(); }
    return txt;
  } catch (e) {
    if (e instanceof Redirecting) throw e;
    const c = await idb.get('note:' + id).catch(() => null);
    if (c != null) { status('Sem conexão: exibindo a última cópia salva desta nota.'); return c; }
    throw e;
  }
}

/* ---------- Backlinks ---------- */
// Para cada nota, guarda a lista de destinos dos links que ela contém ("w:" wikilink, "m:" link Markdown).
const BL = { targets: new Map(), meta: new Map(), pending: new Set(), rev: null, running: false, vault: null };

function extractLinks(txt) {
  const out = new Set();
  const t = String(txt).replace(/```[\s\S]*?```/g, '').replace(/~~~[\s\S]*?~~~/g, '').replace(/`[^`\n]*`/g, '').replace(/%%[\s\S]*?%%/g, '');
  let m;
  const re = /\[\[([^\[\]\n]+?)\]\]/g;
  while ((m = re.exec(t))) { const f = parseLink(m[1]).file; if (f) out.add('w:' + f); }
  const re2 = /\]\(\s*(<[^>\n]+>|[^)\s]+)(?:\s+"[^"\n]*")?\s*\)/g;
  while ((m = re2.exec(t))) { const h = m[1].replace(/^<|>$/g, ''); if (h && !isExternal(h) && !h.startsWith('#')) out.add('m:' + h); }
  return [...out];
}

// Propriedades (frontmatter), tags e incorporações de cada nota, usadas pelas bases.
function extractMeta(txt) {
  const { fm, body } = splitFM(String(txt));
  let p = {};
  if (fm != null && window.jsyaml) { try { const y = jsyaml.load(fm, { schema: jsyaml.CORE_SCHEMA }); if (y && typeof y === 'object' && !Array.isArray(y)) p = y; } catch { } }
  const tags = new Set();
  const addTag = t => { t = String(t || '').trim().replace(/^#/, ''); if (t) tags.add(t); };
  for (const k of Object.keys(p)) if (/^tags?$/i.test(k)) { const v = p[k]; (Array.isArray(v) ? v : String(v ?? '').split(/[,\s]+/)).forEach(addTag); }
  const clean = body.replace(/```[\s\S]*?```/g, '').replace(/~~~[\s\S]*?~~~/g, '').replace(/`[^`\n]*`/g, '').replace(/%%[\s\S]*?%%/g, '');
  let m;
  const re = /(^|[\s(])#([\p{L}\p{N}_\-\/]*[\p{L}_\-\/][\p{L}\p{N}_\-\/]*)/gu;
  while ((m = re.exec(clean))) addTag(m[2]);
  const e = new Set(); const re2 = /!\[\[([^\[\]\n]+?)\]\]/g;
  while ((m = re2.exec(clean))) { const f = parseLink(m[1]).file; if (f) e.add(f); }
  return { p, t: [...tags], e: [...e] };
}
async function blLoad() {
  BL.targets.clear(); BL.meta.clear(); BL.pending.clear(); BL.rev = null; BL.vault = IX.vaultId;
  const d = await idb.get('bl:' + IX.vaultId).catch(() => null);
  if (d && d.v === 2) {
    for (const [id, t] of d.t || []) BL.targets.set(id, t);
    for (const [id, m] of d.m || []) BL.meta.set(id, m);
    for (const id of d.p || []) BL.pending.add(id);
  } // versão antiga (sem propriedades): todas as notas serão relidas uma vez
}
let blSaveT = null;
function blSave(now) {
  clearTimeout(blSaveT);
  const doIt = () => idb.set('bl:' + BL.vault, { v: 2, t: [...BL.targets], m: [...BL.meta], p: [...BL.pending] }).catch(() => { });
  if (now) return doIt();
  blSaveT = setTimeout(doIt, 1500);
}
function blMode() { return LS.get('blMode', 'wifi'); }
function blAllowed() {
  if (blMode() === 'off' || !navigator.onLine) return false;
  if (blMode() === 'wifi') { const c = navigator.connection; if (c && c.type && !['wifi', 'ethernet', 'unknown', 'other'].includes(c.type)) return false; }
  return true;
}
function blSchedule() {
  if (!IX.ready || BL.vault !== IX.vaultId) return;
  const live = new Set(IX.notes.map(n => n.id));
  for (const id of [...BL.targets.keys()]) if (!live.has(id)) { BL.targets.delete(id); BL.meta.delete(id); }
  for (const id of [...BL.pending]) if (!live.has(id)) BL.pending.delete(id);
  for (const id of live) if (!BL.targets.has(id) || !BL.meta.has(id)) BL.pending.add(id);
  BL.rev = null; blSave(); blRun();
}
function blNoteRead(id, txt) {
  if (BL.vault !== IX.vaultId) return;
  BL.targets.set(id, extractLinks(txt)); BL.meta.set(id, extractMeta(txt)); BL.pending.delete(id); BL.rev = null; blSave();
}
async function blRun() {
  if (BL.running || !BL.pending.size || !blAllowed()) { blProgress(); return; }
  BL.running = true;
  const vault = BL.vault;
  try {
    const queue = [...BL.pending];
    let n = 0;
    const worker = async () => {
      while (queue.length && blAllowed() && BL.vault === vault) {
        const id = queue.shift();
        if (!BL.pending.has(id)) continue;
        try {
          const txt = await g('/me/drive/items/' + encodeURIComponent(id) + '/content', { text: true });
          if (BL.vault !== vault) return;
          BL.targets.set(id, extractLinks(txt)); BL.meta.set(id, extractMeta(txt)); BL.pending.delete(id); BL.rev = null;
          if (++n % 50 === 0) { blSave(); blProgress(); }
        } catch (e) {
          if (e instanceof Redirecting) throw e;
          if (e.status === 404) { BL.pending.delete(id); BL.targets.delete(id); }
          else await sleep(3000);
        }
      }
    };
    await Promise.all([0, 1, 2, 3].map(worker));
  } catch (e) { console.warn('backlinks', e); }
  finally { BL.running = false; blSave(true); blProgress(true); }
}
/* ---------- Índice gravado pelo Obsidian do computador ----------
   O plugin "Índice do Leitor" grava em .leitor-indice/indice.json.gz os links, propriedades,
   tags e incorporações de cada nota. Uma entrada só é aproveitada quando o hash dela é igual
   ao que o OneDrive informa para a nota; as demais continuam sendo analisadas uma a uma. */
const IDX_PATH = '.leitor-indice/indice.json.gz';
const BG_TAG = 'atualizar-indice';
const idxUse = () => LS.get('idxUse', true);
const idxSigOf = j => (j.file && j.file.hashes && j.file.hashes.quickXorHash) || ((Date.parse(j.lastModifiedDateTime) || 0) + '|' + (j.size || 0));
const idxItemId = () => IX.byPath.get(norm(IDX_PATH)) || null;
function swCfgSave() {
  if (!IX.vaultId) return;
  idb.set('sw:cfg', { clientId: clientId(), scope: scopes(), vaultId: IX.vaultId, idxId: idxItemId() }).catch(() => { });
}
async function idxText(id) {
  const key = 'idxgz:' + IX.vaultId;
  let c = await idb.get(key).catch(() => null);
  if (navigator.onLine) {
    try {
      const j = await g('/me/drive/items/' + encodeURIComponent(id));
      const sig = idxSigOf(j);
      if (!c || c.sig !== sig) {
        status('Baixando o índice gravado pelo computador…');
        const r = await fetch(j['@microsoft.graph.downloadUrl'] || j['@content.downloadUrl']);
        if (!r.ok) throw new Error('HTTP ' + r.status);
        c = { sig, buf: await r.arrayBuffer(), t: Date.now() };
        idb.set(key, c).catch(() => { });
      }
    } catch (e) { if (e instanceof Redirecting) throw e; console.warn('índice do computador', e); }
  }
  if (!c) return null;
  const s = new Blob([c.buf]).stream().pipeThrough(new DecompressionStream('gzip'));
  return new Response(s).text();
}
let idxBusy = null;
function idxApply() {
  if (idxBusy) return idxBusy;
  idxBusy = (async () => {
    swCfgSave();
    if (!idxUse() || !IX.ready || BL.vault !== IX.vaultId || typeof DecompressionStream !== 'function') return 0;
    const id = idxItemId();
    if (!id) return 0;
    const need = IX.notes.filter(n => BL.pending.has(n.id) || !BL.targets.has(n.id) || !BL.meta.has(n.id));
    if (!need.length) return 0;
    const txt = await idxText(id);
    if (!txt) return 0;
    const d = JSON.parse(txt);
    if (!d || d.v !== 1 || !Array.isArray(d.n)) return 0;
    const porCaminho = new Map();
    for (const e of d.n) porCaminho.set(norm(e[0]), e);
    let n = 0;
    for (const note of need) {
      const e = porCaminho.get(norm(note.path)), it = IX.items.get(note.id);
      if (!e || !it) continue;
      // [caminho, hash, links, {p, t, e}, tamanho, data]
      const ok = it.h && e[1] ? it.h === e[1] : (it.s === e[4] && it.m > 0 && it.m <= d.t + 5 * 60e3);
      if (!ok) continue;
      BL.targets.set(note.id, e[2]); BL.meta.set(note.id, e[3]); BL.pending.delete(note.id); n++;
    }
    LS.set('idxInfo', { t: d.t, total: d.n.length, usadas: n, faltaram: need.length - n, quando: Date.now() });
    if (n) { BL.rev = null; await blSave(true); }
    return n;
  })().catch(e => { if (e instanceof Redirecting) throw e; console.warn('índice do computador', e); return 0; })
    .finally(() => { idxBusy = null; if (/^Baixando o índice/.test(($('#status') || {}).textContent || '')) status(''); idxProgress(); });
  return idxBusy;
}
function idxStatusText() {
  if (!idxUse()) return 'Desligado: as notas são analisadas uma a uma no celular.';
  if (typeof DecompressionStream !== 'function') return 'Este navegador não consegue abrir o índice compactado.';
  if (IX.ready && !idxItemId()) return 'O arquivo ' + IDX_PATH + ' não foi encontrado no vault. Ative o plugin "Índice do Leitor" no Obsidian do computador.';
  const i = LS.get('idxInfo');
  if (!i) return 'Ainda não usado.';
  const dt = x => new Date(x).toLocaleString('pt-BR', { dateStyle: 'short', timeStyle: 'short' });
  const q = (n, um, varios) => n.toLocaleString('pt-BR') + ' ' + (n === 1 ? um : varios);
  if (!i.usadas && !i.faltaram) return `Índice gravado pelo computador em ${dt(i.t)}, com ${q(i.total, 'nota', 'notas')}.`;
  return `Índice gravado pelo computador em ${dt(i.t)}. Última leitura em ${dt(i.quando)}: ${i.usadas.toLocaleString('pt-BR')}/${i.total.toLocaleString('pt-BR')} notas atualizadas` + (i.faltaram ? `; ${q(i.faltaram, 'nota', 'notas')} para analisar no celular.` : '.');
}
function idxProgress() { const el = $('#idxstatus'); if (el) el.textContent = idxStatusText(); }

/* Atualização em segundo plano (Periodic Background Sync): o service worker baixa o índice
   de tempos em tempos, com o aplicativo fechado. Só existe no Chrome e similares, com o app instalado. */
async function bgReg() {
  if (!('serviceWorker' in navigator) || location.protocol !== 'https:') return null;
  const reg = await Promise.race([navigator.serviceWorker.ready, sleep(3000).then(() => null)]);
  return reg && reg.periodicSync ? reg : null;
}
async function bgSet(on) {
  const reg = await bgReg();
  if (!reg) return 'Este navegador não oferece atualização em segundo plano. Ela existe no Chrome (e navegadores derivados) do Android, com o aplicativo instalado na tela inicial.';
  if (!on) { await reg.periodicSync.unregister(BG_TAG).catch(() => { }); LS.set('bgSync', false); return bgStatusText(); }
  let st = 'granted';
  try { st = (await navigator.permissions.query({ name: 'periodic-background-sync' })).state; } catch { }
  if (st !== 'granted') { LS.set('bgSync', false); return 'O navegador ainda não liberou a atualização em segundo plano. Instale o aplicativo na tela inicial (menu do Chrome, "Adicionar à tela inicial" ou "Instalar app") e abra-o por ali; o Chrome só libera o recurso para aplicativos instalados e usados com frequência. Depois, tente ligar de novo.'; }
  swCfgSave();
  await reg.periodicSync.register(BG_TAG, { minInterval: 4 * 3600e3 });
  LS.set('bgSync', true);
  return bgStatusText();
}
async function bgStatusText() {
  const reg = await bgReg().catch(() => null);
  if (!reg) return 'Não disponível neste navegador.';
  const tags = await reg.periodicSync.getTags().catch(() => []);
  const on = tags.includes(BG_TAG);
  const c = IX.vaultId ? await idb.get('idxgz:' + IX.vaultId).catch(() => null) : null;
  const ult = c && c.bg ? ` Último download em segundo plano: ${new Date(c.t).toLocaleString('pt-BR', { dateStyle: 'short', timeStyle: 'short' })}.` : '';
  return (on ? 'Ligada. O navegador decide o momento de cada atualização (em geral algumas vezes por dia, mais quando o celular está carregando e no Wi-Fi).' : 'Desligada.') + ult;
}

function blReverse() {
  if (BL.rev) return BL.rev;
  const rev = new Map();
  for (const [src, ts] of BL.targets) {
    if (!IX.items.has(src)) continue;
    for (const t of ts) {
      const id = t.startsWith('w:') ? resolve(t.slice(2), src) : resolveRelative(t.slice(2), src);
      if (!id || id === src) continue;
      let s = rev.get(id); if (!s) rev.set(id, s = new Set()); s.add(src);
    }
  }
  return BL.rev = rev;
}
function blStatusText() {
  const total = IX.notes.length, left = BL.pending.size;
  if (!left) return '';
  const done = Math.max(0, total - left);
  const why = blMode() === 'off' ? ' A análise está desligada em Configurações.' : !blAllowed() ? ' A análise continua quando o celular estiver no Wi-Fi.' : '';
  return `Análise das notas em andamento: ${done.toLocaleString('pt-BR')} de ${total.toLocaleString('pt-BR')}. A lista pode estar incompleta.${why}`;
}
function blHTML(id) {
  const ids = [...(blReverse().get(id) || [])].filter(x => IX.items.has(x))
    .sort((a, b) => IX.items.get(a).n.localeCompare(IX.items.get(b).n, 'pt-BR'));
  const st = blStatusText();
  return `<h2 class="sec">Backlinks (${ids.length})</h2>${ids.length ? `<ul class="list">${ids.map(id => noteLi(id)).join('')}</ul>` : '<p class="muted">Nenhuma nota do vault aponta para esta.</p>'}${st ? `<p class="muted">${esc(st)}</p>` : ''}`;
}
let blProgT = 0;
function blProgress(force) {
  if (force && !BL.pending.size && document.querySelector('.base-page') && /^#\/b\//.test(location.hash)) route();
  const box = document.getElementById('backlinks');
  if (box && currentNote && (force || Date.now() - blProgT > 1500)) { blProgT = Date.now(); box.innerHTML = blHTML(currentNote); }
  const cfg = document.getElementById('blstatus');
  if (cfg) cfg.textContent = blStatusText() || 'Todas as notas já foram analisadas.';
}
window.addEventListener('online', () => blRun());
if (navigator.connection && navigator.connection.addEventListener) navigator.connection.addEventListener('change', () => blRun());

/* ---------- Itens disponíveis offline ---------- */
// pins: { id: { att: bool } } para notas ou pastas; have: { id: tamanho } do que está guardado.
const OFF = { pins: {}, have: {}, stale: new Set(), running: false, vault: null, again: false };
async function offLoad() {
  OFF.vault = IX.vaultId; OFF.pins = LS.get('pins:' + IX.vaultId, {});
  const d = await idb.get('off:' + IX.vaultId).catch(() => null);
  OFF.have = (d && d.have) || {}; OFF.stale = new Set((d && d.stale) || []);
}
function offSave() {
  if (!OFF.vault) return;
  LS.set('pins:' + OFF.vault, OFF.pins);
  return idb.set('off:' + OFF.vault, { have: OFF.have, stale: [...OFF.stale] }).catch(() => { });
}
const offMode = () => LS.get('offMode', 'wifi');
function offAllowed() {
  if (!navigator.onLine) return false;
  if (offMode() === 'wifi') { const c = navigator.connection; if (c && c.type && !['wifi', 'ethernet', 'unknown', 'other'].includes(c.type)) return false; }
  return true;
}
const folderPrefix = fid => fid === IX.vaultId ? '' : norm(pathOf(fid)) + '/';
function offFolderPinFor(noteId) {
  const p = norm(pathOf(noteId));
  let best = null;
  for (const [id, pin] of Object.entries(OFF.pins)) {
    const it = IX.items.get(id); if (!it || !it.f) continue;
    const pre = folderPrefix(id);
    if (!pre || p.startsWith(pre)) { if (!best || (pin.att && !best.pin.att)) best = { id, pin }; }
  }
  return best;
}
function offRequired() {
  const req = new Map();
  const add = (id, att) => req.set(id, req.get(id) || att);
  for (const [id, pin] of Object.entries(OFF.pins)) {
    const it = IX.items.get(id); if (!it) continue;
    if (!it.f) { if (isMd(it.n) || isBase(it.n)) add(id, !!pin.att); continue; }
    const pre = folderPrefix(id);
    for (const n of IX.notes) if (!pre || norm(n.path).startsWith(pre)) add(n.id, !!pin.att);
  }
  return req;
}
function offDeps(txt, src) {
  const embeds = new Set(), atts = new Set();
  const t = String(txt).replace(/```[\s\S]*?```/g, '').replace(/`[^`\n]*`/g, '').replace(/%%[\s\S]*?%%/g, '');
  let m;
  const re = /(!?)\[\[([^\[\]\n]+?)\]\]/g;
  while ((m = re.exec(t))) {
    const L = parseLink(m[2]); if (!L.file) continue;
    const id = resolve(L.file, src); if (!id || id === src) continue;
    const n = (IX.items.get(id) || {}).n;
    if (isMd(n)) { if (m[1]) embeds.add(id); } else atts.add(id);
  }
  const re2 = /\]\(\s*(<[^>\n]+>|[^)\s]+)(?:\s+"[^"\n]*")?\s*\)/g;
  while ((m = re2.exec(t))) {
    const h = m[1].replace(/^<|>$/g, ''); if (!h || isExternal(h) || h.startsWith('#')) continue;
    const id = resolveRelative(h, src); if (!id) continue;
    if (!isMd((IX.items.get(id) || {}).n)) atts.add(id);
  }
  return { embeds, atts };
}
const offOk = id => OFF.have[id] != null && !OFF.stale.has(id);
async function pool(list, fn, n = 4) {
  const q = list.slice();
  await Promise.all(Array.from({ length: n }, async () => { while (q.length && offAllowed()) { const x = q.shift(); try { await fn(x); } catch (e) { if (e instanceof Redirecting) throw e; console.warn('offline', x, e); } } }));
}
async function offFetchText(id) {
  const txt = await g('/me/drive/items/' + encodeURIComponent(id) + '/content', { text: true });
  await idb.set('note:' + id, txt);
  OFF.have[id] = txt.length; OFF.stale.delete(id); blNoteRead(id, txt);
  return txt;
}
async function offFetchBlob(id) {
  const L = await itemLinks(id);
  const r = await fetch(L.dl); if (!r.ok) throw new Error('HTTP ' + r.status);
  const b = await r.blob();
  await idb.set(id, b, 'att');
  OFF.have[id] = b.size; OFF.stale.delete(id);
}
async function offRun() {
  if (!IX.ready || OFF.vault !== IX.vaultId) return;
  if (OFF.running) { OFF.again = true; return; }
  OFF.running = true; OFF.again = false;
  try {
    const req = offRequired();
    const keep = new Set(req.keys());
    let k = 0; const tick = () => { if (++k % 20 === 0) { offSave(); offProgress(); } };
    // 1. textos das notas escolhidas
    await pool([...req.keys()].filter(id => !offOk(id)), async id => { await offFetchText(id); tick(); });
    // 2. notas incorporadas e anexos
    const embeds = new Set(), atts = new Set();
    for (const [id, att] of req) {
      const txt = await idb.get('note:' + id).catch(() => null); if (txt == null) continue;
      const d = offDeps(txt, id);
      d.embeds.forEach(e => embeds.add(e));
      if (att) d.atts.forEach(a => atts.add(a));
    }
    embeds.forEach(e => keep.add(e)); atts.forEach(a => keep.add(a));
    await pool([...embeds].filter(id => !offOk(id)), async id => { await offFetchText(id); tick(); });
    await pool([...atts].filter(id => !offOk(id)), async id => { await offFetchBlob(id); tick(); }, 3);
    // 3. libera o que não é mais necessário
    for (const id of Object.keys(OFF.have)) {
      if (keep.has(id)) continue;
      const it = IX.items.get(id);
      if (!it || !isMd(it.n)) await idb.del(id, 'att').catch(() => { });
      delete OFF.have[id]; OFF.stale.delete(id);
    }
  } catch (e) { console.warn('offline', e); }
  finally { OFF.running = false; offSave(); offProgress(); if (OFF.again) offRun(); }
}
function offSummary() {
  const req = offRequired();
  let pend = 0; for (const id of req.keys()) if (!offOk(id)) pend++;
  let bytes = 0; for (const v of Object.values(OFF.have)) bytes += v;
  return { notes: req.size, pend, bytes };
}
function offStateText(kind, id) {
  const req = offRequired();
  if (kind === 'note') {
    if (!req.has(id)) return '';
    if (offOk(id)) return '✓ Guardada no aparelho.' + (OFF.running ? ' Atualizando anexos…' : '');
  } else {
    const pre = folderPrefix(id);
    const ids = IX.notes.filter(n => !pre || norm(n.path).startsWith(pre)).map(n => n.id).filter(x => req.has(x));
    if (!ids.length) return '';
    const left = ids.filter(x => !offOk(x)).length;
    if (!left && !OFF.running) return ids.length === 1 ? '✓ 1 nota guardada no aparelho.' : `✓ ${ids.length} notas guardadas no aparelho.`;
    if (!left) return `✓ ${ids.length} notas guardadas. Atualizando anexos…`;
    if (!offAllowed()) return `${ids.length - left} de ${ids.length} notas guardadas. O restante será baixado ${navigator.onLine ? 'no Wi-Fi' : 'quando houver internet'}.`;
    return `Baixando: ${ids.length - left} de ${ids.length} notas…`;
  }
  return offAllowed() ? 'Baixando…' : `Será baixada ${navigator.onLine ? 'no Wi-Fi' : 'quando houver internet'}.`;
}
function offBarHTML(kind, id) {
  const pin = OFF.pins[id];
  const v = pin ? (pin.att ? 'att' : 'txt') : '';
  const labels = kind === 'note' ? ['Não guardar no aparelho', 'Guardar no aparelho (só o texto)', 'Guardar no aparelho com anexos'] : ['Não guardar esta pasta no aparelho', 'Guardar as notas desta pasta (só textos)', 'Guardar as notas desta pasta com anexos'];
  let inh = '';
  if (kind === 'note') { const f = offFolderPinFor(id); if (f) inh = `Já é guardada pela pasta “${esc(IX.items.get(f.id).n || 'vault')}”${f.pin.att ? ', com anexos' : ''}. `; }
  return `<div class="offbar"><select data-off="${kind}" data-id="${esc(id)}">${['', 'txt', 'att'].map((o, i) => `<option value="${o}" ${v === o ? 'selected' : ''}>📥 ${labels[i]}</option>`).join('')}</select><div class="muted offinfo">${inh}${esc(offStateText(kind, id))}</div></div>`;
}
let offProgT = 0;
function offProgress() {
  if (Date.now() - offProgT < 700 && OFF.running) return; offProgT = Date.now();
  document.querySelectorAll('select[data-off]').forEach(sel => {
    const info = sel.parentElement.querySelector('.offinfo'); if (!info) return;
    const html = offBarHTML(sel.dataset.off, sel.dataset.id);
    const tmp = document.createElement('div'); tmp.innerHTML = html;
    info.innerHTML = tmp.querySelector('.offinfo').innerHTML;
  });
  const cfg = document.getElementById('offstatus');
  if (cfg) { const s = offSummary(); cfg.textContent = `${s.notes} ${s.notes === 1 ? 'nota escolhida' : 'notas escolhidas'}, ${(s.bytes / MB).toLocaleString('pt-BR', { maximumFractionDigits: 1 })} MB guardados${s.pend ? `, ${s.pend} ainda por baixar` : ''}.`; }
}
document.addEventListener('change', ev => {
  const sel = ev.target.closest && ev.target.closest('select[data-off]');
  if (!sel) return;
  const id = sel.dataset.id;
  if (!sel.value) delete OFF.pins[id]; else OFF.pins[id] = { att: sel.value === 'att' };
  offSave(); offProgT = 0; offProgress(); offRun();
});
window.addEventListener('online', () => offRun());
if (navigator.connection && navigator.connection.addEventListener) navigator.connection.addEventListener('change', () => offRun());

/* ---------- Edição de notas ---------- */
const canWrite = () => LS.get('canWrite', false) === true;
const TASK = /^(\s*(?:>\s*)*(?:[-*+]|\d+[.)])\s+\[)([ xX])(\])/;

async function gw(path, body, headers) {
  for (let i = 0; i < 2; i++) {
    let r;
    try { r = await fetch(GRAPH + path, { method: 'PUT', headers: { Authorization: 'Bearer ' + await token(), ...headers }, body }); }
    catch (e) { if (e instanceof Redirecting || e.offline) throw e; throw new Error('Sem conexão com o OneDrive. A alteração não foi gravada.'); }
    if (r.status === 401 && i === 0) { const t = LS.get('tok'); if (t) { t.exp = 0; LS.set('tok', t); } continue; }
    if (!r.ok) {
      let m = 'Erro ' + r.status; try { const j = await r.json(); m = (j.error && (j.error.message || j.error.code)) || m; } catch { }
      if (r.status === 403) m = 'O aplicativo não tem permissão para gravar no OneDrive. Ative a edição de notas em Configurações.';
      const e = new Error(m); e.status = r.status; throw e;
    }
    return r.json();
  }
}
async function readFresh(id) {
  const meta = await g('/me/drive/items/' + encodeURIComponent(id) + '?$select=id,eTag');
  const txt = await g('/me/drive/items/' + encodeURIComponent(id) + '/content', { text: true });
  return { txt, etag: meta.eTag };
}
async function writeNote(id, txt, etag, antes) {
  ctbProteger(id, txt, antes);
  await gw('/me/drive/items/' + encodeURIComponent(id) + '/content', txt, { 'Content-Type': 'text/plain; charset=utf-8', 'If-Match': etag });
  await idb.set('note:' + id, txt).catch(() => { });
  if (OFF.have[id] != null) { OFF.have[id] = txt.length; OFF.stale.delete(id); offSave(); }
  blNoteRead(id, txt);
}
// Lê a versão atual, aplica a alteração e grava; se a nota mudar no meio do caminho, tenta de novo.
async function modifyNote(id, fn) {
  for (let i = 0; i < 3; i++) {
    const { txt, etag } = await readFresh(id);
    const out = fn(txt);
    if (out == null || out === txt) return txt;
    try { await writeNote(id, out, etag, txt); return out; }
    catch (e) { if (e.status !== 412 || i === 2) throw e; }
  }
}
function taskLines(raw) {
  const lines = raw.split(/\r?\n/), out = [];
  let i = 0, fence = false;
  const fm = splitFM(raw).fm;
  if (fm != null) i = fm.split(/\r?\n/).length + 2;
  for (; i < lines.length; i++) {
    if (/^\s*(?:>\s*)*(```|~~~)/.test(lines[i])) { fence = !fence; continue; }
    if (!fence && TASK.test(lines[i])) out.push(i);
  }
  return out;
}
function wireTasks(art, id, raw) {
  const boxes = [...art.querySelectorAll('input[type=checkbox]')].filter(b => !b.closest('.transclusion'));
  const idx = taskLines(raw), lines = raw.split(/\r?\n/);
  if (!canWrite() || boxes.length !== idx.length) return;
  boxes.forEach((b, k) => {
    const ln = idx[k], expected = lines[ln];
    b.disabled = false; b.classList.add('task-edit');
    b.addEventListener('change', async () => {
      const want = b.checked;
      b.disabled = true;
      try {
        const out = await modifyNote(id, txt => {
          const eol = txt.includes('\r\n') ? '\r\n' : '\n';
          const L = txt.split(/\r?\n/);
          let at = L[ln] === expected ? ln : -1;
          if (at < 0) { const hits = L.map((l, j) => l === expected ? j : -1).filter(j => j >= 0); if (hits.length === 1) at = hits[0]; }
          if (at < 0) throw new Error('A nota foi alterada em outro lugar. Ela será recarregada; tente de novo.');
          L[at] = L[at].replace(TASK, (m0, a, c, z) => a + (want ? 'x' : ' ') + z);
          // nota recorrente: a caixa marcada é uma ocorrência; acerta as próximas e o Vencimento
          const t2 = L.join(eol), r = recAplicar(t2);
          return r ? r.txt : t2;
        });
        if (out != null && recRegra(fmGet(out, 'Recorrência'))) { const tid = String(fmGet(out, 'ID Todoist') ?? '').trim(); if (tid) tdStatus(tid, 'd:' + tarData(fmGet(out, TAR_VENC))); }
        toast(want ? 'Item marcado.' : 'Item desmarcado.');
        currentNote = null; viewNote(id);
      } catch (e) {
        if (e instanceof Redirecting) return;
        b.checked = !want; b.disabled = false; alert(e.message);
        if (/alterada/.test(e.message)) { currentNote = null; viewNote(id); }
      }
    });
  });
}
function editBarHTML(id) {
  if (!canWrite()) return '';
  return `<div class="editbar"><a href="#/editar/${encodeURIComponent(id)}">✎ Editar o texto da nota</a></div>`;
}
function appendHTML() {
  if (!canWrite()) return '';
  return `<details class="append"><summary>✎ Acrescentar anotação ao fim da nota</summary>
    <textarea id="apptext" rows="4" placeholder="Texto em Markdown; links [[assim]] funcionam."></textarea>
    <label class="muted"><input type="checkbox" id="appdate"> Iniciar com a data e a hora</label><br>
    <button class="btn" id="appsave">Acrescentar</button></details>`;
}
function wireAppend(id) {
  const btn = document.getElementById('appsave'); if (!btn) return;
  btn.onclick = async () => {
    let t = document.getElementById('apptext').value.trim();
    if (!t) return;
    if (document.getElementById('appdate').checked) {
      const d = new Date();
      t = `**${d.toLocaleDateString('pt-BR')} ${d.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' })}**: ` + t;
    }
    btn.disabled = true; btn.textContent = 'Gravando…';
    try {
      await modifyNote(id, txt => { const eol = txt.includes('\r\n') ? '\r\n' : '\n'; return txt.replace(/\s+$/, '') + eol + eol + t.replace(/\r?\n/g, eol) + eol; });
      toast('Anotação gravada no OneDrive.');
      currentNote = null; viewNote(id);
    } catch (e) { if (!(e instanceof Redirecting)) { alert(e.message); btn.disabled = false; btn.textContent = 'Acrescentar'; } }
  };
}
async function viewEditor(id) {
  const it = IX.items.get(id);
  if (!it) return showError(new Error('Nota não encontrada no índice.'));
  setTitle('Editando: ' + it.n.replace(/\.md$/i, ''));
  if (!canWrite()) { view().innerHTML = '<p>A edição de notas está desativada. Ative-a em <a href="#/config">Configurações</a>.</p>'; return; }
  view().innerHTML = '<p class="muted">Carregando a versão atual da nota…</p>';
  let cur;
  try { cur = await readFresh(id); } catch (e) { if (!(e instanceof Redirecting)) showError(e); return; }
  view().innerHTML = `<textarea id="ed" class="editor" spellcheck="true"></textarea>
    <p><button class="btn" id="edsave">Salvar no OneDrive</button> <button class="btn sec" id="edcancel">Cancelar</button></p>
    <p class="muted">Se a nota for alterada em outro lugar enquanto você edita, o aplicativo avisa em vez de sobrescrever.</p>`;
  const ed = $('#ed'); ed.value = cur.txt;
  $('#edcancel').onclick = () => { location.hash = noteHref(id); };
  $('#edsave').onclick = async () => {
    const b = $('#edsave'); b.disabled = true; b.textContent = 'Salvando…';
    const eol = cur.txt.includes('\r\n') ? '\r\n' : '\n';
    try {
      await writeNote(id, ed.value.replace(/\r?\n/g, eol), cur.etag, cur.txt);
      toast('Nota salva no OneDrive.'); currentNote = null; location.hash = noteHref(id);
    } catch (e) {
      if (e instanceof Redirecting) return;
      b.disabled = false; b.textContent = 'Salvar no OneDrive';
      if (e.status === 412) alert('A nota foi alterada em outro lugar depois que você começou a editar. Para não perder nada, copie o seu texto, toque em Cancelar, reabra a edição e aplique de novo as mudanças.');
      else alert(e.message);
    }
  };
}
function toast(msg) {
  let t = document.getElementById('toast');
  if (!t) { t = document.createElement('div'); t.id = 'toast'; document.body.appendChild(t); }
  t.textContent = msg; t.classList.add('on'); clearTimeout(t._h); t._h = setTimeout(() => t.classList.remove('on'), 2500);
}

/* ---------- Recorrência (mesmo código no plugin Tarefas e no Leitor do Vault) ----------
   A tarefa recorrente tem a propriedade "Recorrência" (regra) e "Datas da recorrência" (datas escolhidas no
   calendário). No corpo, a seção "## Recorrências" recebe aos poucos uma caixa para cada ocorrência, com Valor
   e Comprovante; a caixa marcada ganha "Feito em". O Vencimento é sempre a primeira ocorrência não feita. */
const REC_N = 3; // caixas em aberto exibidas no corpo
const REC_PASSO = { semanal: [0, 7], quinzenal: [0, 14], mensal: [1, 0], bimestral: [2, 0], trimestral: [3, 0], semestral: [6, 0], anual: [12, 0] };
const REC_TITULO = '## Recorrências';
const recISO = d => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
const recBR = iso => iso.slice(8, 10) + '/' + iso.slice(5, 7) + '/' + iso.slice(0, 4);
const recDeBR = br => br.slice(6, 10) + '-' + br.slice(3, 5) + '-' + br.slice(0, 2);
function recRegra(v) { const t = String((Array.isArray(v) ? v[0] : v) || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().trim(); return t && t !== 'nenhuma' ? t : ''; }
function recDatas(v) { return [...new Set((v == null ? [] : Array.isArray(v) ? v : [v]).map(x => { if (x instanceof Date) return isNaN(x) ? '' : x.toISOString().slice(0, 10); const m = /^(\d{4}-\d{2}-\d{2})/.exec(String(x)); return m ? m[1] : ''; }).filter(Boolean))].sort(); }
// i-ésima data da regra a partir da âncora (calculada sempre da âncora, para o dia 31 não "escorregar")
function recEnesima(ancora, regra, i) {
  const p = REC_PASSO[regra]; if (!p) return null;
  const [a, m, d] = ancora.split('-').map(Number);
  if (p[1]) { const x = new Date(a, m - 1, d + p[1] * i); return recISO(x); }
  const mes = m - 1 + p[0] * i, ult = new Date(a, mes + 1, 0).getDate();
  return recISO(new Date(a, mes, Math.min(d, ult)));
}
// datas da regra de "ancora" até "ate" (inclusive)
function recSerie(ancora, regra, ate) { const out = []; if (!REC_PASSO[regra]) return out; for (let i = 0; i < 1000; i++) { const x = recEnesima(ancora, regra, i); if (x > ate) break; out.push(x); } return out; }
function recMais12(hoje) { const [a, m, d] = hoje.split('-').map(Number); return recISO(new Date(a + 1, m - 1, d)); }
const REC_LINHA = /^(\s*[-*+]\s+\[)([ xX])(\]\s+)(\d{2}\/\d{2}\/\d{4})(.*)$/;
// processa o texto da nota; devolve { txt, venc, datas }
function recProcessar(txt, hoje, regra, datas) {
  const eol = txt.includes('\r\n') ? '\r\n' : '\n';
  const fmM = /^﻿?---[ \t]*\r?\n[\s\S]*?\r?\n---[ \t]*(\r?\n|$)/.exec(txt);
  const cab = fmM ? fmM[0] : '', corpo = txt.slice(cab.length);
  const L = corpo.split(/\r?\n/);
  let ini = L.findIndex(l => /^##\s+Recorr[eê]ncias\s*$/i.test(l));
  // regra: o plano cobre sempre os próximos 12 meses
  datas = recDatas(datas);
  if (REC_PASSO[regra] && datas.length) {
    // continua a partir da última data; nas regras por mês, usa o maior dia das últimas datas (31 não vira 28)
    const ult = datas[datas.length - 1];
    const anc = REC_PASSO[regra][0] ? ult.slice(0, 8) + String(Math.max(...datas.slice(-3).map(x => +x.slice(8)))).padStart(2, '0') : ult;
    for (const x of recSerie(anc, regra, recMais12(hoje))) if (x > ult && !datas.includes(x)) datas.push(x);
    datas.sort();
  }
  let fim = L.length, linhas = [], outras = [];
  if (ini >= 0) {
    for (let j = ini + 1; j < L.length; j++) if (/^#{1,2}\s/.test(L[j])) { fim = j; break; }
    for (let j = ini + 1; j < fim; j++) {
      const m = REC_LINHA.exec(L[j]);
      if (m) linhas.push({ iso: recDeBR(m[4]), feita: m[2] !== ' ', m }); else if (L[j].trim()) outras.push(L[j]);
    }
  }
  const feitas = new Set(linhas.filter(x => x.feita).map(x => x.iso));
  // caixas em aberto de datas tiradas do calendário saem; as feitas ficam como registro
  linhas = linhas.filter(x => x.feita || datas.includes(x.iso));
  const plano = datas.filter(x => !feitas.has(x));
  const presentes = new Set(linhas.map(x => x.iso));
  for (const x of plano.slice(0, REC_N)) if (!presentes.has(x)) { linhas.push({ iso: x, feita: false, nova: true }); presentes.add(x); }
  const sai = linhas.sort((a, b) => a.iso.localeCompare(b.iso)).map(x => {
    if (x.nova) return '- [ ] ' + recBR(x.iso) + ' · Valor: · Comprovante:';
    let resto = x.m[5].replace(/\s*·\s*Feito em \d{2}\/\d{2}\/\d{4}\s*$/, '');
    if (x.feita) resto += ' · Feito em ' + recBR(hoje);
    if (x.feita && /Feito em \d{2}\/\d{2}\/\d{4}/.test(x.m[5])) resto = x.m[5];
    return x.m[1] + x.m[2] + x.m[3] + x.m[4] + resto;
  });
  const secao = [REC_TITULO, ...sai, ...outras];
  let novo;
  if (ini >= 0) novo = [...L.slice(0, ini), ...secao, ...(fim < L.length ? [''] : []), ...L.slice(fim)];
  else { const base = L.slice(); while (base.length && !base[base.length - 1].trim()) base.pop(); novo = [...base, '', ...secao, '']; }
  if (ini >= 0 && fim === L.length && novo[novo.length - 1] !== '') novo.push('');
  const aberta = linhas.filter(x => !x.feita).map(x => x.iso).sort()[0] || plano[0] || '';
  return { txt: cab + novo.join(eol), venc: aberta, datas };
}
// marca como feita a ocorrência da data (ou a primeira em aberto)
function recMarcar(txt, iso) {
  const eol = txt.includes('\r\n') ? '\r\n' : '\n', L = txt.split(/\r?\n/);
  let alvo = -1, primeira = -1, dentro = false;
  for (let j = 0; j < L.length; j++) {
    if (/^##\s+Recorr[eê]ncias\s*$/i.test(L[j])) { dentro = true; continue; }
    if (dentro && /^#{1,2}\s/.test(L[j])) break;
    const m = dentro && REC_LINHA.exec(L[j]);
    if (m && m[2] === ' ') { if (primeira < 0) primeira = j; if (recDeBR(m[4]) === iso) { alvo = j; break; } }
  }
  const j = alvo >= 0 ? alvo : primeira; if (j < 0) return txt;
  L[j] = L[j].replace(REC_LINHA, (s, a, b, c, d, e) => a + 'x' + c + d + e);
  return L.join(eol);
}

/* ---------- Tarefas (notas da pasta de tarefas do plugin Tarefas, Obsidian e Todoist) ----------
   O botão Tarefas da página inicial lista todas as notas com Tipo de nota [[@Tarefa]]. Marcar a caixa grava na nota
   "Status da tarefa": "[[@Tarefa @Concluída]]" (e a Data de conclusão, se vazia); desmarcar volta a "em aberto". */
const TAR_CONCLUIDA = '[[@Tarefa @Concluída]]';
const TAR_PROP = 'Status da tarefa', TAR_CONC = 'Data de conclusão', TAR_VENC = 'Vencimento';
// Tarefa é a nota cuja propriedade "Tipo de nota" contém o link [[@Tarefa]] (o prefixo ! no nome é só convenção);
// as concluídas e canceladas pelo plugin (Tipo de nota Concluída ou Cancelada) entram no grupo fechado.
const TAR_TIPO = '@tarefa';
function tarEhTarefa(id) {
  const p = (BL.meta.get(id) || {}).p || {};
  for (const k of Object.keys(p)) if (fold(k).trim() === 'tipo de nota') {
    const v = p[k];
    const tipos = (Array.isArray(v) ? v : [v]).map(x => fold(String(x ?? '').replace(/\[\[|\]\]/g, '').split('|')[0]).trim());
    if (tipos.includes(TAR_TIPO)) return true;
    // tarefas já processadas pelo plugin Tarefas: Tipo de nota Concluída ou Cancelada, com Status da tarefa
    return Object.keys(p).some(k2 => fold(k2).trim() === 'status da tarefa') && tipos.some(t => /^(concluida|cancelada)$/.test(t.replace(/^@\s*/, '')));
  }
  return false;
}
// pastas fora da busca de tarefas (modelos de nota também têm Tipo de nota @Tarefa)
const TAR_EXCLUIR = ['800 Modelos'];
const tarFora = n => TAR_EXCLUIR.some(x => { const k = norm(x) + '/'; return norm(n.path).startsWith(k); });
const tarIds = () => IX.notes.filter(n => !n.base && !tarFora(n) && tarEhTarefa(n.id)).map(n => n.id);
// Notas a reler para atualizar o painel: as que já constam como tarefa e as que seguem a convenção do ! no nome.
const tarCandidatas = () => IX.notes.filter(n => !n.base && !tarFora(n) && (n.name.startsWith('!') || tarEhTarefa(n.id))).map(n => n.id);
const tarTexto = v => (Array.isArray(v) ? v[0] : v) == null ? '' : String(Array.isArray(v) ? v[0] : v);
function tarStatus(v) {
  const t = fold(tarTexto(v).replace(/\[\[|\]\]/g, '').split('|')[0]);
  return /conclu/.test(t) ? 'c' : /cancel/.test(t) ? 'x' : 'a';
}
const tarData = v => { if (v instanceof Date) return isNaN(v) ? '' : v.toISOString().slice(0, 10); const m = /^(\d{4}-\d{2}-\d{2})/.exec(tarTexto(v)); return m ? m[1] : ''; };
const tarHoje = () => { const h = new Date(); return h.getFullYear() + '-' + String(h.getMonth() + 1).padStart(2, '0') + '-' + String(h.getDate()).padStart(2, '0'); };
const tarBR = iso => iso ? iso.slice(8, 10) + '/' + iso.slice(5, 7) + '/' + iso.slice(0, 4) : '';
function tarInfo(id) {
  const p = (BL.meta.get(id) || {}).p || {};
  const nm = (IX.items.get(id) || {}).n || '';
  return { id, nome: nm.replace(/\.md$/i, ''), st: tarStatus(p[TAR_PROP]), venc: tarData(p[TAR_VENC]), conc: tarData(p[TAR_CONC]), rec: !!recRegra(p['Recorrência']) };
}
function tarLi(t) {
  const hoje = tarHoje();
  const extra = t.st === 'a' ? (t.venc ? `<span class="tar-venc${t.venc < hoje ? ' atraso' : ''}">vence ${tarBR(t.venc)}</span>` : '') : (t.conc ? `<span class="tar-venc">${t.st === 'c' ? 'concluída' : 'cancelada'} em ${tarBR(t.conc)}</span>` : (t.st === 'x' ? '<span class="tar-venc">cancelada</span>' : ''));
  return `<li class="tar tar-${t.st}"><input type="checkbox" data-tar="${esc(t.id)}" ${t.st !== 'a' ? 'checked' : ''} ${t.st === 'x' ? 'disabled' : ''} aria-label="${t.rec && t.st === 'a' ? 'Registrar a ocorrência' : 'Concluir'}"><a href="${noteHref(t.id)}">${t.rec ? '<span title="Tarefa recorrente">🔁 </span>' : ''}${esc(t.nome)}${extra}</a></li>`;
}
function tarHTML() {
  const ts = tarIds().map(tarInfo);
  if (!ts.length) return `<p class="muted">${tarRefresh ? 'Procurando tarefas…' : 'Nenhuma nota com Tipo de nota @Tarefa.'}</p>`;
  const abertas = ts.filter(t => t.st === 'a').sort((a, b) => (a.venc || '9999') .localeCompare(b.venc || '9999') || a.nome.localeCompare(b.nome, 'pt-BR'));
  const feitas = ts.filter(t => t.st !== 'a').sort((a, b) => (b.conc || '').localeCompare(a.conc || '') || a.nome.localeCompare(b.nome, 'pt-BR'));
  const aviso = canWrite() ? '' : '<p class="muted">Para marcar tarefas, ative a edição de notas em <a href="#/config">Configurações</a>.</p>';
  return `<h2 class="sec">Tarefas em aberto (${abertas.length})</h2>${aviso}
    <ul class="list tarlist">${abertas.map(tarLi).join('') || '<li class="muted" style="padding:10px 4px">Nenhuma tarefa em aberto.</li>'}</ul>
    ${feitas.length ? `<details class="tarfeitas"><summary>Concluídas e canceladas (${feitas.length})</summary><ul class="list tarlist">${feitas.map(tarLi).join('')}</ul></details>` : ''}`;
}
// Troca (ou cria) uma propriedade no frontmatter, removendo os itens de lista que ela tinha.
function fmSet(txt, key, val) {
  const eol = txt.includes('\r\n') ? '\r\n' : '\n';
  const m = /^(﻿?---[ \t]*\r?\n)([\s\S]*?)(\r?\n---[ \t]*(?:\r?\n|$))/.exec(txt);
  const linha = String(val).startsWith('\n') ? key + ':' + String(val).replace(/\n/g, eol) : key + ': ' + val;
  if (!m) return '---' + eol + linha + eol + '---' + eol + txt;
  const L = m[2].split(/\r?\n/), re = new RegExp('^' + key.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\s*:');
  const i = L.findIndex(l => re.test(l));
  if (i < 0) L.push(linha);
  else { let j = i + 1; while (j < L.length && /^\s*-(\s|$)/.test(L[j])) j++; L.splice(i, j - i, linha); }
  return m[1] + L.join(eol) + m[3] + txt.slice(m[0].length);
}
function fmGet(txt, key) { const { fm } = splitFM(txt); if (fm == null) return undefined; try { const y = jsyaml.load(fm, { schema: jsyaml.CORE_SCHEMA }); return y && y[key]; } catch { return undefined; } }
const TAR_TIPO_LINHAS = '\n  - "[[@Tarefa]]"';
function tarReabrirTxt(txt) { let t = fmSet(txt, TAR_PROP, 'em aberto'); t = fmSet(t, TAR_CONC, ''); return fmSet(t, 'Tipo de nota', TAR_TIPO_LINHAS); }
// processa a recorrência da nota; devolve o texto novo e o vencimento (ou null, se a nota não é recorrente)
function recAplicar(txt, feito) {
  const regra = recRegra(fmGet(txt, 'Recorrência'));
  if (!regra || tarStatus(fmGet(txt, TAR_PROP)) !== 'a') return null;
  const antes = recDatas(fmGet(txt, 'Datas da recorrência'));
  const r = recProcessar(txt, feito || tarHoje(), regra, antes);
  let t = r.txt;
  if (r.venc !== tarData(fmGet(t, TAR_VENC))) t = fmSet(t, TAR_VENC, r.venc);
  if (r.datas.length && JSON.stringify(r.datas) !== JSON.stringify(antes)) t = fmSet(t, 'Datas da recorrência', '\n' + r.datas.map(x => '  - ' + x).join('\n'));
  return { txt: t, venc: r.venc };
}
let tarRefresh = null;
async function tarShow(box) {
  const pinta = () => { if (!box.isConnected) return; const o = (box.querySelector('details.tarfeitas') || {}).open; box.innerHTML = tarHTML(); if (o) box.querySelector('details.tarfeitas').open = true; tarWire(box); };
  pinta();
  if (!navigator.onLine || tarRefresh) return;
  // relê as notas de tarefa para mostrar o status atual (o índice pode estar defasado)
  const ids = tarCandidatas();
  if (!ids.length) return;
  const st = document.createElement('p'); st.className = 'muted'; st.textContent = 'Atualizando as tarefas…'; box.appendChild(st);
  const q = ids.slice(), um = async () => { while (q.length) { const id = q.shift(); try { const txt = await g('/me/drive/items/' + encodeURIComponent(id) + '/content', { text: true }); idb.set('note:' + id, txt).catch(() => { }); blNoteRead(id, txt); } catch (e) { if (e instanceof Redirecting) throw e; } } };
  tarRefresh = Promise.all([um(), um(), um(), um()])
    .catch(() => { }).then(() => tdImport(true)).catch(() => { }).finally(() => { tarRefresh = null; pinta(); });
}
function tarWire(box) {
  box.querySelectorAll('input[data-tar]').forEach(b => {
    if (b.disabled) return;
    if (!canWrite()) { b.addEventListener('click', ev => { ev.preventDefault(); toast('Ative a edição de notas em Configurações para marcar tarefas.'); }); return; }
    b.addEventListener('change', async () => {
      const id = b.dataset.tar, want = b.checked;
      b.disabled = true;
      if (want && tarInfo(id).rec) {
        try {
          let venc = '';
          const out = await modifyNote(id, txt => { const r = recAplicar(recMarcar(txt, tarData(fmGet(txt, TAR_VENC))), tarHoje()); if (!r) return null; venc = r.venc; return r.txt; });
          if (out != null) { blNoteRead(id, out); const tid = String(fmGet(out, 'ID Todoist') ?? '').trim(); if (tid) tdStatus(tid, 'd:' + venc); }
          toast(venc ? 'Ocorrência registrada. Próxima: ' + tarBR(venc) + '.' : 'Ocorrência registrada.');
        } catch (e) { if (!(e instanceof Redirecting)) alert(e.message); }
        b.disabled = false; tarShow(box); return;
      }
      try {
        const out = await modifyNote(id, txt => {
          let t = fmSet(txt, TAR_PROP, want ? '"' + TAR_CONCLUIDA + '"' : 'em aberto');
          if (want && !tarData(fmGet(t, TAR_CONC))) t = fmSet(t, TAR_CONC, tarHoje());
          if (!want) t = tarReabrirTxt(t);
          return t;
        });
        if (out != null) { blNoteRead(id, out); const tid = String(fmGet(out, 'ID Todoist') ?? '').trim(); if (tid) tdStatus(tid, want ? 'c' : 'a'); }
        toast(want ? 'Tarefa concluída.' : 'Tarefa reaberta.');
      } catch (e) { if (e instanceof Redirecting) return; b.checked = !want; alert(e.message); }
      b.disabled = false;
      tarShow(box);
    });
  });
}

/* ---------- Tarefas novas do Todoist viram notas no vault (mesmo com o computador desligado) ----------
   O token e a pasta vêm da configuração do plugin Tarefas (Obsidian e Todoist), guardada no próprio vault.
   A nota é criada no mesmo modelo do plugin, com o ID Todoist; quando o Obsidian do computador abrir,
   o plugin reconhece a nota pelo ID, completa etiquetas, projetos e pessoas e não cria outra. */
const TD_CFG = '.obsidian/plugins/tarefas-obsidian-todoist/data.json';
const TD_API = 'https://api.todoist.com/api/v1';
let tdBusy = null, tdCfgCache = null;
async function tdCfg() {
  if (tdCfgCache && Date.now() - tdCfgCache.t < 300e3) return tdCfgCache.c;
  const cfgId = IX.byPath.get(norm(TD_CFG));
  if (!cfgId) return null;
  const c = JSON.parse(await g('/me/drive/items/' + encodeURIComponent(cfgId) + '/content', { text: true }));
  tdCfgCache = { c, t: Date.now() }; return c;
}
// Concluir ou reabrir no Todoist. Sem conexão, fica pendente e é enviado na próxima vez.
const tdPend = () => LS.get('tdPend:' + IX.vaultId, {});
async function tdPost(token, caminho, corpo) {
  const r = await fetch(TD_API + caminho, { method: 'POST', headers: Object.assign({ Authorization: 'Bearer ' + token }, corpo ? { 'Content-Type': 'application/json' } : {}), body: corpo ? JSON.stringify(corpo) : undefined });
  if (!r.ok && r.status !== 404) throw new Error('Todoist ' + r.status);
}
// v: 'c' concluir, 'a' reabrir, 'd:AAAA-MM-DD' mudar o vencimento, 'r:AAAA-MM-DD' reabrir e mudar o vencimento
async function tdEnviar(token, id, v) {
  const t = '/tasks/' + encodeURIComponent(id);
  if (v === 'c') return tdPost(token, t + '/close');
  if (v === 'a' || v.startsWith('r:')) await tdPost(token, t + '/reopen');
  if (v.startsWith('d:') || v.startsWith('r:')) { const d = v.slice(2); await tdPost(token, t, d ? { due_date: d } : { due_string: 'no date' }); }
}
async function tdStatus(id, v) {
  const p = tdPend(); p[id] = v; LS.set('tdPend:' + IX.vaultId, p);
  try { await tdPendentes(); } catch (e) { console.warn('todoist status', e); }
}
async function tdPendentes() {
  const p = tdPend(); if (!Object.keys(p).length || !navigator.onLine) return;
  const cfg = await tdCfg(); if (!cfg || !cfg.token) return;
  for (const [id, v] of Object.entries(p)) { await tdEnviar(cfg.token, id, v); const q = tdPend(); if (q[id] === v) { delete q[id]; LS.set('tdPend:' + IX.vaultId, q); } }
}
const tdNomeArquivo = s => String(s).replace(/[\\/:*?"<>|#^\[\]]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 150);
const tdDoTodoist = s => String(s || '').replace(/＠/g, '@').replace(/＃/g, '#');
const tdData = v => { const m = /^(\d{4}-\d{2}-\d{2})/.exec(String(v || '')); return m ? m[1] : ''; };
function tdIdsConhecidos() {
  const ids = new Set(LS.get('tdCriadas:' + IX.vaultId, []));
  for (const [, m] of BL.meta) { const v = m && m.p && m.p['ID Todoist']; if (v != null && v !== '') ids.add(String(v).trim()); }
  return ids;
}
function tdNotaComId(id) { for (const [nid, m] of BL.meta) if (m && m.p && String(m.p['ID Todoist'] ?? '').trim() === id && IX.items.has(nid)) return nid; return null; }
async function tdTarefas(token) {
  const out = []; let cursor = null;
  for (let i = 0; i < 20; i++) {
    let r;
    try { r = await fetch(TD_API + '/tasks?limit=200' + (cursor ? '&cursor=' + encodeURIComponent(cursor) : ''), { headers: { Authorization: 'Bearer ' + token } }); }
    catch (e) { throw new Error('Não foi possível consultar o Todoist (sem conexão ou acesso bloqueado pelo navegador).'); }
    if (!r.ok) throw new Error('O Todoist respondeu com erro ' + r.status + '.');
    const j = await r.json();
    out.push(...(Array.isArray(j) ? j : j.results || []));
    cursor = j.next_cursor; if (!cursor) break;
  }
  return out;
}
function tdNota(it, nome, paiNome) {
  const q = x => JSON.stringify(String(x));
  const venc = it.due ? tdData(it.due.date) : '';
  return ['---', 'aliases:', 'Tipo de nota:', '  - "[[@Tarefa]]"',
    'Data de criação: ' + (tdData(it.added_at) || tarHoje()), 'Data de início: ', 'Vencimento: ' + venc, 'Data de conclusão: ',
    paiNome ? 'Projetos:\n  - ' + q('[[' + paiNome + ']]') : 'Projetos:', 'Pessoas:', 'Status da tarefa: em aberto', 'tags:',
    'ID Todoist: ' + q(it.id), '---', '', '# [[' + nome + ']]', '', ''].join('\n');
}
function tdImport(aviso) {
  if (tdBusy) return tdBusy;
  if (!IX.ready || !canWrite() || !navigator.onLine) return Promise.resolve(0);
  if (!aviso && Date.now() - LS.get('tdLast', 0) < 60e3) return Promise.resolve(0);
  tdBusy = (async () => {
    LS.set('tdLast', Date.now());
    tdCfgCache = null;
    const cfg = await tdCfg();
    if (!cfg || !cfg.token) return 0;
    await tdPendentes().catch(e => console.warn('todoist status', e));
    const pasta = cfg.pasta || 'Tarefas', fid = folderByPath(pasta);
    if (!fid) return 0;
    const conhecidos = tdIdsConhecidos();
    for (const k of Object.keys(cfg.mapa || {})) conhecidos.add(String(k));
    const ativas = (await tdTarefas(cfg.token)).filter(it => !it.checked && !it.is_deleted);
    // tarefas reabertas no Todoist: a nota concluída ou cancelada volta a ficar em aberto
    let reabertas = 0;
    const pend = tdPend();
    for (const it of ativas) {
      const tid = String(it.id); if (pend[tid] || (it.due && it.due.is_recurring)) continue;
      const nid = tdNotaComId(tid); if (!nid) continue;
      if (tarStatus(((BL.meta.get(nid) || {}).p || {})[TAR_PROP]) === 'a') continue;
      const out = await modifyNote(nid, txt => tarStatus(fmGet(txt, TAR_PROP)) === 'a' ? null : tarReabrirTxt(txt));
      if (out != null) { blNoteRead(nid, out); reabertas++; }
    }
    let ocorr = 0;
    const ativasIds = new Set(ativas.map(it => String(it.id)));
    for (const [nid, m] of BL.meta) {
      const pp = (m && m.p) || {}, tid = String(pp['ID Todoist'] ?? '').trim();
      if (!tid || ativasIds.has(tid) || pend[tid] || !recRegra(pp['Recorrência']) || tarStatus(pp[TAR_PROP]) !== 'a' || !IX.items.has(nid)) continue;
      let it; try { const r = await fetch(TD_API + '/tasks/' + encodeURIComponent(tid), { headers: { Authorization: 'Bearer ' + cfg.token } }); if (!r.ok) continue; it = await r.json(); } catch { continue; }
      if (!it || !it.checked || it.is_deleted) continue;
      let venc = '';
      const out = await modifyNote(nid, txt => { const r = recAplicar(recMarcar(txt, tarData(fmGet(txt, TAR_VENC))), tdData(it.completed_at) || tarHoje()); if (!r) return null; venc = r.venc; return r.txt; });
      if (out != null) { blNoteRead(nid, out); await tdStatus(tid, 'r:' + venc); ocorr++; }
    }
    if (ocorr) toast(ocorr === 1 ? '1 ocorrência de tarefa recorrente feita no Todoist foi registrada.' : ocorr + ' ocorrências de tarefas recorrentes feitas no Todoist foram registradas.');
    if (reabertas) toast(reabertas === 1 ? '1 tarefa reaberta no Todoist voltou a ficar em aberto.' : reabertas + ' tarefas reabertas no Todoist voltaram a ficar em aberto.');
    const novas = ativas.filter(it => !conhecidos.has(String(it.id)));
    if (!novas.length) return reabertas;
    // as tarefas-mãe antes das filhas
    const ids = new Set(novas.map(i => String(i.id))), ordem = [], visto = new Set();
    const por = it => { if (visto.has(it.id)) return; visto.add(it.id); const p = it.parent_id && ids.has(String(it.parent_id)) ? novas.find(x => String(x.id) === String(it.parent_id)) : null; if (p) por(p); ordem.push(it); };
    novas.forEach(por);
    const criadas = LS.get('tdCriadas:' + IX.vaultId, []), nomes = new Map();
    let n = 0;
    for (const it of ordem) {
      const base = tdNomeArquivo(tdDoTodoist(it.content).replace(/^!\s*/, ''));
      if (!base) continue;
      const nome = '!' + base;
      // já existe nota com esse nome: provavelmente o Obsidian já a criou e o OneDrive ainda não trouxe a configuração
      if (childByName(fid, nome + '.md')) continue;
      let paiNome = '';
      if (it.parent_id) {
        const pid = String(it.parent_id);
        if (nomes.has(pid)) paiNome = nomes.get(pid);
        else { const nid = tdNotaComId(pid); if (nid) paiNome = IX.items.get(nid).n.replace(/\.md$/i, ''); }
      }
      const txt = tdNota(it, nome, paiNome);
      const r = await gw('/me/drive/items/' + encodeURIComponent(fid) + ':/' + encodeURIComponent(nome + '.md') + ':/content?@microsoft.graph.conflictBehavior=fail', txt, { 'Content-Type': 'text/plain; charset=utf-8' });
      IX.items.set(r.id, itemRec(r, fid)); ixRebuild();
      idb.set('note:' + r.id, txt).catch(() => { }); blNoteRead(r.id, txt);
      nomes.set(String(it.id), nome); criadas.push(String(it.id)); n++;
    }
    LS.set('tdCriadas:' + IX.vaultId, criadas.slice(-500));
    if (n) { await ixSave(); toast(n === 1 ? '1 tarefa do Todoist foi criada no vault.' : n + ' tarefas do Todoist foram criadas no vault.'); }
    return n;
  })().catch(e => { if (e instanceof Redirecting) throw e; console.warn('todoist', e); if (aviso) toast(e.message || String(e)); return 0; })
    .finally(() => { tdBusy = null; });
  return tdBusy;
}

/* ---------- Listas (notas com Tipo de nota [[@Lista]]) ----------
   O botão Listas da página inicial mostra, em ordem alfabética, as notas cuja propriedade "Tipo de nota"
   contém @Lista (como link ou como texto). A pasta de modelos fica de fora. */
const LST_TIPO = '@lista';
function lstEhLista(id) {
  const p = (BL.meta.get(id) || {}).p || {};
  for (const k of Object.keys(p)) if (fold(k).trim() === 'tipo de nota') {
    const v = p[k];
    return (Array.isArray(v) ? v : [v]).some(x => fold(String(x ?? '').replace(/\[\[|\]\]/g, '').split('|')[0]).trim() === LST_TIPO);
  }
  return false;
}
function lstHTML() {
  const ids = IX.notes.filter(n => !n.base && !tarFora(n) && lstEhLista(n.id)).map(n => n.id);
  const falta = BL.pending.size ? `<p class="muted">${BL.pending.size.toLocaleString('pt-BR')} ${BL.pending.size === 1 ? 'nota ainda aguarda' : 'notas ainda aguardam'} análise; a relação pode estar incompleta.</p>` : '';
  if (!ids.length) return `<h2 class="sec">Listas</h2>${falta}<p class="muted">Nenhuma nota com Tipo de nota @Lista.</p>`;
  return `<h2 class="sec">Listas (${ids.length})</h2>${falta}<ul class="list">${ids.map(id => noteLi(id)).join('')}</ul>`;
}
function lstShow(box) {
  box.innerHTML = lstHTML();
  // enquanto houver notas em análise, a relação é refeita de tempos em tempos
  if (BL.pending.size) setTimeout(() => { if (box.isConnected && !box.hidden) lstShow(box); }, 3000);
}

/* ---------- Alteradas (notas do vault da alteração mais recente para a mais antiga) ----------
   A data é a da última alteração do arquivo no OneDrive, que registra tanto o que foi alterado no
   computador (quando o OneDrive sincroniza) quanto o que foi alterado no celular ou na web.
   Ao abrir o painel com internet, o índice é atualizado antes, para incluir as alterações recentes. */
let altQtd = 100, altSyncT = 0;
const altData = m => new Date(m).toLocaleString('pt-BR', { dateStyle: 'short', timeStyle: 'short' });
function altHTML() {
  const ns = IX.notes.filter(n => !ctbFora(n.path)).map(n => ({ n, m: (IX.items.get(n.id) || {}).m || 0 })).sort((a, b) => b.m - a.m);
  if (!ns.length) return '<p class="muted">Nenhuma nota no índice.</p>';
  const li = ({ n, m }) => { const it = IX.items.get(n.id); const href = n.base ? '#/b/' + encodeURIComponent(n.id) : noteHref(n.id);
    return `<li><a href="${href}">${n.base ? '🗃 ' : ''}${esc(n.name)}<span class="p">${m ? altData(m) + ' · ' : ''}${esc(dirOf(n.path) || '/')}</span></a></li>`; };
  const mais = ns.length > altQtd ? `<button class="btn sec" id="altmais">Mostrar mais ${Math.min(100, ns.length - altQtd)}</button>` : '';
  return `<h2 class="sec">Notas alteradas</h2><ul class="list">${ns.slice(0, altQtd).map(li).join('')}</ul>${mais}`;
}
function altPinta() {
  const box = document.getElementById('altbox'); if (!box || box.hidden) return;
  box.innerHTML = altHTML();
  const b = box.querySelector('#altmais'); if (b) b.onclick = () => { altQtd += 100; altPinta(); };
}
function altShow(box) {
  altQtd = 100; altPinta();
  if (!navigator.onLine || Date.now() - altSyncT < 30e3) return;
  altSyncT = Date.now();
  const st = document.createElement('p'); st.className = 'muted'; st.textContent = 'Verificando alterações no OneDrive…'; box.prepend(st);
  ixSync().catch(() => { }).finally(altPinta);
}

/* ---------- Favoritos (plugin Favoritos/Bookmarks do Obsidian) ---------- */
function childByName(parentId, name) {
  for (const [id, it] of IX.items) if (it.p === parentId && it.n.toLowerCase() === name.toLowerCase()) return id;
  return null;
}
function folderByPath(p) {
  const k = norm(String(p || '').replace(/^\/+|\/+$/g, ''));
  if (!k) return IX.vaultId;
  for (const [id, it] of IX.items) if (it.f && norm(pathOf(id)) === k) return id;
  return null;
}
let bmCache = null;
async function bmLoad(refresh) {
  if (!bmCache) bmCache = (await idb.get('bm:' + IX.vaultId).catch(() => null)) || null;
  if (!refresh) return bmCache;
  const cfg = childByName(IX.vaultId, '.obsidian');
  const fid = cfg && (childByName(cfg, 'bookmarks.json') || childByName(cfg, 'starred.json'));
  if (!fid) { bmCache = { items: [] }; return bmCache; }
  try {
    const j = JSON.parse(await g('/me/drive/items/' + encodeURIComponent(fid) + '/content', { text: true }));
    bmCache = { items: j.items || [] };
    idb.set('bm:' + IX.vaultId, bmCache).catch(() => { });
  } catch (e) { if (e instanceof Redirecting) throw e; console.warn('favoritos', e); }
  return bmCache;
}
function bmItemsHTML(items) {
  return items.map(b => {
    const title = b.title && String(b.title).trim();
    if (b.type === 'group') {
      const inner = bmItemsHTML(b.items || []);
      if (!inner) return '';
      return `<li><details class="bmgroup"><summary>📂 ${esc(title || 'Grupo')}</summary><ul class="list">${inner}</ul></details></li>`;
    }
    if (b.type === 'file' || b.type === 'heading' || b.type === 'block') {
      const id = IX.byPath.get(norm(b.path || ''));
      const sub = b.subpath ? String(b.subpath).replace(/^#/, '') : null;
      const base = String(b.path || '').split('/').pop();
      const label = title || base.replace(/\.md$/i, '') + (sub ? ' > ' + prettySub(sub) : '');
      if (!id) return ''; // favorito de arquivo que já não existe no vault
      const it = IX.items.get(id);
      if (!isMd(it.n)) return `<li><a href="#" data-att="${esc(id)}">📎 ${esc(label)}<span class="p">${esc(dirOf(pathOf(id)) || '/')}</span></a></li>`;
      return `<li><a href="${noteHref(id, sub)}">⭐ ${esc(label)}<span class="p">${esc(dirOf(pathOf(id)) || '/')}</span></a></li>`;
    }
    if (b.type === 'folder') {
      const id = folderByPath(b.path);
      const label = title || String(b.path || '').split('/').pop() || 'Vault';
      return id ? `<li><a href="#/pasta/${encodeURIComponent(id)}">📁 ${esc(label)}</a></li>` : '';
    }
    if (b.type === 'url' && /^https?:/i.test(b.url || '')) return `<li><a href="${esc(b.url)}" target="_blank" rel="noopener">🔗 ${esc(title || b.url)}</a></li>`;
    if (b.type === 'search') return `<li><span class="list-missing">🔎 ${esc(title || b.query || '')} <span class="p">busca salva (só funciona no Obsidian)</span></span></li>`;
    return '';
  }).join('');
}
function bmHTML(bm) {
  if (!bm || !bm.items || !bm.items.length) return '';
  return `<h2 class="sec">Favoritos</h2><ul class="list bm">${bmItemsHTML(bm.items)}</ul>`;
}

/* ---------- Calendário de notas diárias (como o plugin Calendar do Obsidian) ---------- */
let dnCfg = null;
async function dnLoad(refresh) {
  if (!dnCfg) dnCfg = (await idb.get('dn:' + IX.vaultId).catch(() => null)) || null;
  if (!refresh && dnCfg) return dnCfg;
  const cfg = { format: '', folder: '' };
  const dir = childByName(IX.vaultId, '.obsidian');
  const readJson = async id => { try { return JSON.parse(await g('/me/drive/items/' + encodeURIComponent(id) + '/content', { text: true })); } catch (e) { if (e instanceof Redirecting) throw e; return null; } };
  if (dir) {
    const plugins = childByName(dir, 'plugins'), per = plugins && childByName(plugins, 'periodic-notes');
    const perData = per && childByName(per, 'data.json');
    const pj = perData ? await readJson(perData) : null;
    if (pj && pj.daily && pj.daily.enabled !== false && (pj.daily.format || pj.daily.folder)) { cfg.format = pj.daily.format || ''; cfg.folder = pj.daily.folder || ''; }
    else {
      const dn = childByName(dir, 'daily-notes.json');
      const dj = dn ? await readJson(dn) : null;
      if (dj) { cfg.format = dj.format || ''; cfg.folder = dj.folder || ''; }
    }
  }
  dnCfg = cfg; idb.set('dn:' + IX.vaultId, cfg).catch(() => { });
  return cfg;
}
function dailyNoteFor(d) {
  // Padrão: as notas de diário AAAAMMDD.md, em qualquer pasta do vault. Opcional: a configuração de notas diárias do Obsidian.
  const useObs = LS.get('calSource', 'diario') === 'obsidian';
  const cfg = useObs && dnCfg ? dnCfg : { format: 'YYYYMMDD', folder: '' };
  const formats = cfg.format ? [cfg.format] : ['YYYY-MM-DD', 'YYYYMMDD'];
  const folder = String(cfg.folder || '').replace(/^\/+|\/+$/g, '');
  for (const f of formats) {
    const rel = fmtDate(d, f) + '.md';
    const id = IX.byPath.get(norm(folder ? folder + '/' + rel : rel));
    if (id) return id;
    const byName = IX.byName.get(norm(rel.split('/').pop())) || [];
    if (byName.length === 1) return byName[0];
    if (byName.length > 1 && folder) { const hit = byName.find(x => norm(pathOf(x)).startsWith(norm(folder) + '/')); if (hit) return hit; }
  }
  return null;
}
let calMonth = null;
function calendarHTML() {
  const now = new Date(); if (!calMonth) calMonth = new Date(now.getFullYear(), now.getMonth(), 1);
  const y = calMonth.getFullYear(), m = calMonth.getMonth();
  const startDow = LS.get('weekStart', 0); // 0 = domingo, 1 = segunda
  const first = new Date(y, m, 1);
  const offset = (first.getDay() - startDow + 7) % 7;
  const start = new Date(y, m, 1 - offset);
  const names = ['D', 'S', 'T', 'Q', 'Q', 'S', 'S'];
  const head = Array.from({ length: 7 }, (_, i) => `<th>${names[(i + startDow) % 7]}</th>`).join('');
  let rows = '';
  for (let w = 0; w < 6; w++) {
    let tr = '';
    for (let i = 0; i < 7; i++) {
      const d = new Date(start.getFullYear(), start.getMonth(), start.getDate() + w * 7 + i);
      const id = dailyNoteFor(d);
      const it = id && IX.items.get(id);
      const dots = it ? Math.max(1, Math.min(5, Math.ceil((it.s || 0) / 1500))) : 0;
      const cls = [d.getMonth() !== m ? 'out' : '', d.toDateString() === now.toDateString() ? 'today' : '', id ? 'has' : ''].join(' ');
      tr += `<td class="${cls}"><button class="calday" data-d="${d.getFullYear()}-${d.getMonth() + 1}-${d.getDate()}" ${id ? `data-id="${esc(id)}"` : ''}>${d.getDate()}<span class="dots">${'•'.repeat(dots)}</span></button></td>`;
    }
    rows += `<tr>${tr}</tr>`;
    if (new Date(start.getFullYear(), start.getMonth(), start.getDate() + (w + 1) * 7).getMonth() !== m && w >= 3) break;
  }
  const title = fmtDate(calMonth, 'MMMM [de] YYYY');
  return `<div class="cal"><div class="calhead"><button class="calnav" data-nav="-1" aria-label="Mês anterior">‹</button><span class="caltitle">${esc(title.charAt(0).toUpperCase() + title.slice(1))}</span><button class="calnav" data-nav="0">Hoje</button><button class="calnav" data-nav="1" aria-label="Próximo mês">›</button></div>
    <table class="caltab"><thead><tr>${head}</tr></thead><tbody>${rows}</tbody></table></div>`;
}
function wireCalendar(box) {
  const draw = () => { box.innerHTML = calendarHTML(); wire(); };
  const wire = () => {
    box.querySelectorAll('.calnav').forEach(b => b.onclick = () => {
      const n = +b.dataset.nav, now = new Date();
      calMonth = n === 0 ? new Date(now.getFullYear(), now.getMonth(), 1) : new Date(calMonth.getFullYear(), calMonth.getMonth() + n, 1);
      draw();
    });
    box.querySelectorAll('.calday').forEach(b => b.onclick = () => {
      if (b.dataset.id) { location.hash = noteHref(b.dataset.id); return; }
      const [yy, mm, dd] = b.dataset.d.split('-');
      toast(`Não há nota diária em ${pad(dd)}/${pad(mm)}/${yy}.`);
    });
    let x0 = null;
    const tab = box.querySelector('.caltab');
    tab.addEventListener('touchstart', e => { x0 = e.touches[0].clientX; }, { passive: true });
    tab.addEventListener('touchend', e => { if (x0 == null) return; const dx = e.changedTouches[0].clientX - x0; x0 = null; if (Math.abs(dx) > 60) { calMonth = new Date(calMonth.getFullYear(), calMonth.getMonth() + (dx < 0 ? 1 : -1), 1); draw(); } });
  };
  draw();
  if (LS.get('calSource', 'diario') === 'obsidian') dnLoad(false).then(() => { draw(); return navigator.onLine ? dnLoad(true).then(draw) : null; }).catch(() => { });
}

/* ---------- Interface ---------- */
const view = () => $('#view');
function status(msg) { const s = $('#status'); s.textContent = msg || ''; s.hidden = !msg; }
function setTitle(t) { $('#title').textContent = t || 'Leitor do Vault'; document.title = t ? t + ' · Leitor do Vault' : 'Leitor do Vault'; }
function showError(e) { view().innerHTML = `<div class="err">${esc(e.message || e)}</div><p><button class="btn sec" onclick="location.hash='#/'">Voltar ao início</button></p>`; }

function addRecent(id) {
  const r = LS.get('recent:' + IX.vaultId, []).filter(x => x !== id);
  r.unshift(id); LS.set('recent:' + IX.vaultId, r.slice(0, 25));
}

async function viewBase(id, v) {
  const it = IX.items.get(id);
  if (!it) return showError(new Error('Esta base não está no índice.'));
  currentNote = null;
  setTitle(it.n.replace(/\.base$/i, ''));
  view().innerHTML = '<p class="muted">Carregando…</p>';
  try {
    const yaml = await readNote(id);
    view().innerHTML = `<div class="notepath">${esc(dirOf(pathOf(id)) || '/')}</div>${offBarHTML('note', id)}<div class="note base-page"></div>`;
    renderBaseInto(view().querySelector('.base-page'), yaml, id, v, { onView: name => history.replaceState(null, '', '#/b/' + encodeURIComponent(id) + (name ? '?v=' + encodeURIComponent(name) : '')) });
    addRecent(id);
  } catch (e) { if (!(e instanceof Redirecting)) showError(e); }
}

function noteLi(id, alias) {
  const it = IX.items.get(id); if (!it) return '';
  const p = pathOf(id);
  const href = isBase(it.n) ? '#/b/' + encodeURIComponent(id) : noteHref(id);
  const al = alias ? ` <span class="alias">(${esc(alias)})</span>` : '';
  return `<li><a href="${href}">${isBase(it.n) ? '🗃 ' : ''}${esc(it.n.replace(/\.(md|base)$/i, ''))}${al}<span class="p">${esc(dirOf(p) || '/')}</span></a></li>`;
}

function noteAliases(id) {
  const p = (BL.meta.get(id) || {}).p || {};
  const out = [];
  for (const k of Object.keys(p)) if (/^alias(es)?$/i.test(k)) {
    const v = p[k];
    (Array.isArray(v) ? v : v == null ? [] : String(v).split(',')).forEach(a => { a = String(a ?? '').trim(); if (a) out.push(a); });
  }
  return out;
}
const searchAlias = new Map(); // id -> alias que casou na última busca
function search(q) {
  const words = fold(q).split(/\s+/).filter(Boolean);
  if (!words.length) return [];
  const whole = words.join(' ');
  const score = key => key === whole ? 0 : key.startsWith(words[0]) ? 1 : 2;
  const out = []; searchAlias.clear();
  for (const n of IX.notes) {
    if (ctbFora(n.path)) continue;
    if (words.every(w => n.key.includes(w))) { out.push({ n, s: score(n.key), len: n.name.length }); continue; }
    for (const a of noteAliases(n.id)) {
      const k = fold(a);
      if (words.every(w => k.includes(w))) { searchAlias.set(n.id, a); out.push({ n, s: score(k) + 0.5, len: a.length }); break; }
    }
  }
  out.sort((a, b) => a.s - b.s || a.len - b.len);
  return out.slice(0, 80).map(x => x.n.id);
}

function viewHome(focus) {
  setTitle(LS.get('vaultName') || 'Leitor do Vault');
  const recent = LS.get('recent:' + IX.vaultId, []).filter(id => IX.items.has(id));
  view().innerHTML = `
    <div class="searchrow"><input type="search" id="q" placeholder="Nome da nota…" autocomplete="off" enterkeyhint="search"><button class="btn sec calbtn" id="calbtn" title="Calendário" aria-label="Calendário">📅</button></div>
    <div id="calbox" ${LS.get('calOpen', false) ? '' : 'hidden'}></div>
    <ul class="list" id="res"></ul>
    <div id="home-extra">
      <div class="homebtns"><button class="btn sec" id="bmbtn" aria-expanded="false"><span class="bi">⭐</span><span class="bt">Favoritos</span></button><button class="btn sec" id="recbtn" aria-expanded="false"><span class="bi">🕘</span><span class="bt">Recentes</span></button><button class="btn sec" id="lstbtn" aria-expanded="false"><span class="bi">📋</span><span class="bt">Listas</span></button><button class="btn sec" id="altbtn" aria-expanded="false"><span class="bi">✏️</span><span class="bt">Alteradas</span></button></div>
      <div id="bm" hidden></div>
      <div id="lstbox" hidden></div>
      <div id="altbox" hidden></div>
      <div id="recbox" hidden>${recent.length ? `<h2 class="sec">Abertas recentemente</h2><ul class="list">${recent.map(id => noteLi(id)).join('')}</ul>` : '<p class="muted">Nenhuma nota aberta recentemente.</p>'}</div>
      <h2 class="sec">Vault</h2>
      <ul class="list">
        <li><a href="#/pasta/${encodeURIComponent(IX.vaultId)}">📁 Navegar pelas pastas</a></li>
        <li><a href="#/contabilidade">⚖ Contabilidade</a></li>
        <li><a href="#/config">⚙ Configurações</a></li>
      </ul>
      <p class="muted">${IX.notes.length.toLocaleString('pt-BR')} notas no índice${IX.t ? ', atualizado em ' + new Date(IX.t).toLocaleString('pt-BR') : ''}.</p>
    </div>`;
  const q = $('#q'), res = $('#res'), extra = $('#home-extra');
  const showBm = bm => { const box = document.getElementById('bm'); if (!box) return; const open = [...box.querySelectorAll('details[open] > summary')].map(x => x.textContent); box.innerHTML = bmHTML(bm) || '<p class="muted">Nenhum favorito.</p>'; box.querySelectorAll('details > summary').forEach(x => { if (open.includes(x.textContent)) x.parentElement.open = true; }); };
  const calbox = $('#calbox');
  if (!calbox.hidden) CalMes.renderVisao(calbox, lastNoteName);
  $('#calbtn').onclick = () => { calbox.hidden = !calbox.hidden; LS.set('calOpen', !calbox.hidden); if (!calbox.hidden) CalMes.renderVisao(calbox, lastNoteName); };
  const pares = [[$('#bm'), $('#bmbtn')], [$('#recbox'), $('#recbtn')], [$('#lstbox'), $('#lstbtn')], [$('#altbox'), $('#altbtn')]];
  const toggleList = k => {
    const [box, btn] = pares[k], abrir = box.hidden;
    pares.forEach(([b, t], j) => { const on = j === k && abrir; b.hidden = !on; t.classList.toggle('on', on); t.setAttribute('aria-expanded', on); });
    sessionStorage.setItem('vl_homebox', abrir ? String(k) : '');
    if (abrir && k === 2) lstShow(box);
    if (abrir && k === 3) altShow(box);
  };
  pares.forEach(([, btn], k) => { btn.onclick = () => toggleList(k); });
  const aberta = sessionStorage.getItem('vl_homebox');
  if (aberta && pares[+aberta]) toggleList(+aberta);
  bmLoad(false).then(showBm).then(() => navigator.onLine ? bmLoad(true).then(showBm) : null).catch(() => { });
  const saved = sessionStorage.getItem('vl_q') || '';
  const run = () => {
    sessionStorage.setItem('vl_q', q.value);
    const ids = search(q.value);
    res.innerHTML = q.value.trim() ? (ids.length ? ids.map(id => noteLi(id, searchAlias.get(id))).join('') : '<li class="muted" style="padding:10px 4px">Nenhuma nota com esse nome.</li>') : '';
    extra.hidden = !!q.value.trim();
  };
  q.value = saved; run();
  q.addEventListener('input', run);
  if (focus) q.focus();
}

function viewFolder(fid) {
  const it = IX.items.get(fid);
  const name = fid === IX.vaultId ? (LS.get('vaultName') || 'Vault') : (it ? it.n : 'Pasta');
  setTitle(name);
  const kids = [...IX.items].filter(([, v]) => v.p === fid && !v.n.startsWith('.'));
  const folders = kids.filter(([, v]) => v.f).sort((a, b) => a[1].n.localeCompare(b[1].n, 'pt-BR'));
  const files = kids.filter(([, v]) => !v.f).sort((a, b) => a[1].n.localeCompare(b[1].n, 'pt-BR'));
  const up = fid !== IX.vaultId && it ? `<li><a href="#/pasta/${encodeURIComponent(it.p)}">⬑ Pasta acima</a></li>` : '';
  view().innerHTML = `<div class="notepath">${esc(fid === IX.vaultId ? '/' : pathOf(fid))}</div>${offBarHTML('folder', fid)}<ul class="list">${up}
    ${folders.map(([id, v]) => `<li><a href="#/pasta/${encodeURIComponent(id)}">📁 ${esc(v.n)}</a></li>`).join('')}
    ${files.map(([id, v]) => isBase(v.n) ? `<li><a href="#/b/${encodeURIComponent(id)}">🗃 ${esc(v.n.slice(0, -5))}</a></li>` : isMd(v.n) ? `<li><a href="${noteHref(id)}">📝 ${esc(ctbNome(pathOf(id), v.n.slice(0, -3)))}</a></li>` : `<li><a href="#" data-att="${esc(id)}">📎 ${esc(v.n)}</a></li>`).join('')}
  </ul>${!folders.length && !files.length ? '<p class="muted">Pasta vazia.</p>' : ''}`;
}

let currentNote = null, lastNoteName = null;
async function viewNote(id, sub) {
  const per = CTB.per; CTB.per = null;
  const it = IX.items.get(id);
  if (!it) { showError(new Error('Esta nota não está no índice. Ela pode ter sido renomeada ou apagada.')); return; }
  if (currentNote === id && view().querySelector('.note')) { scrollToSub(sub); return; }
  currentNote = id;
  const title = ctbNome(pathOf(id), it.n.replace(/\.md$/i, ''));
  lastNoteName = title;
  setTitle(title);
  view().innerHTML = `<p class="muted">Carregando…</p>`;
  try {
    const raw = await readNote(id);
    if (currentNote !== id) return;
    blNoteRead(id, raw);
    let { fm, body } = splitFM(raw);
    if (ctbRelatorio(pathOf(id), fm)) body = body.replace(/\u00a0/g, '&nbsp;'); // largura das colunas numéricas
    const html = renderMd(body, id, 0);
    view().innerHTML = `<div class="notepath">${esc(dirOf(pathOf(id)) || '/')}</div>${offBarHTML('note', id)}${ctbDentro(pathOf(id)) ? '' : editBarHTML(id)}${ctbConta(pathOf(id)) ? '<section id="ctbrazao"></section>' : ''}<article class="note"><h1 class="ntitle">${esc(title)}</h1>${fm ? fmHTML(fm, id) : ''}${html}</article>${ctbDentro(pathOf(id)) ? '' : appendHTML()}<section id="backlinks">${blHTML(id)}</section>`;
    if (ctbRelatorio(pathOf(id), fm)) { const a = view().querySelector('article.note'), m = Contab.largurasDoTexto(body); a.classList.add('ctb-mono'); a.querySelectorAll('table').forEach(t => Contab.fixarColunas(t, m)); }
    const art = view().querySelector('.note');
    // O nome do arquivo só vira título quando a própria nota não tem nenhum título de nível 1.
    if (art.querySelector('h1:not(.ntitle)')) art.querySelector('.ntitle').remove();
    postProcess(art);
    if (ctbConta(pathOf(id))) ctbRazaoDaNota($('#ctbrazao'), id, per);
    wireTasks(art, id, raw);
    wireAppend(id);
    hydrate(art, 0);
    addRecent(id);
    scrollToSub(sub);
  } catch (e) { if (!(e instanceof Redirecting)) showError(e); }
}

function scrollToSub(sub) {
  if (!sub) { window.scrollTo(0, 0); return; }
  const art = view().querySelector('.note'); if (!art) return;
  let el = null;
  if (sub.startsWith('^')) el = art.querySelector(`[data-block="${CSS.escape(sub.slice(1))}"]`);
  else {
    const t = normH(sub.split('#').pop());
    el = [...art.querySelectorAll('h1,h2,h3,h4,h5,h6')].find(h => !h.classList.contains('ntitle') && normH(h.textContent) === t);
  }
  if (el) { el.scrollIntoView({ block: 'start' }); el.classList.add('flash'); }
}

async function viewPicker(fid) {
  setTitle('Escolher a pasta do vault');
  view().innerHTML = '<p class="muted">Carregando pastas do OneDrive…</p>';
  try {
    const base = fid ? `/me/drive/items/${encodeURIComponent(fid)}` : '/me/drive/root';
    const [me, kids] = await Promise.all([g(base + '?$select=id,name,parentReference'), g(base + '/children?$select=id,name,folder&$top=999&$orderby=name')]);
    const folders = (kids.value || []).filter(x => x.folder);
    const parent = fid && me.parentReference && me.parentReference.id;
    view().innerHTML = `
      <p>Abra a pasta que é o seu vault do Obsidian (a que contém a pasta <span class="mono">.obsidian</span>) e toque no botão abaixo.</p>
      <div class="box"><b>Pasta atual:</b> ${esc(fid ? me.name : 'OneDrive (raiz)')}<br>
      <button class="btn" id="usar" ${fid ? '' : 'disabled'}>Usar esta pasta como vault</button></div>
      <ul class="list">
        ${fid ? `<li><a href="#/escolher/${/root:$/.test((me.parentReference && me.parentReference.path) || '') ? '' : encodeURIComponent(parent || '')}">⬑ Pasta acima</a></li>` : ''}
        ${folders.map(f => `<li><a href="#/escolher/${encodeURIComponent(f.id)}">${f.name === '.obsidian' ? '⚙' : '📁'} ${esc(f.name)}</a></li>`).join('')}
      </ul>`;
    const btn = $('#usar');
    if (btn) btn.onclick = async () => {
      LS.set('vaultId', me.id); LS.set('vaultName', me.name);
      IX.vaultId = me.id; IX.items.clear(); IX.ready = false; IX.deltaLink = null; IX.mode = 'delta';
      location.hash = '#/';
      const had = await ixLoad(); await blLoad(); await offLoad();
      if (!had) ixSync(true).catch(() => { }); else { route(); idxApply().then(() => blSchedule()); }
    };
  } catch (e) { if (!(e instanceof Redirecting)) showError(e); }
}

function viewConfig() {
  setTitle('Configurações');
  const fixed = !!(window.LEITOR_CLIENT_ID || '').trim();
  view().innerHTML = `
    <div class="box"><b>Endereço de redirecionamento</b> (deve ser cadastrado no portal Microsoft Entra como <i>Aplicativo de página única</i>):<br><span class="mono">${esc(REDIRECT)}</span></div>
    <p><b>ID do aplicativo (cliente)</b><br>
    ${fixed ? `<span class="mono">${esc(clientId())}</span><br><span class="muted">Definido no arquivo config.js.</span>` : `<input type="text" id="cid" placeholder="00000000-0000-0000-0000-000000000000" value="${esc(clientId())}"><button class="btn" id="salvar">Salvar</button>`}</p>
    <p><b>Conta:</b> ${loggedIn() ? 'conectada' : 'não conectada'}<br>
    ${loggedIn() ? '<button class="btn sec" id="sair">Sair da conta</button>' : '<button class="btn" id="entrar">Entrar com a conta Microsoft</button>'}</p>
    <p><b>Vault:</b> ${esc(LS.get('vaultName') || 'não escolhido')}<br>
    <button class="btn sec" id="trocar">Escolher outra pasta</button>
    ${IX.vaultId ? '<button class="btn sec" id="reindex">Refazer o índice</button>' : ''}</p>
    <p><b>Imagens guardadas no celular:</b> <span id="icuso">calculando…</span><br>
    Limite: <select id="iclim">${[0, 100, 300, 1000, 3000].map(v => `<option value="${v}" ${LS.get('imgLimitMB', 300) === v ? 'selected' : ''}>${v ? (v >= 1000 ? v / 1000 + ' GB' : v + ' MB') : 'não guardar'}</option>`).join('')}</select>
    <button class="btn sec" id="iclimpar">Apagar imagens guardadas</button></p>
    <p><b>Edição de notas:</b> ${canWrite() ? 'ativada. É possível marcar caixas de seleção tocando nelas, acrescentar anotações ao fim da nota e editar o texto.' : 'desativada. Ao ativar, a Microsoft pede uma nova autorização, agora para gravar arquivos no OneDrive.'}<br>
    <button class="btn ${canWrite() ? 'sec' : ''}" id="wtoggle">${canWrite() ? 'Desativar edição' : 'Ativar edição'}</button></p>
    <p><b>Tarefas do Todoist:</b> com a edição ativada, as tarefas novas criadas no Todoist viram notas na pasta de tarefas do vault sempre que o aplicativo é aberto. O token e a pasta são lidos da configuração do plugin Tarefas no vault.</p>
    <p><b>Tamanho dos títulos:</b> <select id="hsize">${[['p', 'Pequenos'], ['m', 'Médios'], ['g', 'Grandes']].map(([v, t]) => `<option value="${v}" ${LS.get('hsize', 'g') === v ? 'selected' : ''}>${t}</option>`).join('')}</select><br>
    <b>Tamanho do texto:</b> <select id="tsize">${[['p', 'Pequeno'], ['m', 'Médio'], ['g', 'Grande']].map(([v, t]) => `<option value="${v}" ${LS.get('tsize', 'm') === v ? 'selected' : ''}>${t}</option>`).join('')}</select></p>
    <p><b>Aparência:</b> <select id="theme">${[['auto', 'Automática (segue o celular)'], ['light', 'Tema claro'], ['dark', 'Tema escuro']].map(([v, t]) => `<option value="${v}" ${LS.get('theme', 'auto') === v ? 'selected' : ''}>${t}</option>`).join('')}</select></p>
    <p><b>Disponível sem internet:</b> escolha as notas ou pastas no topo de cada nota ou pasta, na caixa 📥.<br><span class="muted" id="offstatus"></span><br>
    <select id="offmode">${[['wifi', 'Baixar só no Wi-Fi'], ['always', 'Baixar também nos dados móveis']].map(([v, t]) => `<option value="${v}" ${offMode() === v ? 'selected' : ''}>${t}</option>`).join('')}</select>
    ${Object.keys(OFF.pins).length ? `<ul class="list">${Object.entries(OFF.pins).filter(([id]) => IX.items.has(id)).map(([id, p]) => { const it = IX.items.get(id); const href = it.f ? '#/pasta/' + encodeURIComponent(id) : noteHref(id); return `<li><a href="${href}">${it.f ? '📁' : '📝'} ${esc(id === IX.vaultId ? 'Vault inteiro' : it.n.replace(/\.md$/i, ''))}<span class="p">${p.att ? 'com anexos' : 'só texto'}</span></a></li>`; }).join('')}</ul>` : ''}</p>
    <p><b>Backlinks:</b> para mostrar quais notas apontam para a nota aberta, o aplicativo lê uma vez todas as notas do vault e guarda só a lista de links de cada uma; depois relê apenas as notas alteradas.<br>
    <select id="blmode">${[['wifi', 'Analisar só no Wi-Fi'], ['always', 'Analisar também nos dados móveis'], ['off', 'Não analisar']].map(([v, t]) => `<option value="${v}" ${blMode() === v ? 'selected' : ''}>${t}</option>`).join('')}</select>
    <button class="btn sec" id="blredo">Refazer a análise</button><br><span class="muted" id="blstatus"></span></p>
    <p><b>Índice gravado pelo computador:</b> o plugin "Índice do Leitor", no Obsidian do computador, grava num único arquivo os links e as propriedades de todas as notas; o aplicativo baixa esse arquivo e só analisa uma a uma as notas alteradas depois da gravação.<br>
    <select id="idxuse">${[['on', 'Usar o índice do computador'], ['off', 'Não usar']].map(([v, t]) => `<option value="${v}" ${(idxUse() ? 'on' : 'off') === v ? 'selected' : ''}>${t}</option>`).join('')}</select><br><span class="muted" id="idxstatus"></span></p>
    <p><b>Atualização em segundo plano:</b> com o aplicativo fechado, o navegador atualiza de tempos em tempos a lista de arquivos do vault e baixa o índice gravado pelo computador, para que quase nada falte verificar quando o aplicativo for aberto.<br>
    <select id="bgsync">${[['off', 'Desligada'], ['on', 'Ligada']].map(([v, t]) => `<option value="${v}" ${(LS.get('bgSync', false) ? 'on' : 'off') === v ? 'selected' : ''}>${t}</option>`).join('')}</select><br><span class="muted" id="bgstatus"></span></p>
    <p class="muted">O índice guarda apenas nomes e localização dos arquivos, neste aparelho. As notas são lidas do OneDrive a cada abertura; a última versão lida fica guardada para consulta sem internet, assim como as imagens já exibidas, até o limite escolhido; quando ele é atingido, as imagens vistas há mais tempo são apagadas primeiro.</p>`;
  const s = $('#salvar'); if (s) s.onclick = () => { LS.set('clientId', $('#cid').value.trim()); location.hash = '#/'; route(); };
  const e = $('#entrar'); if (e) e.onclick = () => login().catch(() => { });
  const o = $('#sair'); if (o) o.onclick = () => { tokDel(); viewConfig(); };
  $('#trocar').onclick = () => { location.hash = '#/escolher/'; };
  const showUse = async () => { await IC.load(); const n = Object.keys(IC.meta).length; $('#icuso').textContent = `${n} ${n === 1 ? 'imagem' : 'imagens'}, ${(IC.total() / MB).toLocaleString('pt-BR', { maximumFractionDigits: 1 })} MB`; };
  showUse();
  $('#iclim').onchange = async ev => { LS.set('imgLimitMB', +ev.target.value); if (+ev.target.value === 0) await IC.clear(); showUse(); };
  $('#iclimpar').onclick = async () => { await IC.clear(); showUse(); };
  blProgress(); offProgT = 0; offProgress(); idxProgress();
  bgStatusText().then(t => { const el = $('#bgstatus'); if (el) el.textContent = t; });
  $('#idxuse').onchange = async ev => { LS.set('idxUse', ev.target.value === 'on'); idxProgress(); if (idxUse()) { await idxApply(); blSchedule(); blProgress(); } };
  $('#bgsync').onchange = async ev => {
    const el = $('#bgstatus'); el.textContent = 'Aguarde…';
    try { el.textContent = await bgSet(ev.target.value === 'on'); } catch (e) { el.textContent = 'Falha: ' + (e.message || e); }
    ev.target.value = LS.get('bgSync', false) ? 'on' : 'off';
  };
  $('#theme').onchange = ev => { LS.set('theme', ev.target.value); applyTheme(); };
  $('#hsize').onchange = ev => { LS.set('hsize', ev.target.value); applyTheme(); };
  $('#tsize').onchange = ev => { LS.set('tsize', ev.target.value); applyTheme(); };
  $('#wtoggle').onclick = () => {
    if (canWrite()) { LS.set('canWrite', false); viewConfig(); return; }
    if (!confirm('Para editar notas, o aplicativo precisa de permissão para gravar no seu OneDrive. Você será levado à tela da Microsoft para autorizar. Continuar?')) return;
    LS.set('canWrite', true); tokDel(); login().catch(() => { });
  };
  $('#offmode').onchange = ev => { LS.set('offMode', ev.target.value); offRun(); offProgT = 0; offProgress(); };
  $('#blmode').onchange = ev => { LS.set('blMode', ev.target.value); blRun(); blProgress(); };
  $('#blredo').onclick = async () => { BL.targets.clear(); BL.meta.clear(); BL.rev = null; await idxApply(); blSchedule(); blProgress(); idxProgress(); };
  const r = $('#reindex'); if (r) r.onclick = () => { location.hash = '#/'; ixSync(true).catch(() => { }); };
}

function viewWelcome() {
  setTitle('Leitor do Vault');
  view().innerHTML = `<p>Este aplicativo lê as notas do seu vault do Obsidian diretamente do OneDrive.</p>
    <button class="btn" id="entrar">Entrar com a conta Microsoft</button>
    <p><a href="#/config">Configurações</a></p>`;
  $('#entrar').onclick = () => login().catch(() => { });
}

async function route() {
  const h = location.hash.replace(/^#/, '') || '/';
  const [path, qs] = h.split('?');
  const params = new URLSearchParams(qs || '');
  const seg = path.split('/').filter(Boolean);
  document.body.classList.toggle('page-tools', seg[0] === 'n' || seg[0] === 'b');
  if (!(seg[0] === 'n' && currentNote && seg[1] && decodeURIComponent(seg[1]) === currentNote)) document.body.classList.remove('tools-on');
  if (seg[0] !== 'n') currentNote = null;
  try {
    if (seg[0] === 'config') return viewConfig();
    if (!clientId()) return viewConfig();
    if (!loggedIn()) return viewWelcome();
    if (seg[0] === 'escolher') return viewPicker(seg[1] ? decodeURIComponent(seg[1]) : '');
    if (!LS.get('vaultId')) { location.hash = '#/escolher/'; return; }
    if (!IX.ready) { setTitle(LS.get('vaultName')); view().innerHTML = '<p class="muted">Preparando o índice do vault. Na primeira vez isso pode levar alguns minutos em vaults grandes; nas próximas será quase instantâneo.</p>'; return; }
    if (seg[0] === 'abrir' && seg[1]) {
      // abre uma nota pelo caminho no vault (usado pelos links das tarefas no Todoist): #/abrir/Pasta/Nota
      const alvo = seg.slice(1).map(decodeURIComponent).join('/').replace(/\.md$/i, '');
      const id = resolve(alvo);
      if (!id) throw new Error('Nota não encontrada no vault: ' + alvo);
      history.replaceState(null, '', noteHref(id, params.get('h')));
      return viewNote(id, params.get('h'));
    }
    if (seg[0] === 'n' && seg[1]) return viewNote(decodeURIComponent(seg[1]), params.get('h'));
    if (seg[0] === 'b' && seg[1]) return viewBase(decodeURIComponent(seg[1]), params.get('v'));
    if (seg[0] === 'editar' && seg[1]) return viewEditor(decodeURIComponent(seg[1]));
    if (seg[0] === 'pasta' && seg[1]) return viewFolder(decodeURIComponent(seg[1]));
    if (seg[0] === 'contabilidade') return viewContabilidade();
    if (seg[0] === 'buscar') return viewHome(true);
    return viewHome(false);
  } catch (e) { if (!(e instanceof Redirecting)) showError(e); }
}

document.addEventListener('click', ev => {
  const a = ev.target.closest('a[data-att]');
  if (a) { ev.preventDefault(); openAttachment(a.dataset.att); }
});
$('#btnHome').onclick = () => { sessionStorage.removeItem('vl_q'); location.hash = '#/'; if (location.hash === '#/') route(); };
$('#btnTools').onclick = () => { document.body.classList.toggle('tools-on'); if (document.body.classList.contains('tools-on')) window.scrollTo(0, 0); };
function applyTheme() {
  const t = LS.get('theme', 'auto'), d = document.documentElement.dataset;
  if (t === 'auto') delete d.theme; else d.theme = t;
  d.hsize = LS.get('hsize', 'g'); d.tsize = LS.get('tsize', 'm');
}
applyTheme();
$('#btnSearch').onclick = () => { location.hash = '#/buscar'; route(); };
window.addEventListener('hashchange', route);

(async function start() {
  if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => { });
  if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => { });
  try { await handleRedirect(); }
  catch (e) { view().innerHTML = `<div class="err">${esc(e.message)}</div>`; return; }
  await tokAdopt();
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') tokAdopt().then(() => tdImport()).catch(() => { }); });
  if (clientId() && loggedIn() && LS.get('vaultId')) {
    const had = await ixLoad();
    await blLoad(); await offLoad();
    if (had) await swChangesApply();
    route();
    if (had) { idxApply().then(() => blSchedule()); offRun(); }
    ixSync(!had).then(() => tdImport()).catch(() => { });
  } else route();
})();
