/* Contabilidade pessoal, somente leitura. A única coisa que se grava aqui é o período padrão dos relatórios.
   Os lançamentos são feitos no Obsidian; o plugin Contabilidade pessoal grava em .leitor-indice/contabilidade.json
   o plano de contas, os lançamentos já conferidos e as pendências. Aqui esses dados só são lidos, e os relatórios
   são calculados com o mesmo código do plugin (contabilidade-nucleo.js). */
const CTB_ARQ = '.leitor-indice/contabilidade.json';
const CTB = { d: null, t: 0, sig: '', aba: 'relatorios', r: null, fechadas: new Set() };
const ctbCfg = () => LS.get('ctbCfg', { pasta: '900 Não publicável/Contabilidade', secao: 'Contabilidade pessoal', ocultar: true });
const ctbDentro = path => norm(path).startsWith(norm(ctbCfg().pasta) + '/');
/* Notas da contabilidade ficam fora da busca, das alteradas e das bases, como no Obsidian. */
/* O "!" do início do nome da nota de conta é só marcação: não aparece. */
const ctbNome = (path, nome) => ctbDentro(path) ? nome.replace(/^!/, '') : nome;
const ctbConta = path => norm(path).startsWith(norm(ctbCfg().pasta + '/Contas/'));
const ctbFora = path => ctbCfg().ocultar !== false && ctbDentro(path);

/* Relatório gravado como nota pelo plugin: mostrado em fonte monoespaçada. */
const ctbRelatorio = (path, fm) => norm(path).startsWith(norm(ctbCfg().pasta + '/Relatórios/')) || /\bctb-relatorio\b/.test(typeof fm === 'string' ? fm : JSON.stringify((fm && fm.cssclasses) || ''));

/* Impede qualquer alteração da contabilidade pelo Leitor: notas da pasta e lançamentos dos diários. */
function ctbProteger(id, novo, antigo) {
  const path = pathOf(id);
  if (ctbDentro(path)) throw new Error('As notas da contabilidade só podem ser alteradas no Obsidian.');
  if (!/^\d{8}\.md$/.test(path.split('/').pop())) return;
  const marca = t => { const d = Contab.lerDiario(String(t || ''), ctbCfg().secao); return JSON.stringify([d.lancs.map(l => l.raw), d.orfas.map(o => o.raw)]); };
  if (marca(novo) !== marca(antigo)) throw new Error('Os lançamentos contábeis do diário só podem ser alterados no Obsidian. Nada foi gravado.');
}

/* Período padrão: pode ser definido no Obsidian ou aqui, e vale a definição mais recente. A daqui vai para um arquivo próprio,
   que o plugin lê; os lançamentos e o plano de contas não são tocados. */
const CTB_PER = '.leitor-indice/contabilidade-periodo.json';
const ctbPerOk = p => p && p.t > 0 && Contab.lerData(p.ini || '') && Contab.lerData(p.fim || '') && p.ini <= p.fim;
async function ctbCarregar() {
  const d = await ctbLer(), cands = [{ ...(d.padrao || {}), t: d.padraoEm || 0, doObsidian: true }, LS.get('ctbPer', null)], id = IX.byPath.get(norm(CTB_PER));
  if (id) { try { cands.push(JSON.parse(await readNote(id))); } catch (e) { if (e instanceof Redirecting) throw e; } }
  const v = cands.filter(p => p && (p.doObsidian || ctbPerOk(p))).sort((a, b) => b.t - a.t)[0];
  d.cfg.periodo = v.ini && v.fim ? { ini: v.ini, fim: v.fim } : null; d.cfg.periodoEm = v.t;
  return d;
}
async function ctbDefinirPeriodo(d, ini, fim) {
  if (!ini || !fim) throw new Error('Informe as duas datas.');
  if (ini > fim) throw new Error('A data inicial é posterior à final.');
  if (!canWrite()) throw new Error('Para definir o período, ative a edição de notas em Configurações.');
  if (!navigator.onLine) throw new Error('Sem internet não é possível definir o período padrão.');
  const p = { ini, fim, t: Math.max(Date.now(), (d.cfg.periodoEm || 0) + 1) }, txt = JSON.stringify(p), pasta = (IX.items.get(IX.byPath.get(norm(CTB_ARQ))) || {}).p;
  if (!pasta) throw new Error('A pasta de dados do Leitor não foi encontrada.');
  const r = await gw('/me/drive/items/' + encodeURIComponent(pasta) + ':/' + CTB_PER.split('/').pop() + ':/content', txt, { 'Content-Type': 'application/json' });
  if (r && r.id) idb.set('note:' + r.id, txt).catch(() => { });
  LS.set('ctbPer', p); d.cfg.periodo = { ini, fim }; d.cfg.periodoEm = p.t; CTB.pad = { ini, fim };
}

async function ctbLer() {
  const acha = () => IX.byPath.get(norm(CTB_ARQ));
  let id = acha();
  if (navigator.onLine) { try { await ixSync(); } catch (e) { if (e instanceof Redirecting) throw e; } id = acha() || id; }
  if (!id) throw new Error('Os dados da contabilidade ainda não chegaram ao OneDrive. Abra o Obsidian no computador, com o plugin Contabilidade pessoal na versão 1.3.0 ou mais nova, e tente de novo.');
  const it = IX.items.get(id) || {}, sig = id + '|' + (it.h || it.m + '|' + it.s);
  if (CTB.d && CTB.sig === sig) return CTB.d;
  const j = JSON.parse(await readNote(id));
  if (!j || j.v !== 1 || !j.d) throw new Error('O arquivo da contabilidade tem um formato que esta versão do Leitor não reconhece.');
  const d = j.d, plano = new Contab.Plano(d.contas.map(([codigo, nome, reduzido, tipo, caminho, ref]) => ({ codigo, nome, reduzido, tipo, caminho, ref: ref || nome })));
  const lancs = d.lancs.map(([diaNota, ordem, lid, historico, data, filial, ps]) => ({ diaNota, ordem, id: lid, historico, data, filial, partidas: ps.map(([dc, nome, valor]) => ({ dc, conta: plano.ref.get(Contab.chave(nome)), valor })) }));
  if (lancs.some(l => l.partidas.some(p => !p.conta))) throw new Error('O arquivo da contabilidade está incompleto. Abra o Obsidian no computador e tente de novo.');
  LS.set('ctbCfg', d.cfg);
  CTB.d = { plano, lancs, filiais: d.filiais, pendencias: d.pendencias, cfg: d.cfg, padrao: d.cfg.periodo, padraoEm: d.cfg.periodoEm }; CTB.t = j.t; CTB.sig = sig;
  return CTB.d;
}

const ctbHoje = () => { const d = new Date(); return d.getFullYear() + String(d.getMonth() + 1).padStart(2, '0') + String(d.getDate()).padStart(2, '0'); };
function ctbLink(alvo, texto) {
  const [nome, sub] = String(alvo).split('#'), conta = CTB.d.plano.ref.get(Contab.chave(nome));
  const id = (conta && IX.byPath.get(norm(conta.caminho))) || resolve(nome);
  return id ? `<a href="${noteHref(id, sub)}">${esc(texto)}</a>` : esc(texto);
}

/* Histórico com links para notas, anexos e páginas. */
function ctbHistorico(partes, origem) {
  const de = resolve(origem);
  return partes.map(p => {
    if (typeof p === 'string') return esc(p);
    if (p.url) return isExternal(p.url) ? `<a href="${esc(p.url)}" target="_blank" rel="noopener">${esc(p.t)}</a>` : esc(p.t);
    const L = parseLink(p.link), id = resolve(L.file, de);
    if (!id) return `<a class="wl missing" title="Arquivo não encontrado no vault">${esc(p.t)}</a>`;
    return isMd((IX.items.get(id) || {}).n) ? `<a href="${noteHref(id, L.sub)}">${esc(p.t)}</a>` : `<a class="att" href="#" data-att="${esc(id)}">📎 ${esc(p.t)}</a>`;
  }).join('');
}

async function viewContabilidade() {
  currentNote = null; setTitle('Contabilidade');
  view().innerHTML = '<p class="muted">Carregando a contabilidade…</p>';
  let d;
  try { d = await ctbCarregar(); } catch (e) { if (!(e instanceof Redirecting)) { status(''); showError(e); } return; }
  if (!/^#\/contabilidade/.test(location.hash)) return;
  const h = ctbHoje(), pad = d.cfg.periodo || { ini: h.slice(0, 6) + '01', fim: h };
  /* período padrão definido no Obsidian; se ele mudar, acompanha quem ainda estava no anterior */
  if (CTB.r && CTB.pad && CTB.r.ini === CTB.pad.ini && CTB.r.fim === CTB.pad.fim) { CTB.r.ini = pad.ini; CTB.r.fim = pad.fim; }
  CTB.pad = pad;
  if (!CTB.r) { CTB.r = { tipo: 'balancete', ini: pad.ini, fim: pad.fim, contas: [], filial: '', nivel: 0, ocultarZeradas: true, contraReduzido: null }; }
  const abas = [['relatorios', 'Relatórios'], ['plano', 'Plano de contas'], ['pendencias', 'Pendências' + (d.pendencias.length ? ` (${d.pendencias.length})` : '')]];
  view().innerHTML = `<div class="ctb"><div class="ctb-abas">${abas.map(([k, t]) => `<button class="btn ${CTB.aba === k ? '' : 'sec'}" data-aba="${k}">${esc(t)}</button>`).join('')}</div><div id="ctbcorpo"></div>
    <p class="muted">Somente leitura. ${d.plano.contas.length} contas e ${d.lancs.length} lançamentos, gravados pelo computador em ${new Date(CTB.t).toLocaleString('pt-BR', { dateStyle: 'short', timeStyle: 'short' })}.</p></div>`;
  view().querySelectorAll('[data-aba]').forEach(b => { b.onclick = () => { CTB.aba = b.dataset.aba; viewContabilidade(); }; });
  ({ relatorios: ctbRelatorios, plano: ctbPlano, pendencias: ctbPendencias })[CTB.aba]($('#ctbcorpo'), d);
}

function ctbPendencias(el, d) {
  el.innerHTML = d.pendencias.length ? `<p class="muted">Lançamentos com pendência não entram nos relatórios. A correção é feita no Obsidian.</p><ul class="list">${d.pendencias.map(([t, c]) => { const id = IX.byPath.get(norm(c)); return `<li>${id ? `<a href="${noteHref(id)}">${esc(t)}</a>` : esc(t)}</li>`; }).join('')}</ul>` : '<p>Nenhuma pendência.</p>';
}

function ctbPlano(el, d) {
  const cs = d.plano.contas;
  if (!cs.length) { el.innerHTML = '<p>O plano de contas está vazio.</p>'; return; }
  const tem = c => cs.some(x => x.codigo.startsWith(c.codigo + '.')), titulos = cs.filter(c => c.tipo === 'Título').map(c => c.codigo);
  const pinta = () => {
    const todas = titulos.every(c => CTB.fechadas.has(c));
    el.innerHTML = `<p><button class="btn sec" id="ctbtodas">${todas ? 'Expandir tudo' : 'Recolher tudo'}</button></p><div class="ctb-arv">${cs.filter(c => ![...CTB.fechadas].some(f => c.codigo.startsWith(f + '.'))).map(c => {
      const t = c.tipo === 'Título', f = CTB.fechadas.has(c.codigo);
      return `<div class="ctb-c${t ? ' ctb-t' : ''}" style="--n:${Contab.nivelDe(c.codigo) - 1}">${t && tem(c) ? `<button data-c="${esc(c.codigo)}" aria-expanded="${!f}" aria-label="${f ? 'Expandir' : 'Recolher'} ${esc(c.nome)}">${f ? '+' : '−'}</button>` : '<i></i>'}<span>${esc(c.codigo)} ${ctbLink(c.ref, c.nome)} (${esc(c.reduzido)})</span></div>`;
    }).join('')}</div>`;
    $('#ctbtodas').onclick = () => { if (todas) CTB.fechadas.clear(); else titulos.forEach(c => CTB.fechadas.add(c)); pinta(); };
    el.querySelectorAll('[data-c]').forEach(b => { b.onclick = () => { const c = b.dataset.c; if (!CTB.fechadas.delete(c)) CTB.fechadas.add(c); pinta(); }; });
  };
  pinta();
}

function ctbRelatorios(el, d) {
  const r = CTB.r, op = (v, t, s) => `<option value="${esc(v)}" ${String(v) === String(s) ? 'selected' : ''}>${esc(t)}</option>`;
  const iso = x => x ? Contab.isoData(x) : '';
  const pinta = () => {
    r.contas = r.contas.filter(n => d.plano.ref.get(Contab.chave(n)));
    if (r.filial && !d.filiais.some(f => f[2] === r.filial)) r.filial = '';
    el.innerHTML = `<div class="ctb-form">
      <label>Relatório<select id="cr-tipo">${op('diario', 'Livro diário', r.tipo)}${op('razao', 'Livro razão', r.tipo)}${op('balancete', 'Balancete', r.tipo)}</select></label>
      <label>De<input type="date" id="cr-ini" value="${iso(r.ini)}"></label><label>Até<input type="date" id="cr-fim" value="${iso(r.fim)}"></label>
      ${d.filiais.length ? `<label>Filial<select id="cr-filial">${op('', 'Todas', r.filial)}${d.filiais.map(f => op(f[2], f[0] + ' ' + f[1], r.filial)).join('')}</select></label>` : ''}
      ${r.tipo === 'balancete' ? `<label>Até o nível<select id="cr-nivel">${op(0, 'Todos', r.nivel)}${[1, 2, 3, 4, 5, 6, 7, 8, 9].map(n => op(n, n, r.nivel)).join('')}</select></label>` : ''}
      ${r.tipo === 'razao' ? `<label>Contas ou grupos<select id="cr-conta"><option value="">${r.contas.length ? 'Acrescentar…' : 'Todas (toque para escolher)'}</option>${d.plano.contas.map(c => op(c.ref, c.codigo + ' ' + c.nome + ' (' + c.reduzido + ')', null)).join('')}</select></label>` : ''}
      </div>${r.tipo === 'razao' && r.contas.length ? `<p>${r.contas.map(n => `<button class="btn sec ctb-chip" data-x="${esc(n)}">${esc(d.plano.rotulo(d.plano.ref.get(Contab.chave(n))))} ×</button>`).join(' ')}</p>` : ''}
      <p class="muted" id="cr-pad">${d.cfg.periodo ? `Período padrão: ${Contab.fmtData(d.cfg.periodo.ini)} a ${Contab.fmtData(d.cfg.periodo.fim)}.` : 'Nenhum período padrão definido.'}</p>
      <p id="cr-padb"><button class="btn sec ctb-chip" id="cr-def">Definir este período como padrão</button> <button class="btn sec ctb-chip" id="cr-vol">Voltar ao padrão</button></p>
      ${r.tipo !== 'diario' ? `<p><label><input type="checkbox" id="cr-zero" ${r.ocultarZeradas ? 'checked' : ''}> Ocultar contas sem saldo e sem movimento</label></p>` : ''}
      ${r.tipo === 'razao' ? `<p><label><input type="checkbox" id="cr-red" ${r.contraReduzido ?? d.cfg.contraReduzido ? 'checked' : ''}> Contrapartida só com o código reduzido</label></p>` : ''}
      <p><button class="btn" id="cr-gerar">Gerar</button></p><div id="cr-saida" class="ctb-mono"></div>`;
    const liga = (id, fn) => { const x = el.querySelector(id); if (x) x.onchange = () => fn(x); };
    liga('#cr-tipo', x => { r.tipo = x.value; pinta(); });
    const mostra = () => { const p = d.cfg.periodo; el.querySelector('#cr-padb').hidden = !!p && r.ini === p.ini && r.fim === p.fim; el.querySelector('#cr-vol').hidden = !p; };
    mostra();
    el.querySelector('#cr-def').onclick = async ev => { const b = ev.target; b.disabled = true; try { await ctbDefinirPeriodo(d, r.ini, r.fim); toast('Período padrão definido.'); pinta(); } catch (e) { b.disabled = false; if (!(e instanceof Redirecting)) alert(e.message || e); } };
    el.querySelector('#cr-vol').onclick = () => { r.ini = d.cfg.periodo.ini; r.fim = d.cfg.periodo.fim; pinta(); };
    liga('#cr-ini', x => { r.ini = Contab.lerData(x.value); mostra(); }); liga('#cr-fim', x => { r.fim = Contab.lerData(x.value); mostra(); });
    liga('#cr-filial', x => { r.filial = x.value; }); liga('#cr-nivel', x => { r.nivel = +x.value; }); liga('#cr-zero', x => { r.ocultarZeradas = x.checked; }); liga('#cr-red', x => { r.contraReduzido = x.checked; });
    liga('#cr-conta', x => { if (x.value && !r.contas.includes(x.value)) r.contas.push(x.value); pinta(); });
    el.querySelectorAll('[data-x]').forEach(b => { b.onclick = () => { r.contas = r.contas.filter(n => n !== b.dataset.x); pinta(); }; });
    $('#cr-gerar').onclick = () => { r.gerado = true; ctbGerar($('#cr-saida'), d); };
    if (r.gerado) ctbGerar($('#cr-saida'), d);
  };
  pinta();
}

/* Nota de conta: mostra o razão da conta (ou do grupo) antes do cadastro. Quem vem de um relatório mantém o período dele. */
async function ctbRazaoDaNota(el, id, per) {
  let d; try { d = await ctbCarregar(); } catch (e) { if (e instanceof Redirecting) return; el.innerHTML = `<div class="err">${esc(e.message || e)}</div>`; return; }
  const c = d.plano.contas.find(x => norm(x.caminho) === norm(pathOf(id))); if (!c || !el.isConnected) return;
  const r = { tipo: 'razao', contas: [c.ref], filial: '', ocultarZeradas: true, contraReduzido: CTB.r ? CTB.r.contraReduzido : null, ...(per || d.cfg.periodo || Contab.periodoDaConta({ plano: d.plano, lancs: Contab.ordenar(d.lancs, d.cfg.dataRelatorio), conta: c, hoje: ctbHoje() })) };
  el.innerHTML = `<div class="ctb"><div class="ctb-form"><label>De<input type="date" id="cz-ini" value="${Contab.isoData(r.ini)}"></label><label>Até<input type="date" id="cz-fim" value="${Contab.isoData(r.fim)}"></label></div><div id="cz-saida" class="ctb-mono"></div></div>`;
  const s = el.querySelector('#cz-saida'), gera = () => ctbGerar(s, d, r);
  for (const k of ['ini', 'fim']) el.querySelector('#cz-' + k).onchange = ev => { r[k] = Contab.lerData(ev.target.value); gera(); };
  gera();
}

function ctbGerar(el, d, r = CTB.r) {
  if (!r.ini || !r.fim) { el.innerHTML = '<div class="err">Informe as duas datas.</div>'; return; }
  if (r.ini > r.fim) { el.innerHTML = '<div class="err">A data inicial é posterior à final.</div>'; return; }
  const contas = r.contas.map(n => d.plano.ref.get(Contab.chave(n))), filial = d.filiais.find(f => f[2] === r.filial);
  const lancs = Contab.ordenar(filial ? d.lancs.filter(l => l.filial === r.filial) : d.lancs, d.cfg.dataRelatorio);
  const rel = { diario: Contab.relDiario, razao: Contab.relRazao, balancete: Contab.relBalancete }[r.tipo]({ plano: d.plano, lancs, ini: r.ini, fim: r.fim, contas, nivel: r.nivel, ocultarZeradas: r.ocultarZeradas, contraReduzido: r.contraReduzido ?? d.cfg.contraReduzido });
  const cel = c => { if (typeof c === 'string') c = { t: c }; return `<td${c.num ? ' class="ctb-num"' : c.fixo ? ' style="white-space:nowrap"' : ''}>${c.link ? ctbLink(c.link, c.t) : c.partes ? ctbHistorico(c.partes, c.origem) : esc(c.t)}</td>`; };
  el.innerHTML = `<h2 class="sec">${esc(rel.titulo)}</h2><p>Período de ${Contab.fmtData(r.ini)} a ${Contab.fmtData(r.fim)}.${filial ? ` Filial ${esc(filial[0] + ' ' + filial[1])}.` : ''}${r.tipo === 'razao' && contas.length ? ` Contas: ${esc(contas.map(c => d.plano.rotulo(c)).join(', '))}.` : ''}</p>
    ${d.pendencias.length ? `<div class="err">Há ${d.pendencias.length} pendência(s). Lançamentos com erro não estão neste relatório.</div>` : ''}
    ${rel.vazio ? '<p class="muted">Não há movimento para mostrar.</p>' : rel.secoes.map((s, k) => `${k ? '<hr>' : ''}${s.acima && s.acima.length ? `<p>${s.acima.map(c => `<strong>${ctbLink(c.link, c.t)}</strong>`).join('<br>')}</p>` : ''}${s.titulo ? `<h3>${ctbLink(s.titulo.link, s.titulo.t)}</h3>` : ''}<div class="btable ctb-rel"><table><thead><tr>${s.cols.map((c, i) => `<th${s.num[i] ? ' class="ctb-num"' : ''}>${esc(c)}</th>`).join('')}</tr></thead><tbody>${s.linhas.map(l => `<tr class="${l.total ? 'ctb-total' : l.grupo || l.sub ? 'ctb-t' : ''}">${l.cel.map(cel).join('')}</tr>`).join('')}</tbody></table></div>`).join('')}`;
  el.querySelectorAll('a[href^="#/n/"]').forEach(a => { a.onclick = () => { CTB.per = { ini: r.ini, fim: r.fim, filial: r.filial }; }; });
  el.querySelectorAll('.ctb-rel table').forEach((t, i) => Contab.fixarColunas(t, rel.secoes[i].larg));
}
