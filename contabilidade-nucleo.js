/* Núcleo do plugin Contabilidade pessoal (gerado de src/nucleo.js; mesmo código dos relatórios do Obsidian). */
var Contab = (() => {
  var __getOwnPropNames = Object.getOwnPropertyNames;
  var __commonJS = (cb, mod) => function __require() {
    try {
      return mod || (0, cb[__getOwnPropNames(cb)[0]])((mod = { exports: {} }).exports, mod), mod.exports;
    } catch (e) {
      throw mod = 0, e;
    }
  };

  // src/nucleo.js
  var require_nucleo = __commonJS({
    "src/nucleo.js"(exports, module) {
      var RE_SEG = /^[A-Za-z0-9]{1,5}$/;
      var MAX_NIVEIS = 9;
      var semAcento = (s) => String(s == null ? "" : s).normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().replace(/\s+/g, " ").trim();
      var chave = (s) => String(s == null ? "" : s).normalize("NFC").toLowerCase().trim();
      function lerValor(txt) {
        let s = String(txt == null ? "" : txt).replace(/R\$/i, "").replace(/[\s\u00a0]/g, "");
        if (/^\d{1,3}(\.\d{3})+(,\d{1,2})?$/.test(s) || /^\d+(,\d{1,2})?$/.test(s)) s = s.replace(/\./g, "").replace(",", ".");
        else if (!/^\d+\.\d{1,2}$/.test(s)) return null;
        const [i, d = ""] = s.split(".");
        const v = Number(i) * 100 + Number((d + "00").slice(0, 2));
        return Number.isSafeInteger(v) ? v : null;
      }
      function fmtValor(c) {
        const n = Math.abs(c);
        return (c < 0 ? "-" : "") + String(Math.floor(n / 100)).replace(/\B(?=(\d{3})+$)/g, ".") + "," + String(n % 100).padStart(2, "0");
      }
      var fmtSaldo = (c) => c === 0 ? "0,00" : fmtValor(Math.abs(c)) + (c > 0 ? " D" : " C");
      function dataValida(d) {
        if (!/^\d{8}$/.test(d)) return false;
        const a = +d.slice(0, 4), m = +d.slice(4, 6), x = +d.slice(6);
        const t = new Date(Date.UTC(a, m - 1, x));
        return a >= 1e3 && t.getUTCMonth() === m - 1 && t.getUTCDate() === x;
      }
      function lerData(txt) {
        const s = String(txt || "").trim().replace(/^\[\[([^\]|#]+).*\]\]$/, "$1").trim();
        let d = null, m;
        if (/^\d{8}$/.test(s)) d = s;
        else if (m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/)) d = m[3] + m[2].padStart(2, "0") + m[1].padStart(2, "0");
        else if (m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/)) d = m[1] + m[2] + m[3];
        return d && dataValida(d) ? d : null;
      }
      var fmtData = (d) => `${d.slice(6)}/${d.slice(4, 6)}/${d.slice(0, 4)}`;
      var isoData = (d) => `${d.slice(0, 4)}-${d.slice(4, 6)}-${d.slice(6)}`;
      var paiDe = (cod) => cod.includes(".") ? cod.slice(0, cod.lastIndexOf(".")) : "";
      var nivelDe = (cod) => cod.split(".").length;
      function erroCodigo(cod) {
        const seg = String(cod || "").split(".");
        if (seg.length > MAX_NIVEIS) return `O código aceita no máximo ${MAX_NIVEIS} níveis.`;
        if (!seg.every((s) => RE_SEG.test(s))) return "Cada nível do código deve ter de 1 a 5 letras ou algarismos, com os níveis separados por ponto.";
        return null;
      }
      function compararCodigos(a, b) {
        const x = a.split("."), y = b.split(".");
        for (let i = 0; i < Math.min(x.length, y.length); i++) {
          if (x[i] === y[i]) continue;
          if (/^\d+$/.test(x[i]) && /^\d+$/.test(y[i]) && +x[i] !== +y[i]) return +x[i] - +y[i];
          return x[i] < y[i] ? -1 : 1;
        }
        return x.length - y.length;
      }
      var SIMBOLO = "!";
      var semSimbolo = (t) => String(t == null ? "" : t).replace(/^[\s!@]+/, "").replace(/\s+$/, "");
      var linkConta = (c) => `[[${c.ref}|${c.rot || c.nome}]]`;
      function erroNome(nome) {
        if (!nome) return "Informe o nome da conta.";
        if (/[\\/:*?"<>|#^[\]]/.test(nome)) return 'O nome não pode conter os caracteres \\ / : * ? " < > | # ^ [ ].';
        if (/[. ]$/.test(nome)) return "O nome não pode terminar com ponto ou espaço.";
        if (nome.length > 150) return "O nome é longo demais.";
        return null;
      }
      var Plano = class {
        constructor(contas) {
          this.contas = contas.slice().sort((a, b) => compararCodigos(a.codigo, b.codigo));
          this.ref = /* @__PURE__ */ new Map();
          this.codigo = /* @__PURE__ */ new Map();
          this.reduzido = /* @__PURE__ */ new Map();
          this.nomes = /* @__PURE__ */ new Map();
          this.soltos = /* @__PURE__ */ new Map();
          for (const c of this.contas) {
            const por = (m, k) => {
              if (k && !m.has(k)) m.set(k, c);
            };
            const junta = (m, k) => {
              if (!m.has(k)) m.set(k, []);
              m.get(k).push(c);
            };
            c.nome = semSimbolo(c.nome);
            if (!c.ref) c.ref = SIMBOLO + c.nome;
            por(this.ref, chave(c.ref));
            por(this.codigo, c.codigo);
            por(this.reduzido, chave(c.reduzido));
            junta(this.nomes, chave(c.nome));
            junta(this.soltos, semAcento(c.nome));
          }
          for (const c of this.contas) {
            c.repetida = this.nomes.get(chave(c.nome)).length > 1;
            c.rot = this.rotulo(c);
          }
        }
        /* Nome para mostrar e digitar: com o reduzido só quando há outra conta de mesmo nome. */
        rotulo(c) {
          return (this.nomes.get(chave(c.nome)) || []).length > 1 ? `${c.nome} (${c.reduzido})` : c.nome;
        }
        /* Contas de mesmo nome quando o texto, sozinho, não permite saber qual é. */
        repetidas(ref) {
          const s = String(ref || "").trim();
          if (!s || s.startsWith("[[") || this.achar(s)) return [];
          const l = this.nomes.get(chave(semSimbolo(s))) || this.soltos.get(semAcento(semSimbolo(s))) || [];
          return l.length > 1 ? l : [];
        }
        /* Aceita link, nome (com ou sem o símbolo), código reduzido ou classificação. */
        achar(ref) {
          const s = String(ref || "").trim();
          const porNome = (x) => {
            const t = semSimbolo(x), l = this.nomes.get(chave(t)) || this.soltos.get(semAcento(t)) || [];
            if (l.length) return l.length === 1 ? l[0] : null;
            const r = t.match(/^(.*\S)\s*\(([^()\s]+)\)$/);
            return r ? (this.soltos.get(semAcento(r[1])) || []).find((c) => chave(c.reduzido) === chave(r[2])) || null : null;
          };
          const m = s.match(/^\[\[([^\]|#]+)(?:[#|][^\]]*)?\]\]$/);
          if (m) {
            const k = m[1].split("/").pop().replace(/\.md$/i, "");
            return this.ref.get(chave(k)) || porNome(k);
          }
          return /^[!@]/.test(s) ? porNome(s) : this.reduzido.get(chave(s)) || this.codigo.get(s) || porNome(s);
        }
        filhos(cod) {
          return this.contas.filter((c) => paiDe(c.codigo) === cod);
        }
        descendentes(cod) {
          return this.contas.filter((c) => c.codigo.startsWith(cod + "."));
        }
        proximoReduzido() {
          let n = 0;
          for (const c of this.contas) if (/^\d+$/.test(c.reduzido)) n = Math.max(n, +c.reduzido);
          return String(n + 1);
        }
        proximoCodigo(pai) {
          const f = this.filhos(pai).map((c) => c.codigo.split(".").pop()).filter((s) => /^\d+$/.test(s));
          let larg = [1, 2, 3, 4, 4, 4, 4, 4, 4][pai ? nivelDe(pai) : 0] || 4, n = 0;
          for (const s of f) if (+s >= n) {
            n = +s;
            larg = Math.max(s.length, String(n + 1).length);
          }
          return (pai ? pai + "." : "") + String(n + 1).padStart(larg, "0");
        }
        erros() {
          const e = [], vistos = { codigo: /* @__PURE__ */ new Map(), reduzido: /* @__PURE__ */ new Map(), nome: /* @__PURE__ */ new Map() };
          for (const c of this.contas) {
            const add = (t) => e.push({ conta: c, texto: `${c.nome}: ${t}` });
            const ec = erroCodigo(c.codigo);
            if (ec) add(ec);
            const en = erroNome(c.nome);
            if (en) add(en);
            if (!c.tipo) add("o tipo deve ser Analítica ou Título.");
            if (!c.reduzido) add("falta o código reduzido.");
            for (const [campo, rot] of [["codigo", "código"], ["reduzido", "código reduzido"]]) {
              const k = chave(c[campo]);
              if (!k) continue;
              if (vistos[campo].has(k)) add(`${rot} ${c[campo]} repetido em ${vistos[campo].get(k)}.`);
              else vistos[campo].set(k, c.nome);
            }
            const p = paiDe(c.codigo), kn = p + "|" + chave(c.nome);
            if (vistos.nome.has(kn)) add(`nome repetido no mesmo grupo (códigos ${vistos.nome.get(kn)} e ${c.codigo}).`);
            else vistos.nome.set(kn, c.codigo);
            if (p && !ec) {
              const pai = this.codigo.get(p);
              if (!pai) add(`não existe a conta superior de código ${p}.`);
              else if (pai.tipo === "Analítica") add(`a conta superior ${pai.nome} é analítica e não aceita contas filhas.`);
            }
          }
          return e;
        }
      };
      var RE_LANC = /^[-*+]\s+(?:\*\*)?Lançamento(?:\*\*)?\s*:\s*(.*?)(?:\s+\^([A-Za-z0-9-]+))?\s*$/i;
      var RE_ID_SO = /^\^([A-Za-z0-9-]+)$/;
      var RE_PARTIDA = /^(D|C|Débito|Crédito|Conta devedora|Conta credora)(?:\s*:\s*|\s+(?=\[\[|[@!]|\d))(.*)$/i;
      var RE_CAMPO = /^(Data informada|Filial|Histórico padrão|Documento|Fornecedor)\s*:\s*(.*)$/i;
      var RE_PLANILHA = /!?\[\[([^\]|#]+\.(?:xlsx|xlsm|csv))(?:[|#][^\]]*)?\]\]|\[[^\]]*\]\(<?([^)>]+\.(?:xlsx|xlsm|csv))>?\)/i;
      var CAMPOS = { "data informada": "dataTxt", filial: "filial", "histórico padrão": "padrao", documento: "documento", fornecedor: "fornecedor" };
      function lerPartida(txt) {
        const s = txt.trim();
        let m = s.match(/^(\[\[[^\]]+\]\])\s*(.*)$/);
        if (!m) {
          m = s.match(/^(.*?)\s+((?:R\$\s*)?[\d.,]+)$/i);
          if (!m) return { conta: s, valor: null };
        }
        return { conta: m[1].trim(), valor: lerValor(m[2]) };
      }
      function acharSecoes(linhas, titulo) {
        const alvo = semAcento(titulo), saida = [];
        let i = 0, cerca = null, aberta = null;
        if (linhas[0] === "---") {
          const f = linhas.indexOf("---", 1);
          if (f > 0) i = f + 1;
        }
        for (; i < linhas.length; i++) {
          const c = linhas[i].match(/^\s*(`{3,}|~{3,})/);
          if (c) {
            if (!cerca) cerca = c[1];
            else if (c[1][0] === cerca[0] && c[1].length >= cerca.length) cerca = null;
            continue;
          }
          if (cerca) continue;
          const h = linhas[i].match(/^(#{1,6})\s+(.*?)\s*#*\s*$/);
          if (!h) continue;
          if (aberta && h[1].length <= aberta.nivel) {
            aberta.fim = i;
            saida.push(aberta);
            aberta = null;
          }
          if (!aberta && semAcento(h[2].replace(/^\[\[(?:[^\]|]*\|)?([^\]]*)\]\]$/, "$1")) === alvo) aberta = { ini: i, fim: linhas.length, nivel: h[1].length };
        }
        if (aberta) saida.push(aberta);
        return saida;
      }
      function lerDiario(texto, titulo) {
        const linhas = texto.replace(/\r\n/g, "\n").split("\n");
        const secoes = acharSecoes(linhas, titulo), lancs = [], orfas = [], planilhas = [];
        linhas.forEach((l, i) => {
          const m = l.match(RE_PLANILHA);
          if (m) planilhas.push({ linha: i, raw: l, alvo: m[1] || decodeURIComponent(m[2].replace(/%(?![0-9a-f]{2})/gi, "%25")), convertida: /\(convertida em \d+ lançamento/.test(l), naSecao: secoes.some((s) => i > s.ini && i < s.fim) });
        });
        for (const s of secoes) {
          for (let i = s.ini + 1; i < s.fim; i++) {
            const cab = linhas[i].match(RE_LANC);
            if (!cab) {
              const f = linhas[i].match(/^\s*[-*+]\s+(.*)$/);
              if (f && RE_PARTIDA.test(f[1])) orfas.push({ linha: i, raw: linhas[i] });
              continue;
            }
            let fim = i + 1;
            for (let j = i + 1; j < s.fim; j++) {
              if (/^\s+\S/.test(linhas[j])) fim = j + 1;
              else if (linhas[j].trim() !== "") break;
            }
            const so = cab[1].match(RE_ID_SO);
            const l = { ini: i, fim, raw: linhas.slice(i, fim).join("\n"), historico: so ? "" : cab[1].trim(), id: so ? so[1] : cab[2] || "", dataTxt: "", filial: "", padrao: "", documento: "", fornecedor: "", partidas: [], extras: [] };
            for (let j = i + 1; j < fim; j++) {
              const c = linhas[j].match(/^\s+[-*+]\s+(.*?)\s*$/);
              let m;
              if (c && (m = c[1].match(RE_CAMPO))) l[CAMPOS[m[1].toLowerCase().normalize("NFC")]] = m[2];
              else if (c && (m = c[1].match(RE_PARTIDA))) l.partidas.push({ dc: /^(d|conta d)/i.test(m[1]) ? "D" : "C", ...lerPartida(m[2]) });
              else if (linhas[j].trim()) l.extras.push(linhas[j]);
            }
            lancs.push(l);
            i = fim - 1;
          }
        }
        return { linhas, secoes, lancs, orfas, planilhas: planilhas.filter((p) => !lancs.some((l) => p.linha >= l.ini && p.linha < l.fim)) };
      }
      var SEM_NUMERO = "?";
      var numeroDe = (id) => /^\d{1,7}$/.test(String(id || "")) ? +id : 0;
      var fmtNumero = (n) => String(n).padStart(6, "0");
      var idAntigo = (id) => /^lc-/.test(id) || /^\d{8}-\d+$/.test(id);
      var idATrocar = (id) => !id || idAntigo(id);
      function numerar(texto, titulo, blocos, seq) {
        const novo = /^(.*) \^\?$/m;
        if (!blocos.some((b) => b !== null && novo.test(b))) return blocos;
        seq = seq || { n: 0 };
        seq.n = Math.max(seq.n, ...lerDiario(texto, titulo).lancs.map((l) => numeroDe(l.id)));
        return blocos.map((b) => b === null ? b : b.replace(novo, (t, a) => `${a} ^${fmtNumero(++seq.n)}`));
      }
      var limpar = (s) => String(s || "").split(/(\[\[[^\]\n]*\]\]|\]\([^)\n]*\))/).map((x, i) => i % 2 ? x : x.replace(/\s+/g, " ")).join("").trim();
      function partesHistorico(txt) {
        const r = [], re = /!?\[\[([^\[\]|\n]+)(?:\|([^\[\]\n]*))?\]\]|!?\[([^\[\]\n]*)\]\(<?([^()<>\n]+)>?\)/g, s = String(txt || "");
        let m, i = 0;
        while (m = re.exec(s)) {
          if (m.index > i) r.push(s.slice(i, m.index));
          if (m[1]) {
            const n = m[1].split("/").pop().replace(/\.md(?=#|$)/i, "").replace(/#\^?/g, " > ").trim(), h = n.match(/^[0-9a-f]{32}\.(\w+)$/i);
            r.push({ t: (m[2] || "").trim() || (h ? `anexo ${h[1].toLowerCase()}` : n), link: m[1].trim() });
          } else {
            const ext = /^[a-z][a-z0-9+.-]*:/i.test(m[4]);
            let a = m[4];
            if (!ext) {
              try {
                a = decodeURIComponent(a);
              } catch (e) {
              }
            }
            r.push(ext ? { t: m[3] || a, url: a } : { t: m[3] || a.split("/").pop(), link: a });
          }
          i = re.lastIndex;
        }
        if (i < s.length) r.push(s.slice(i));
        return r;
      }
      var textoHistorico = (t) => partesHistorico(t).map((p) => typeof p === "string" ? p : p.t).join("");
      function escreverLancamento(l) {
        const conta = (c) => typeof c === "string" ? c : linkConta(c);
        const s = [`- Lançamento: ${limpar(l.historico)} ^${l.id || SEM_NUMERO}`, `	- Data informada: [[${l.data}]]`];
        if (l.filial) s.push(`	- Filial: ${limpar(l.filial)}`);
        if (l.padrao) s.push(`	- Histórico padrão: ${limpar(l.padrao)}`);
        if (l.documento) s.push(`	- Documento: ${limpar(l.documento)}`);
        if (l.fornecedor) s.push(`	- Fornecedor: ${limpar(l.fornecedor)}`);
        for (const dc of ["D", "C"]) for (const p of l.partidas) if (p.dc === dc) s.push(`	- ${dc}: ${conta(p.conta)} ${fmtValor(p.valor)}`);
        return s.concat(l.extras || []).join("\n");
      }
      var somar = (ps, dc) => ps.reduce((t, p) => t + (p.dc === dc ? p.valor || 0 : 0), 0);
      function analisar(l, plano, acharFilial, diaNota) {
        const erros = [];
        const data = l.dataTxt ? lerData(l.dataTxt) : diaNota;
        if (!data) erros.push(`Data informada inválida: ${l.dataTxt}.`);
        const partidas = l.partidas.map((p) => {
          const conta = plano.achar(p.conta);
          if (!conta) {
            const rep = plano.repetidas(p.conta);
            erros.push(rep.length ? `Há mais de uma conta chamada ${rep[0].nome}. Indique também o reduzido: ${rep.map((c2) => plano.rotulo(c2)).join(" ou ")}.` : `Conta inexistente: ${p.conta || "(vazia)"}.`);
          } else if (conta.tipo !== "Analítica") erros.push(`A conta ${conta.nome} é título e não aceita lançamentos.`);
          if (!p.valor) erros.push(`Valor ausente, zerado ou inválido na conta ${p.conta || "(vazia)"}.`);
          return { dc: p.dc, conta, ref: p.conta, valor: p.valor };
        });
        if (!partidas.some((p) => p.dc === "D")) erros.push("Falta a conta devedora.");
        if (!partidas.some((p) => p.dc === "C")) erros.push("Falta a conta credora.");
        const d = somar(partidas, "D"), c = somar(partidas, "C");
        if (d !== c) erros.push(`Débitos (${fmtValor(d)}) diferentes dos créditos (${fmtValor(c)}).`);
        if (!limpar(l.historico)) erros.push("Falta o histórico.");
        const filial = l.filial ? acharFilial(l.filial) : null;
        if (l.filial && !filial) erros.push(`Filial inexistente: ${l.filial}.`);
        return { ...l, data, diaNota, partidas, filialObj: filial, erros };
      }
      function inserirNaSecao(texto, titulo, blocos, seq) {
        blocos = numerar(texto, titulo, blocos, seq);
        const nl = texto.includes("\r\n") ? "\r\n" : "\n";
        const { linhas, secoes, lancs } = lerDiario(texto, titulo);
        const novas = blocos.join("\n").split("\n");
        if (secoes.length) {
          const s = secoes[0], doBloco = lancs.filter((l) => l.ini > s.ini && l.fim <= s.fim);
          let pos;
          if (doBloco.length) pos = doBloco[doBloco.length - 1].fim;
          else {
            pos = s.fim;
            while (pos > s.ini + 1 && !linhas[pos - 1].trim()) pos--;
            novas.unshift("");
          }
          if (pos < linhas.length && linhas[pos].trim()) novas.push("");
          linhas.splice(pos, 0, ...novas);
        } else {
          let pos = acharSecoes(linhas, "Veja")[0]?.ini;
          if (pos === void 0) {
            pos = linhas.length;
            while (pos > 0 && !linhas[pos - 1].trim()) pos--;
            linhas.length = pos;
          }
          const antes = pos > 0 && linhas[pos - 1].trim() ? [""] : [];
          linhas.splice(pos, 0, ...antes, `# ${titulo}`, "", ...novas, "");
        }
        return linhas.join(nl);
      }
      function localizar(lido, alvo) {
        if (lido.lancs[alvo.ordem]?.raw === alvo.raw) return alvo.ordem;
        const c = lido.lancs.map((l, i) => i).filter((i) => lido.lancs[i].raw === alvo.raw);
        if (c.length === 1) return c[0];
        throw new Error("O lançamento foi alterado no diário depois de aberto. Nada foi gravado; abra-o novamente.");
      }
      function trocarLancamento(texto, titulo, alvo, bloco, seq) {
        [bloco] = numerar(texto, titulo, [bloco], seq);
        const nl = texto.includes("\r\n") ? "\r\n" : "\n", lido = lerDiario(texto, titulo);
        const l = lido.lancs[localizar(lido, alvo)];
        lido.linhas.splice(l.ini, l.fim - l.ini, ...bloco === null ? [] : bloco.split("\n"));
        return lido.linhas.join(nl);
      }
      function moverLancamento(texto, titulo, alvo, passo) {
        const nl = texto.includes("\r\n") ? "\r\n" : "\n", lido = lerDiario(texto, titulo);
        const i = localizar(lido, alvo), j = i + passo;
        if (j < 0 || j >= lido.lancs.length) return texto;
        const a = lido.lancs[Math.min(i, j)], b = lido.lancs[Math.max(i, j)], L = lido.linhas;
        return [...L.slice(0, a.ini), ...L.slice(b.ini, b.fim), ...L.slice(a.fim, b.ini), ...L.slice(a.ini, a.fim), ...L.slice(b.fim)].join(nl);
      }
      function comporHistorico(modelo, dados) {
        const v = { documento: dados.documento, fornecedor: dados.fornecedor, "conta devedora": dados.devedora, "conta credora": dados.credora };
        return limpar(String(modelo || "").replace(/\{([^}]+)\}/g, (t, k) => semAcento(k) in v ? v[semAcento(k)] || "" : t));
      }
      var nomesContas = (ps, dc) => [...new Set(ps.filter((p) => p.dc === dc && p.conta).map((p) => p.conta.nome))].join(", ");
      function ordenar(lancs, criterio) {
        const d = (l) => criterio === "lancamento" ? l.diaNota : l.data;
        return lancs.map((l) => ({ ...l, dataRel: d(l) })).sort((a, b) => a.dataRel < b.dataRel ? -1 : a.dataRel > b.dataRel ? 1 : a.diaNota < b.diaNota ? -1 : a.diaNota > b.diaNota ? 1 : a.ordem - b.ordem);
      }
      var cLanc = (l, t) => ({ t, link: l.diaNota + (l.id ? "#^" + l.id : "") });
      var cConta = (c, t) => ({ t: t || c.nome, link: c.ref });
      var num = (t) => ({ t, num: true });
      var cHist = (l) => {
        const p = partesHistorico(l.historico);
        return p.some((x) => typeof x !== "string") ? { t: textoHistorico(l.historico), partes: p, md: l.historico, origem: l.diaNota } : l.historico;
      };
      function igualarColunas(r) {
        const txt = (c) => typeof c === "string" ? c : c.t;
        let n = 0;
        for (const s of r.secoes) {
          s.num = s.cols.map((_, i) => s.linhas.some((l) => l.cel[i] && l.cel[i].num));
          s.num.forEach((e, i) => {
            if (e) n = Math.max(n, s.cols[i].length, ...s.linhas.map((l) => txt(l.cel[i]).length));
          });
        }
        for (const s of r.secoes) s.cols = s.cols.map((c, i) => s.num[i] ? c.replace(/ /g, " ").padStart(n, " ") : c);
        const porCab = /* @__PURE__ */ new Map(), cab = (s) => cabecalho(s.cols);
        for (const s of r.secoes) porCab.set(cab(s), s.cols.map((c, i) => Math.max((porCab.get(cab(s)) || [])[i] || 0, c.length, ...s.linhas.map((l) => txt(l.cel[i]).length))));
        for (const s of r.secoes) s.larg = porCab.get(cab(s));
        return r;
      }
      var cabecalho = (cols) => cols.map((c) => String(c).replace(/&nbsp;|\u00a0/g, " ").trim()).join("|");
      function largurasDoTexto(texto) {
        const m = /* @__PURE__ */ new Map(), nums = /* @__PURE__ */ new Map();
        let cab = null, maior = 0;
        const ver = (x) => x.replace(/!?\[\[(?:[^\]|\\]*\\?\|)?([^\]]*)\]\]/g, "$1").replace(/\*\*/g, "").replace(/&nbsp;|\u00a0/g, " ").trim();
        for (const l of String(texto).split(/\r?\n/)) {
          if (!/^\|.*\|\s*$/.test(l)) {
            cab = null;
            continue;
          }
          const c = l.trim().slice(1, -1).split(/(?<!\\)\|/).map(ver);
          if (!cab) {
            cab = c.join("|");
            if (!m.has(cab)) m.set(cab, c.map(() => 0));
          }
          if (c.every((x) => /^:?-+:?$/.test(x))) {
            nums.set(cab, c.map((x) => /[^:]:$/.test(x)));
            continue;
          }
          const g = m.get(cab);
          c.forEach((x, i) => {
            if (i < g.length) g[i] = Math.max(g[i], x.length);
          });
        }
        for (const [k, g] of m) (nums.get(k) || []).forEach((e, i) => {
          if (e) maior = Math.max(maior, g[i]);
        });
        for (const [k, g] of m) (nums.get(k) || []).forEach((e, i) => {
          if (e) g[i] = maior;
        });
        return m;
      }
      function fixarColunas(tabela, larg) {
        const ths = [...tabela.querySelectorAll("thead th")], nomes = ths.map((t) => t.textContent.replace(/\u00a0/g, " ").trim());
        const achar = larg instanceof Map ? larg.get(nomes.join("|")) : larg;
        if (!achar || !ths.length || achar.length !== ths.length) return;
        const livre = nomes.includes("Histórico") ? "Histórico" : "Conta";
        if (!nomes.includes(livre)) return;
        const d = tabela.ownerDocument, g = d.createElement("colgroup");
        let soma = 0;
        nomes.forEach((n, i) => {
          const c = d.createElement("col");
          if (n !== livre) {
            const w = n === "Conta" || n === "Contrapartida" ? Math.min(achar[i], 30) : achar[i];
            soma += w;
            c.style.width = `calc(${w}ch + 2 * var(--ctb-margem, 5px) + 2px)`;
          }
          g.appendChild(c);
        });
        tabela.querySelectorAll(":scope > colgroup").forEach((x) => x.remove());
        tabela.prepend(g);
        tabela.classList.add("ctb-fixa");
        tabela.style.setProperty("--ctb-minimo", `calc(${soma + 24}ch + ${nomes.length * 2} * var(--ctb-margem, 5px) + ${nomes.length * 2}px)`);
      }
      function relDiario(o) {
        const cols = ["Data", "Lançamento", "Código", "Conta", "Histórico", "Débito", "Crédito"], linhas = [];
        let n = 0, td = 0, tc = 0;
        for (const l of o.lancs) {
          if (l.dataRel < o.ini || l.dataRel > o.fim) continue;
          n++;
          [...l.partidas.filter((p) => p.dc === "D"), ...l.partidas.filter((p) => p.dc === "C")].forEach((p, i) => {
            if (p.dc === "D") td += p.valor;
            else tc += p.valor;
            linhas.push({ inicio: i === 0, cel: [i ? "" : cLanc(l, fmtData(l.dataRel)), i ? "" : { t: l.id, fixo: true }, p.conta.codigo, cConta(p.conta), cHist(l), num(p.dc === "D" ? fmtValor(p.valor) : ""), num(p.dc === "C" ? fmtValor(p.valor) : "")] });
          });
        }
        if (n) linhas.push({ total: true, cel: ["Total", "", "", "", "", num(fmtValor(td)), num(fmtValor(tc))] });
        return igualarColunas({ titulo: "Livro diário", secoes: [{ cols, linhas }], vazio: !n });
      }
      function contasEscolhidas(plano, escolhidas) {
        const an = plano.contas.filter((c) => c.tipo === "Analítica");
        if (!escolhidas || !escolhidas.length) return an;
        return an.filter((c) => escolhidas.some((e) => c.codigo === e.codigo || c.codigo.startsWith(e.codigo + ".")));
      }
      var tituloConta = (c) => ({ t: `${c.codigo} ${c.nome} (${c.reduzido})`, link: c.ref });
      function relRazao(o) {
        const red = o.contraReduzido, cols = ["Data", "Lançamento", red ? "Contrap." : "Contrapartida", "Histórico", "Débito", "Crédito", "Saldo"], secoes = [];
        const alvo = contasEscolhidas(o.plano, o.contas), mov = new Map(alvo.map((c) => [c, { ant: 0, itens: [] }]));
        for (const l of o.lancs) {
          if (l.dataRel > o.fim) continue;
          for (const p of l.partidas) {
            const m = mov.get(p.conta);
            if (!m) continue;
            if (l.dataRel < o.ini) m.ant += p.dc === "D" ? p.valor : -p.valor;
            else m.itens.push([l, p]);
          }
        }
        for (const c of alvo) {
          const m = mov.get(c);
          if (!m.itens.length && !m.ant && !(o.contas && o.contas.length && !o.ocultarZeradas)) continue;
          let s = m.ant, d = 0, cr = 0;
          const linhas = [{ sub: true, cel: ["", "", "", "Saldo anterior", num(""), num(""), num(fmtSaldo(s))] }];
          for (const [l, p] of m.itens) {
            if (p.dc === "D") {
              s += p.valor;
              d += p.valor;
            } else {
              s -= p.valor;
              cr += p.valor;
            }
            const cp = [...new Set(l.partidas.filter((x) => x.dc !== p.dc).map((x) => x.conta))];
            linhas.push({ cel: [cLanc(l, fmtData(l.dataRel)), { t: l.id, fixo: true }, cp.length === 1 ? red ? { t: cp[0].reduzido, link: cp[0].ref } : cConta(cp[0], o.plano.rotulo(cp[0])) : "Diversos", cHist(l), num(p.dc === "D" ? fmtValor(p.valor) : ""), num(p.dc === "C" ? fmtValor(p.valor) : ""), num(fmtSaldo(s))] });
          }
          linhas.push({ total: true, cel: ["Total", "", "", "", num(fmtValor(d)), num(fmtValor(cr)), num(fmtSaldo(s))] });
          const acima = [];
          for (let k = paiDe(c.codigo); k; k = paiDe(k)) {
            const t = o.plano.codigo.get(k);
            if (t) acima.unshift(tituloConta(t));
          }
          secoes.push({ acima, titulo: tituloConta(c), cols, linhas });
        }
        return igualarColunas({ titulo: "Livro razão", secoes, vazio: !secoes.length });
      }
      function periodoDaConta(o) {
        const alvo = new Set(contasEscolhidas(o.plano, [o.conta]));
        let ult = "";
        for (const l of o.lancs) if (l.dataRel > ult && l.partidas.some((p) => alvo.has(p.conta))) ult = l.dataRel;
        return { ini: (ult && ult < o.hoje ? ult : o.hoje).slice(0, 4) + "0101", fim: ult > o.hoje ? ult : o.hoje };
      }
      function relBalancete(o) {
        const cols = ["Reduzido", "Código", "Conta", "Saldo ant.", "Débito", "Crédito", "Saldo atual"];
        const s = new Map(o.plano.contas.map((c) => [c.codigo, { ant: 0, d: 0, c: 0, mov: false }])), t = { ant: 0, d: 0, c: 0 };
        for (const l of o.lancs) {
          if (l.dataRel > o.fim) continue;
          for (const p of l.partidas) {
            const lancar = (x) => {
              x.mov = true;
              if (l.dataRel < o.ini) x.ant += p.dc === "D" ? p.valor : -p.valor;
              else if (p.dc === "D") x.d += p.valor;
              else x.c += p.valor;
            };
            lancar(t);
            for (let k = p.conta.codigo; k; k = paiDe(k)) if (s.has(k)) lancar(s.get(k));
          }
        }
        const linhas = [];
        for (const c of o.plano.contas) {
          const x = s.get(c.codigo), nv = nivelDe(c.codigo);
          if (o.nivel && nv > o.nivel) continue;
          if (o.ocultarZeradas && !x.ant && !x.d && !x.c) continue;
          linhas.push({ grupo: c.tipo !== "Analítica", cel: [c.reduzido, c.codigo, cConta(c), num(fmtSaldo(x.ant)), num(fmtValor(x.d)), num(fmtValor(x.c)), num(fmtSaldo(x.ant + x.d - x.c))] });
        }
        const vazio = !linhas.length;
        if (!vazio) linhas.push({ total: true, cel: ["Total", "", "", num(fmtSaldo(t.ant)), num(fmtValor(t.d)), num(fmtValor(t.c)), num(fmtSaldo(t.ant + t.d - t.c))] });
        return igualarColunas({ titulo: "Balancete", secoes: [{ cols, linhas }], vazio });
      }
      function relatorioMarkdown(r) {
        const esc = (t) => String(t).replace(/\|/g, "\\|");
        const cel = (c, neg) => {
          if (typeof c === "string") c = { t: c };
          let x = c.link ? c.link === c.t ? `[[${c.t}]]` : `[[${c.link}\\|${esc(c.t)}]]` : esc(c.t);
          if (c.md) x = esc(c.md.replace(/!(?=\[)/g, ""));
          if (neg && x) x = `**${x}**`;
          return x;
        };
        const s = [], tabs = r.secoes.map((sec) => [sec.cols.slice(), ...sec.linhas.map((l) => l.cel.map((c) => cel(c, l.total || l.grupo || l.sub)))]);
        const maior = Math.max(0, ...r.secoes.flatMap((sec, k) => tabs[k].flatMap((l) => l.filter((_, i) => sec.num[i]).map((x) => x.length))));
        let larguraTab = 3;
        for (const [k, sec] of r.secoes.entries()) {
          if (k) s.push("-".repeat(larguraTab), "");
          if (sec.acima && sec.acima.length) s.push(sec.acima.map((c) => `**[[${c.link}|${c.t}]]**`).join("  \n"), "");
          if (sec.titulo) s.push(`## [[${sec.titulo.link}|${sec.titulo.t}]]`, "");
          const num2 = sec.num, tab = tabs[k];
          const iguais = tabs.filter((_, j) => cabecalho(r.secoes[j].cols) === cabecalho(sec.cols));
          const larg = sec.cols.map((_, i) => num2[i] ? maior : Math.max(4, ...iguais.flatMap((t) => t.map((l) => l[i].length))));
          const linha = (l) => "| " + l.map((x, i) => num2[i] ? x.padStart(larg[i]) : x.padEnd(larg[i])).join(" | ") + " |";
          larguraTab = linha(tab[0]).length;
          s.push(linha(tab[0]), "| " + larg.map((n, i) => num2[i] ? "-".repeat(n - 1) + ":" : "-".repeat(n)).join(" | ") + " |", ...tab.slice(1).map(linha));
          s.push("");
        }
        return s.join("\n");
      }
      module.exports = { periodoDaConta, largurasDoTexto, fixarColunas, SIMBOLO, semSimbolo, linkConta, partesHistorico, textoHistorico, semAcento, chave, lerValor, fmtValor, fmtSaldo, lerData, fmtData, isoData, paiDe, nivelDe, erroCodigo, erroNome, compararCodigos, Plano, lerDiario, idATrocar, idAntigo, numeroDe, fmtNumero, limpar, escreverLancamento, somar, analisar, inserirNaSecao, trocarLancamento, moverLancamento, comporHistorico, nomesContas, ordenar, relDiario, relRazao, relBalancete, relatorioMarkdown };
    }
  });
  return require_nucleo();
})();
