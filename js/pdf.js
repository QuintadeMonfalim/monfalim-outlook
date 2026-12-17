// Leitor de texto de PDF, sem bibliotecas externas — igual ao LeitorPdf.cs do programa clássico.
// Suporta o tipo de PDF usado nas ementas: PDF 1.x, objetos simples e comprimidos (/ObjStm),
// fluxos FlateDecode, fontes com WinAnsiEncoding. Devolve o texto por página,
// em linhas ordenadas de cima para baixo e da esquerda para a direita.
// Se encontrar algo que não sabe ler, regista o problema em vez de inventar.

const winAnsi = new TextDecoder("windows-1252");

/** Bytes -> texto, um carácter por byte (Latin-1 exato, para as posições baterem certo). */
function latin1(bytes, ini = 0, fim = bytes.length) {
  let s = "";
  for (let i = ini; i < fim; i += 8192) s += String.fromCharCode.apply(null, bytes.subarray(i, Math.min(fim, i + 8192)));
  return s;
}

/** Lê um PDF (ArrayBuffer). Devolve { paginas: [{ numero, linhas: [{ x, y, texto }], problemas }], problemas }. */
export async function lerPdf(buffer) {
  const bytes = new Uint8Array(buffer);
  const doc = { paginas: [], problemas: [] };
  const s = latin1(bytes);

  if (s.includes("/Encrypt")) doc.problemas.push("PDF protegido (cifrado).");
  const objs = lerObjetos(s, bytes);
  await lerObjetosComprimidos(objs, doc.problemas);

  const paginas = [];
  const raiz = /\/Root\s+(\d+)\s+\d+\s+R/.exec(s);
  if (raiz) {
    const cat = objs.get(+raiz[1]);
    if (cat) {
      const pg = /\/Pages\s+(\d+)\s+\d+\s+R/.exec(cat.dicionario);
      if (pg) recolherPaginas(objs, +pg[1], paginas, 0);
    }
  }
  if (paginas.length === 0) doc.problemas.push("Não encontrei a lista de páginas do PDF.");

  let n = 0;
  for (const idPagina of paginas) {
    const p = { numero: ++n, linhas: [], problemas: [] };
    const pedacos = [];
    const obj = objs.get(idPagina);
    const recursos = obterRecursos(objs, idPagina);
    for (const idConteudo of referencias(obj.dicionario, "Contents", objs)) {
      const c = objs.get(idConteudo);
      if (!c || !c.fluxo) continue;
      const dados = await descomprimir(c, p.problemas);
      if (!dados) continue;
      await interpretarConteudo(dados, IDENT, recursos, objs, pedacos, p.problemas, 0);
    }
    p.linhas = agruparLinhas(pedacos);
    doc.paginas.push(p);
  }
  return doc;
}

// ------------------------------------------------------------------ objetos

function lerObjetos(s, bytes) {
  const objs = new Map();
  for (const m of s.matchAll(/(?<![0-9])(\d+)\s+(\d+)\s+obj\b/g)) {
    const inicio = m.index + m[0].length;
    const fim = s.indexOf("endobj", inicio);
    if (fim < 0) continue;
    const corpo = s.slice(inicio, fim);
    const o = { dicionario: null, fluxo: null, posicao: m.index };
    const st = procurarPalavraStream(corpo);
    if (st >= 0) {
      o.dicionario = corpo.slice(0, st);
      let ini = st + 6;
      if (ini < corpo.length && corpo[ini] === "\r") ini++;
      if (ini < corpo.length && corpo[ini] === "\n") ini++;
      const fimStream = corpo.lastIndexOf("endstream");
      if (fimStream > ini) {
        let len = fimStream - ini;
        const lm = /\/Length\s+(\d+)(?!\s+\d+\s+R)/.exec(o.dicionario);
        if (lm) { const declarado = +lm[1]; if (declarado <= len) len = declarado; }
        o.fluxo = bytes.slice(inicio + ini, inicio + ini + len);
      }
    } else {
      o.dicionario = corpo;
    }
    objs.set(+m[1], o);   // a última definição prevalece (atualizações incrementais)
  }
  return objs;
}

/** PDF 1.5+: objetos guardados dentro de fluxos "/Type /ObjStm". */
async function lerObjetosComprimidos(objs, problemas) {
  const fluxos = [...objs.values()].filter((o) => o.fluxo && /\/Type\s*\/ObjStm\b/.test(o.dicionario)).sort((a, b) => a.posicao - b.posicao);
  for (const fs of fluxos) {
    const mn = /\/N\s+(\d+)/.exec(fs.dicionario), mf = /\/First\s+(\d+)/.exec(fs.dicionario);
    if (!mn || !mf) { problemas.push("Fluxo de objetos (/ObjStm) sem /N ou /First."); continue; }
    const dados = await descomprimir(fs, problemas);
    if (!dados) continue;
    const n = +mn[1], first = +mf[1];
    const txt = latin1(dados);
    if (first > txt.length) { problemas.push("Fluxo de objetos (/ObjStm) inválido."); continue; }
    const pares = [...txt.slice(0, first).matchAll(/(\d+)\s+(\d+)/g)];
    const total = Math.min(n, pares.length);
    for (let k = 0; k < total; k++) {
      const num = +pares[k][1];
      const ini = first + +pares[k][2];
      const fim = k + 1 < total ? first + +pares[k + 1][2] : txt.length;
      if (ini < 0 || ini > txt.length || fim < ini || fim > txt.length) continue;
      const existente = objs.get(num);
      // Um objeto definido diretamente mais à frente no ficheiro é uma atualização posterior.
      if (existente && existente.posicao > fs.posicao) continue;
      objs.set(num, { dicionario: txt.slice(ini, fim), fluxo: null, posicao: fs.posicao });
    }
  }
}

function procurarPalavraStream(corpo) {
  let i = 0;
  for (;;) {
    i = corpo.indexOf("stream", i);
    if (i < 0) return -1;
    if (i === 0 || !/\p{L}/u.test(corpo[i - 1])) return i;
    i += 6;
  }
}

function recolherPaginas(objs, id, saida, profundidade) {
  const o = objs.get(id);
  if (profundidade > 20 || !o) return;
  if (/\/Type\s*\/Pages\b/.test(o.dicionario)) {
    const k = /\/Kids\s*\[([^\]]*)\]/.exec(o.dicionario);
    if (!k) return;
    for (const r of k[1].matchAll(/(\d+)\s+\d+\s+R/g)) recolherPaginas(objs, +r[1], saida, profundidade + 1);
  } else if (/\/Type\s*\/Page\b/.test(o.dicionario)) {
    saida.push(id);
  }
}

function referencias(dic, chave, objs) {
  const ids = [];
  const m = new RegExp("/" + chave + "\\s*(\\[[^\\]]*\\]|\\d+\\s+\\d+\\s+R)").exec(dic);
  if (!m) return ids;
  const v = m[1];
  for (const r of v.matchAll(/(\d+)\s+\d+\s+R/g)) {
    const id = +r[1];
    const o = objs.get(id);
    // Uma referência pode apontar para um array de referências.
    if (!v.startsWith("[") && o && !o.fluxo && o.dicionario.trimStart().startsWith("[")) {
      for (const r2 of o.dicionario.matchAll(/(\d+)\s+\d+\s+R/g)) ids.push(+r2[1]);
    } else ids.push(id);
  }
  return ids;
}

/** Texto do dicionário de recursos da página (herdado da árvore se necessário). */
function obterRecursos(objs, idPagina) {
  let id = idPagina;
  for (let i = 0; i < 20; i++) {
    const o = objs.get(id);
    if (!o) break;
    const ind = /\/Resources\s+(\d+)\s+\d+\s+R/.exec(o.dicionario);
    if (ind) { const r = objs.get(+ind[1]); if (r) return r.dicionario; }
    const pos = o.dicionario.indexOf("/Resources");
    if (pos >= 0) return extrairDicionario(o.dicionario, pos + 10);
    const pai = /\/Parent\s+(\d+)\s+\d+\s+R/.exec(o.dicionario);
    if (!pai) break;
    id = +pai[1];
  }
  return "";
}

/** Extrai "<< ... >>" equilibrado a partir de uma posição. */
function extrairDicionario(s, desde) {
  const i = s.indexOf("<<", desde);
  if (i < 0) return "";
  let nivel = 0;
  for (let j = i; j < s.length - 1; j++) {
    if (s[j] === "<" && s[j + 1] === "<") { nivel++; j++; }
    else if (s[j] === ">" && s[j + 1] === ">") { nivel--; j++; if (nivel === 0) return s.slice(i, j + 1); }
  }
  return s.slice(i);
}

function escaparRegex(t) { return t.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"); }

function resolverSubDicionario(recursos, chave, objs) {
  const ind = new RegExp("/" + chave + "\\s+(\\d+)\\s+\\d+\\s+R").exec(recursos);
  if (ind) { const o = objs.get(+ind[1]); if (o) return o.dicionario; }
  const pos = recursos.indexOf("/" + chave);
  if (pos < 0) return "";
  return extrairDicionario(recursos, pos + chave.length + 1);
}

async function inflar(dados, formato) {
  const fluxo = new Blob([dados]).stream().pipeThrough(new DecompressionStream(formato));
  return new Uint8Array(await new Response(fluxo).arrayBuffer());
}

async function descomprimir(o, problemas) {
  const d = o.dicionario;
  if (!d.includes("/Filter")) return o.fluxo;
  if (!/\/Filter\s*(\[\s*)?\/FlateDecode\s*\]?/.test(d) || /\/Filter\s*\[[^\]]*\/\w+\s+\/\w+/.test(d)) {
    problemas.push("Fluxo com filtro não suportado.");
    return null;
  }
  try { return await inflar(o.fluxo, "deflate"); }
  catch {
    // Como o programa clássico: salta o cabeçalho zlib e lê só os dados (alguns PDF têm o fim do fluxo incompleto).
    try { return await inflarTolerante(o.fluxo.subarray(2)); }
    catch (e) { problemas.push("Falha a descomprimir um fluxo: " + e.message); return null; }
  }
}

/** Deflate "cru", aceitando lixo ou falta do fim (devolve o que conseguiu ler). */
async function inflarTolerante(dados) {
  const leitor = new Blob([dados]).stream().pipeThrough(new DecompressionStream("deflate-raw")).getReader();
  const partes = [];
  let total = 0;
  try {
    for (;;) {
      const { done, value } = await leitor.read();
      if (done) break;
      partes.push(value); total += value.length;
    }
  } catch (e) { if (total === 0) throw e; }
  const r = new Uint8Array(total);
  let p = 0;
  for (const x of partes) { r.set(x, p); p += x.length; }
  return r;
}

// ------------------------------------------------------------------ conteúdo

const IDENT = { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 };

function multiplicar(m, n) {   // m × n
  return {
    a: m.a * n.a + m.b * n.c, b: m.a * n.b + m.b * n.d,
    c: m.c * n.a + m.d * n.c, d: m.c * n.b + m.d * n.d,
    e: m.e * n.a + m.f * n.c + n.e, f: m.e * n.b + m.f * n.d + n.f,
  };
}
function translacao(x, y) { return { a: 1, b: 0, c: 0, d: 1, e: x, f: y }; }

class Operador { constructor(nome) { this.nome = nome; } }
class Nome { constructor(valor) { this.valor = valor; } }

async function interpretarConteudo(dados, ctmInicial, recursos, objs, pedacos, problemas, profundidade) {
  if (profundidade > 8) return;
  const pilha = [], graficos = [];
  let ctm = ctmInicial, tm = IDENT, tlm = IDENT, leading = 0;
  const estado = { novaPosicao: true };
  const pos = { i: 0 };
  const num = (deTras) => { const o = pilha[pilha.length - deTras]; return typeof o === "number" ? o : 0; };
  const matriz6 = () => ({ a: num(6), b: num(5), c: num(4), d: num(3), e: num(2), f: num(1) });

  for (;;) {
    const tok = lerToken(dados, pos);
    if (tok == null) break;
    if (!(tok instanceof Operador)) { pilha.push(tok); continue; }

    switch (tok.nome) {
      case "q": graficos.push(ctm); break;
      case "Q": if (graficos.length) ctm = graficos.pop(); break;
      case "cm": if (pilha.length >= 6) ctm = multiplicar(matriz6(), ctm); break;
      case "BT": tm = IDENT; tlm = IDENT; estado.novaPosicao = true; break;
      case "Tm": if (pilha.length >= 6) { tm = matriz6(); tlm = tm; estado.novaPosicao = true; } break;
      case "Td": case "TD":
        if (pilha.length >= 2) {
          const tx = num(2), ty = num(1);
          if (tok.nome === "TD") leading = -ty;
          tlm = multiplicar(translacao(tx, ty), tlm); tm = tlm; estado.novaPosicao = true;
        }
        break;
      case "TL": if (pilha.length >= 1) leading = num(1); break;
      case "T*": tlm = multiplicar(translacao(0, -leading), tlm); tm = tlm; estado.novaPosicao = true; break;
      case "'": case "\"":
        tlm = multiplicar(translacao(0, -leading), tlm); tm = tlm; estado.novaPosicao = true;
        mostrar(ultimaString(pilha), tm, ctm, pedacos, estado);
        break;
      case "Tj": mostrar(ultimaString(pilha), tm, ctm, pedacos, estado); break;
      case "TJ": {
        const arr = pilha.length ? pilha[pilha.length - 1] : null;
        if (Array.isArray(arr)) {
          let t = "";
          for (const el of arr) {
            if (el instanceof Uint8Array) t += winAnsi.decode(el);
            else if (typeof el === "number" && el < -180) t += " ";
          }
          mostrar(t, tm, ctm, pedacos, estado);
        }
        break;
      }
      case "Tf": if (pilha.length >= 2) verificarFonte(pilha[pilha.length - 2], recursos, objs, problemas); break;
      case "Do":
        if (pilha.length >= 1 && pilha[pilha.length - 1] instanceof Nome)
          await desenharFormulario(pilha[pilha.length - 1].valor, ctm, recursos, objs, pedacos, problemas, profundidade);
        break;
      case "BI": saltarImagemEmbutida(dados, pos); break;
    }
    pilha.length = 0;
  }
}

async function desenharFormulario(nome, ctm, recursos, objs, pedacos, problemas, profundidade) {
  const xobjs = resolverSubDicionario(recursos, "XObject", objs);
  const r = new RegExp("/" + escaparRegex(nome) + "\\s+(\\d+)\\s+\\d+\\s+R").exec(xobjs);
  if (!r) return;
  const o = objs.get(+r[1]);
  if (!o || !o.fluxo) return;
  if (!/\/Subtype\s*\/Form/.test(o.dicionario)) return;   // imagens não têm texto
  let m = IDENT;
  const mm = /\/Matrix\s*\[\s*([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)\s*\]/.exec(o.dicionario);
  if (mm) m = { a: +mm[1], b: +mm[2], c: +mm[3], d: +mm[4], e: +mm[5], f: +mm[6] };
  const rec = o.dicionario.includes("/Resources") ? resolverRecursosDe(o.dicionario, objs) : recursos;
  const dados = await descomprimir(o, problemas);
  if (dados) await interpretarConteudo(dados, multiplicar(m, ctm), rec, objs, pedacos, problemas, profundidade + 1);
}

function resolverRecursosDe(dic, objs) {
  const ind = /\/Resources\s+(\d+)\s+\d+\s+R/.exec(dic);
  if (ind) { const r = objs.get(+ind[1]); if (r) return r.dicionario; }
  return extrairDicionario(dic, dic.indexOf("/Resources") + 10);
}

/** Só sabemos descodificar fontes simples (WinAnsi/Standard). Outras ficam assinaladas. */
function verificarFonte(nome, recursos, objs, problemas) {
  if (!(nome instanceof Nome)) return;
  const fontes = resolverSubDicionario(recursos, "Font", objs);
  const r = new RegExp("/" + escaparRegex(nome.valor) + "\\s+(\\d+)\\s+\\d+\\s+R").exec(fontes);
  if (!r) return;
  const f = objs.get(+r[1]);
  if (!f) return;
  const d = f.dicionario;
  const composta = /\/Subtype\s*\/Type0/.test(d) || d.includes("Identity-H");
  const diferencas = d.includes("/Differences");
  if (composta || diferencas) {
    const msg = "Fonte " + nome.valor + (composta ? " composta (Type0)" : " com codificação própria (/Differences)") + ": o texto pode sair errado.";
    if (!problemas.includes(msg)) problemas.push(msg);
  }
}

function mostrar(texto, tm, ctm, pedacos, estado) {
  if (!texto) return;
  const t = multiplicar(tm, ctm);
  if (!estado.novaPosicao && pedacos.length > 0) {
    pedacos[pedacos.length - 1].texto += texto;   // continuação na mesma posição
    return;
  }
  pedacos.push({ x: t.e, y: t.f, texto, ordem: pedacos.length });
  estado.novaPosicao = false;
}

function agruparLinhas(pedacos) {
  pedacos.sort((a, b) => {
    if (Math.abs(a.y - b.y) > 2.0) return b.y - a.y;
    if (a.x !== b.x) return a.x - b.x;
    return a.ordem - b.ordem;
  });
  const linhas = [];
  let atual = null;
  for (const p of pedacos) {
    const t = p.texto.replace(/ /g, " ");
    if (t.trim().length === 0) continue;
    if (!atual || Math.abs(atual.y - p.y) > 2.0) {
      atual = { y: p.y, x: p.x, texto: t.trim() };
      linhas.push(atual);
    } else {
      atual.texto = (atual.texto + " " + t.trim()).trim();
    }
  }
  for (const l of linhas) l.texto = l.texto.replace(/\s+/g, " ");
  return linhas;
}

// ------------------------------------------------------------------ tokens

function ultimaString(pilha) {
  for (let k = pilha.length - 1; k >= 0; k--) if (pilha[k] instanceof Uint8Array) return winAnsi.decode(pilha[k]);
  return null;
}

const espacoBranco = (c) => c === 32 || c === 9 || c === 10 || c === 13 || c === 12 || c === 0;
const DELIM = new Set([40, 41, 60, 62, 91, 93, 123, 125, 47, 37]);   // ( ) < > [ ] { } / %

function lerToken(d, pos) {
  while (pos.i < d.length) {
    if (espacoBranco(d[pos.i])) { pos.i++; continue; }
    if (d[pos.i] === 37) { while (pos.i < d.length && d[pos.i] !== 10 && d[pos.i] !== 13) pos.i++; continue; }
    break;
  }
  if (pos.i >= d.length) return null;
  const c = d[pos.i];

  if (c === 40) return lerStringLiteral(d, pos);
  if (c === 60) {
    if (pos.i + 1 < d.length && d[pos.i + 1] === 60) { pos.i += 2; return new Operador("<<"); }
    return lerStringHex(d, pos);
  }
  if (c === 62 && pos.i + 1 < d.length && d[pos.i + 1] === 62) { pos.i += 2; return new Operador(">>"); }
  if (c === 91) {
    pos.i++;
    const arr = [];
    for (;;) {
      const antes = pos.i;
      const t = lerToken(d, pos);
      if (t == null) break;
      if (t instanceof Operador && t.nome === "]") break;
      arr.push(t);
      if (pos.i === antes) break;
    }
    return arr;
  }
  if (c === 93) { pos.i++; return new Operador("]"); }
  if (c === 47) {
    pos.i++;
    const ini = pos.i;
    while (pos.i < d.length && !espacoBranco(d[pos.i]) && !DELIM.has(d[pos.i])) pos.i++;
    return new Nome(latin1(d, ini, pos.i));
  }
  if (c === 123 || c === 125 || c === 41 || c === 62) { pos.i++; return new Operador(String.fromCharCode(c)); }

  const inicio = pos.i;
  while (pos.i < d.length && !espacoBranco(d[pos.i]) && !DELIM.has(d[pos.i])) pos.i++;
  const palavra = latin1(d, inicio, pos.i);
  if (/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(palavra)) return parseFloat(palavra);
  return new Operador(palavra);
}

function lerStringLiteral(d, pos) {
  pos.i++;   // (
  const r = [];
  let nivel = 1;
  while (pos.i < d.length) {
    const c = d[pos.i++];
    if (c === 92 && pos.i < d.length) {   // \
      const e = d[pos.i++];
      switch (e) {
        case 110: r.push(10); break;   // n
        case 114: r.push(13); break;   // r
        case 116: r.push(9); break;    // t
        case 98: r.push(8); break;     // b
        case 102: r.push(12); break;   // f
        case 13: if (pos.i < d.length && d[pos.i] === 10) pos.i++; break;
        case 10: break;
        default:
          if (e >= 48 && e <= 55) {
            let val = e - 48;
            for (let k = 0; k < 2 && pos.i < d.length && d[pos.i] >= 48 && d[pos.i] <= 55; k++) val = val * 8 + (d[pos.i++] - 48);
            r.push(val & 255);
          } else r.push(e);
      }
    } else if (c === 40) { nivel++; r.push(c); }
    else if (c === 41) { nivel--; if (nivel === 0) break; r.push(c); }
    else r.push(c);
  }
  return Uint8Array.from(r);
}

function lerStringHex(d, pos) {
  pos.i++;   // <
  let hex = "";
  while (pos.i < d.length && d[pos.i] !== 62) {
    const ch = String.fromCharCode(d[pos.i++]);
    if (/[0-9a-fA-F]/.test(ch)) hex += ch;
  }
  pos.i++;   // >
  if (hex.length % 2 === 1) hex += "0";
  const r = new Uint8Array(hex.length / 2);
  for (let k = 0; k < r.length; k++) r[k] = parseInt(hex.substr(k * 2, 2), 16);
  return r;
}

function saltarImagemEmbutida(d, pos) {
  // salta até "ID" e depois até "EI"
  while (pos.i + 1 < d.length && !(d[pos.i] === 73 && d[pos.i + 1] === 68)) pos.i++;
  pos.i += 2;
  while (pos.i + 2 < d.length && !(espacoBranco(d[pos.i]) && d[pos.i + 1] === 69 && d[pos.i + 2] === 73)) pos.i++;
  pos.i += 3;
}
