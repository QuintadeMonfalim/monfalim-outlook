// Lê a pasta de regras e preços (única fonte de verdade) — igual ao LeitorRegras.cs / CatalogoRegras.cs do programa clássico.
// - Ficheiros na pasta 01 e subpastas = documentos em vigor. Pastas com "antig" no nome = versões antigas (arquivo).
// - Word (.docx): linhas do tipo "Nome: 0,60€ + IVA", secções numeradas, mínimos, etc.
// - PDF das ementas: preços por ementa (verificados pela decomposição do IVA), extras e condições gerais.
// Nada é inventado: o que não for lido com segurança fica em "problemas".

import { Dec, lerDecimal } from "./decimal.js";
import { normalizar, capitalizar } from "./texto.js";
import { lerDocx } from "./docx.js";
import { lerPdf } from "./pdf.js";

export const Iva = { Desconhecido: "desconhecido", Incluido: "incluido", MaisIva: "mais" };

/** Uma regra lida, com a origem exata. */
export function novaRegra(campos) {
  return Object.assign({ chave: "", descricao: "", valor: null, texto: null, iva: Iva.Desconhecido, taxaIva: null,
    porPessoa: false, intervalo: false, ficheiro: "", local: "", textoOriginal: "", verificacao: null }, campos);
}

export function fonte(r) { return r.ficheiro + (r.local ? ", " + r.local : ""); }

export class Catalogo {
  constructor() {
    this.documentos = [];   // { nome, ficheiro (fonte), emArquivo, lido, problemas }
    this.regras = [];
    this.ementas = [];      // { nome, seccoes: [] }
    this.problemas = [];
  }

  todas(chave) { return this.regras.filter((x) => x.chave === chave); }

  /** A regra para o conceito, se todos os documentos concordarem. null se não existir. */
  obter(chave) {
    const l = this.todas(chave);
    if (l.length === 0 || this.emConflito(chave)) return null;
    return l[0];
  }

  emConflito(chave) {
    const l = this.todas(chave);
    for (let i = 1; i < l.length; i++) if (!iguais(l[0], l[i])) return true;
    return false;
  }

  conflitos() {
    const r = [], vistos = new Set();
    for (const x of this.regras) {
      if (!x.chave || vistos.has(x.chave)) continue;
      vistos.add(x.chave);
      if (this.emConflito(x.chave)) r.push({ chave: x.chave, versoes: this.todas(x.chave) });
    }
    return r;
  }

  obterEmenta(nome) {
    const n = normalizar(nome);
    return this.ementas.find((e) => normalizar(e.nome) === n) || null;
  }
}

function iguais(a, b) {
  const va = a.valor, vb = b.valor;
  if ((va == null) !== (vb == null) || (va != null && !va.igual(vb))) return false;
  if (a.intervalo !== b.intervalo) return false;
  if ((a.texto || "") !== (b.texto || "")) return false;
  // IVA: só conta como diferente se ambos o indicarem
  if (a.iva !== Iva.Desconhecido && b.iva !== Iva.Desconhecido && a.iva !== b.iva) return false;
  return true;
}

/** Tipo de documento: a primeira palavra do nome ("Ementas ...", "Regras ..."). */
export function tipoDocumento(nome) {
  const n = normalizar(nome.replace(/\.[^.]*$/, ""));
  const m = /^[a-z]+/.exec(n);
  return m ? m[0] : n;
}

/**
 * Recolhe os documentos de regras da pasta 01: [{ nome (caminho relativo), item, emArquivo }].
 * Não são regras: modelos de email ("Mail ...") e documentos de batizados (as contas são de casamentos).
 */
export async function recolherRegras(pasta01) {
  const saida = [];
  async function recolher(pasta, caminho, arquivo, nivel) {
    if (nivel > 6) return;
    const itens = await pasta.filhos();
    for (const x of itens) {
      if (x.pasta) continue;
      if (x.nome.startsWith("~$")) continue;
      if (!/\.(docx|pdf)$/i.test(x.nome)) continue;
      const n = normalizar(x.nome);
      if (n.startsWith("mail") || n.includes(" mail ") || n.includes("bapti") || n.includes("batiz")) continue;
      saida.push({ nome: caminho + x.nome, item: x, emArquivo: arquivo });
    }
    for (const x of itens) {
      if (!x.pasta) continue;
      await recolher(x, caminho + x.nome + "\\", arquivo || normalizar(x.nome).includes("antig"), nivel + 1);
    }
  }
  await recolher(pasta01, "", false, 0);
  return saida;
}

/**
 * Lê os documentos em vigor e, se indicadas, as versões antigas escolhidas (nomes de documentos do arquivo).
 * Cada versão antiga substitui o documento em vigor do mesmo tipo (mesma primeira palavra do nome).
 */
export async function lerCatalogo(documentos, versoesAntigas = []) {
  const tiposSubstituidos = new Set(versoesAntigas.map((a) => tipoDocumento(a.split("\\").pop())));
  const cat = new Catalogo();
  for (const doc of documentos) {
    const d = { nome: doc.nome, emArquivo: doc.emArquivo, lido: false, problemas: [] };
    cat.documentos.push(d);
    if (d.emArquivo) {
      if (versoesAntigas.includes(doc.nome)) await lerDocumento(cat, d, doc.item);
      continue;
    }
    if (tiposSubstituidos.has(tipoDocumento(doc.item.nome))) { d.problemas.push("Não usado: esta reserva usa uma versão antiga deste documento."); continue; }
    await lerDocumento(cat, d, doc.item);
  }
  if (!cat.documentos.some((d) => d.lido)) cat.problemas.push("Não consegui ler nenhum documento de regras na pasta 01.");
  return cat;
}

async function lerDocumento(cat, d, item) {
  try {
    if (/\.docx$/i.test(item.nome)) { lerWord(cat, d, await lerDocx(await item.ler())); d.lido = true; }
    else if (/\.pdf$/i.test(item.nome)) d.lido = lerPdfRegras(cat, d, await lerPdf(await item.ler()));
    else d.problemas.push("Formato não suportado (só .docx e .pdf). Ignorado.");
  } catch (e) {
    d.problemas.push("Erro a ler: " + e.message);
    d.lido = false;
  }
  for (const p of d.problemas) {
    if (!p.startsWith("Formato não suportado") && !p.startsWith("Não usado")) cat.problemas.push(d.nome + ": " + p);
  }
}

function adicionar(cat, d, chave, descricao, valor, texto, local, original, extra) {
  cat.regras.push(novaRegra(Object.assign({ chave, descricao, valor, texto, ficheiro: d.nome, local, textoOriginal: original }, extra || {})));
}

// =================================================================== WORD

function lerWord(cat, d, doc) {
  let seccao = "";
  for (const linhaBruta of doc.paragrafos) {
    const t = linhaBruta.trim();
    if (t.length === 0) continue;
    const n = normalizar(t);

    const h = /^(\d+(\.\d+)?)\.\s+(.+)$/.exec(t);
    if (h && !t.includes("€") && t.length < 90) { seccao = h[1] + ". " + h[3].trim(); continue; }
    const local = seccao.length > 0 ? "§" + seccao : "";
    const ns = normalizar(seccao);

    let m;
    if ((m = /^epoca (alta|baixa) e de (\w+) a (\w+)/.exec(n))) {
      adicionar(cat, d, "epoca_" + m[1], "Época " + m[1], null, m[2] + "-" + m[3], local, t);
      continue;
    }
    if ((m = /^epoca (alta|baixa): minimo (\d+) adultos ao sabado\s*\/\s*minimo (\d+) adultos ao domingo/.exec(n))) {
      adicionar(cat, d, "minimo:sabado_" + m[1], "Mínimo sábado época " + m[1], Dec.de(m[2]), null, local, t);
      adicionar(cat, d, "minimo:domingo_" + m[1], "Mínimo domingo época " + m[1], Dec.de(m[3]), null, local, t);
      continue;
    }
    if (n.includes("feriados a 6a feira") && n.includes("contam como sabado")) {
      adicionar(cat, d, "regra_feriados", "6.ª feira feriado / domingo antes de feriado = sábado", null,
        n.includes("em epoca alta") ? "so em epoca alta" : "sempre", local, t);
      continue;
    }
    if ((m = /^-?\s*(\d+) profissionais nos casamentos/.exec(n))) {
      adicionar(cat, d, "profissionais_incluidos", "Refeições de profissionais incluídas (casamentos)", Dec.de(m[1]), null, local, t);
      continue;
    }

    if (!t.includes("€")) continue;

    // Linha com preço: "Nome: valor" ou "Custo de ..." dentro de uma secção
    let nome, resto;
    const par = /^([^:€]{2,70}):\s*(.+)$/.exec(t);
    if (par) { nome = par[1].trim(); resto = par[2]; }
    else { nome = seccao.length > 0 ? seccao.replace(/^\d+(\.\d+)?\.\s*/, "") : t; resto = t; }

    const r = lerPreco(nome, resto);
    r.ficheiro = d.nome;
    r.local = local;
    r.textoOriginal = t;
    r.chave = chaveWord(normalizar(nome), ns, normalizar(resto));
    cat.regras.push(r);
  }
}

/** Que conceito é esta linha de preço? (vazio = lida, mas não usada nas contas) */
function chaveWord(nome, seccao, resto) {
  const tudo = nome + " " + resto;
  if (tudo.includes("pessoas em falta")) return "penalizacao_falta";
  if (tudo.includes("profissional extra")) return "profissional_extra";
  if (tudo.includes("hora extra")) return (seccao.includes("baptizado") || seccao.includes("batizado")) ? "hora_extra_outros" : "hora_extra";
  if (nome.startsWith("coxins") || nome.startsWith("almofada")) return "almofadas";
  if (nome.includes("pratos marcadores") || nome === "marcadores") return "pratos_marcadores";
  if (nome.startsWith("candy bar")) return "candy_bar";
  if (nome.startsWith("baloico")) return "baloico";
  if (nome.startsWith("fogo preso")) return "fogo_preso";
  if (nome.startsWith("sparkles")) return "sparkles";
  if (nome === "civil") return "civil";
  if (seccao.includes("quartos") && /^\s*\d/.test(resto)) {
    if (resto.includes("noite adicional")) return "quarto_noite_adicional";
    if (resto.includes("1a noite") || resto.includes("primeira noite")) return "quarto_noite";
    if (resto.includes("cama extra")) return "cama_extra";
  }
  if (nome.startsWith("presunto")) return "presunto";
  if (nome.includes("tractor") || nome.includes("trator")) return "trator";
  return "";
}

/** "0,60€ + IVA", "2,50€/pax (já com IVA)", "entre 280€ e 450€ + IVA", "250€ + 23% de IVA". */
function lerPreco(nome, resto) {
  const r = novaRegra({ descricao: nome });
  const n = normalizar(resto);
  const intervalo = /entre\s+([\d.,]+)\s*€\s*e\s+([\d.,]+)\s*€/.exec(n);
  if (intervalo) { r.intervalo = true; r.texto = intervalo[1] + "€ a " + intervalo[2] + "€"; }
  else {
    const val = /(\d[\d.,]*)\s*€/.exec(n);
    if (val) { const v = lerDecimal(val[1]); if (v) r.valor = v; }
  }
  const taxa = /\+\s*(\d+)\s*%\s*(de\s+)?iva/.exec(n);
  if (taxa) { r.iva = Iva.MaisIva; r.taxaIva = Dec.de(taxa[1]); }
  else if (/\+\s*iva/.test(n)) r.iva = Iva.MaisIva;
  else if (/(com iva|iva incluido)/.test(n)) r.iva = Iva.Incluido;
  r.porPessoa = /(\/\s*pax|por pessoa|p\/\s*pessoa)/.test(n);
  return r;
}

// =================================================================== PDF

function lerPdfRegras(cat, d, pdf) {
  for (const p of pdf.problemas) d.problemas.push(p);
  const linhas = pdf.paginas.reduce((s, p) => s + p.linhas.length, 0);
  if (linhas === 0) { d.problemas.push("O PDF não tem texto (é só imagem). Não consigo ler os preços."); return false; }

  let encontrouAlgo = false;
  for (const p of pdf.paginas) {
    for (const pr of p.problemas) d.problemas.push("Página " + p.numero + ": " + pr);
    if (p.linhas.length === 0) continue;
    const titulo = normalizar(p.linhas[0].texto);
    if (titulo.startsWith("ementa ")) { lerPaginaEmenta(cat, d, p, capitalizar(p.linhas[0].texto.slice(7).trim())); encontrouAlgo = true; }
    else if (titulo === "extras") { lerPaginaExtras(cat, d, p); encontrouAlgo = true; }
    else if (titulo.startsWith("condicoes gerais")) { lerPaginaCondicoes(cat, d, p); encontrouAlgo = true; }
  }
  if (!encontrouAlgo) d.problemas.push("Não reconheci nenhuma página de ementas, extras ou condições neste PDF.");
  return encontrouAlgo;
}

const DECOMPOSICAO = /\(\s*([\d.,]+)\s*€\s*\+\s*IVA\s*(\d+)\s*%\s*e\s*([\d.,]+)\s*€\s*\+\s*IVA\s*(\d+)\s*%\s*=\s*([\d.,]+)\s*€\s*IVA\s+inclu[ií]do\s*\)/i;

function lerPaginaEmenta(cat, d, p, ementa) {
  const local = "página " + p.numero + " (ementa " + ementa + ")";
  const e = { nome: ementa, seccoes: [] };
  for (const l of p.linhas) {
    // Secções do menu escritas em maiúsculas (ex.: "CEIA*", "TIRA-GOSTO*")
    for (const m of l.texto.matchAll(/\b(CEIA|TIRA[- ]GOSTO)\b/g)) {
      const s = m[0].replace(" ", "-");
      if (!e.seccoes.includes(s)) e.seccoes.push(s);
    }
  }
  cat.ementas.push(e);

  let iSab = -1, iDom = -1;
  for (let i = 0; i < p.linhas.length; i++) {
    const n = normalizar(p.linhas[i].texto);
    if (iSab < 0 && n.includes("sabados em epoca alta")) iSab = i;
    if (iDom < 0 && n.includes("domingos em epoca alta/sabados e domingos em epoca baixa")) iDom = i;
  }
  if (iSab < 0 || iDom < 0 || iDom < iSab) {
    d.problemas.push(local + ": não encontrei os rótulos de preço esperados (\"Sábados em época alta\" / \"Domingos em época alta/sábados e domingos em época baixa\").");
    return;
  }
  const chaveBase = "ementa:" + normalizar(ementa) + ":";
  lerPrecoEmenta(cat, d, p, iSab, iDom, chaveBase + "sabado_alta", ementa + " — sábado em época alta", local);
  lerPrecoEmenta(cat, d, p, iDom, p.linhas.length, chaveBase + "domingo_ou_baixa", ementa + " — domingo em época alta / época baixa", local);
}

function lerPrecoEmenta(cat, d, p, de, ate, chave, descricao, local) {
  let semIvaDeclarado = null;
  for (let i = de; i < ate; i++) {
    const t = p.linhas[i].texto;
    const s = /(^|\s)([\d.,]+)\s*€\s*\+\s*IVA\s*$/i.exec(t);
    if (s) { const v = lerDecimal(s[2]); if (v) semIvaDeclarado = v; }

    const m = DECOMPOSICAO.exec(t);
    if (!m) continue;
    const a = lerDecimal(m[1]), b = lerDecimal(m[3]), total = lerDecimal(m[5]), ta = lerDecimal(m[2]), tb = lerDecimal(m[4]);
    if (!a || !b || !total || !ta || !tb) { d.problemas.push(local + ": não consegui ler os números de \"" + t + "\"."); return; }
    const recalculado = a.vezes(Dec.de(1).mais(ta.divide(100))).mais(b.vezes(Dec.de(1).mais(tb.divide(100)))).aoCentimo();
    if (recalculado.menos(total).maior("0.01") || total.menos(recalculado).maior("0.01")) {
      d.problemas.push(local + ": a decomposição não bate certo (" + recalculado + " ≠ " + total + "). Leitura duvidosa.");
      return;
    }
    if (semIvaDeclarado && !semIvaDeclarado.igual(a.mais(b))) {
      d.problemas.push(local + ": o preço sem IVA (" + semIvaDeclarado + ") não é a soma das parcelas (" + a.mais(b) + "). Leitura duvidosa.");
      return;
    }
    cat.regras.push(novaRegra({ chave, descricao, valor: total, iva: Iva.Incluido, porPessoa: true, ficheiro: d.nome, local,
      textoOriginal: t.trim(), verificacao: a + " + IVA " + ta + "% e " + b + " + IVA " + tb + "% = " + recalculado + " ✔" }));
    return;
  }
  d.problemas.push(local + ": não encontrei o preço para \"" + descricao + "\".");
}

function lerPaginaExtras(cat, d, p) {
  let taxa = null, categoria = "", lidos = 0;
  for (const l of p.linhas) {
    const t = l.texto.trim();
    const h = /pre[cç]o\s+c\/\s*IVA\s*(\d+)\s*%/i.exec(t);
    if (h) { taxa = Dec.de(h[1]); continue; }
    if (/^[A-ZÇÃÕÁÉÍÓÚÂÊÔ \-]{3,}$/.test(t)) { categoria = t; continue; }

    const m = /^(.+?)\s+([\d.,]+)\s*€\s+([\d.,]+)\s*€$/.exec(t);
    if (!m) continue;
    const s = lerDecimal(m[2]), c = lerDecimal(m[3]);
    if (!s || !c) continue;
    const local = "página " + p.numero + " (extras" + (categoria.length > 0 ? ", " + categoria : "") + ")";
    if (taxa == null) { d.problemas.push(local + ": não encontrei a taxa de IVA do cabeçalho."); continue; }
    const recalculado = s.vezes(Dec.de(1).mais(taxa.divide(100))).aoCentimo();
    if (recalculado.menos(c).maior("0.01") || c.menos(recalculado).maior("0.01")) {
      d.problemas.push(local + ": \"" + m[1] + "\" — " + s + " + " + taxa + "% = " + recalculado + ", mas o documento diz " + c + ". Leitura duvidosa.");
      continue;
    }
    cat.regras.push(novaRegra({ chave: "extra_pp:" + normalizar(m[1]), descricao: m[1].trim(), valor: c, iva: Iva.Incluido, porPessoa: true,
      texto: categoria, ficheiro: d.nome, local, textoOriginal: t, verificacao: s + " + IVA " + taxa + "% = " + recalculado + " ✔" }));
    lidos++;
  }
  if (lidos === 0) d.problemas.push("Página " + p.numero + " (extras): não li nenhum preço.");
}

function lerPaginaCondicoes(cat, d, p) {
  const local = "página " + p.numero + " (condições gerais)";
  const t = p.linhas.map((l) => l.texto + " ").join("").replace(/\s+/g, " ");
  const n = normalizar(t);
  let m, v;

  if ((m = /custo de cada hora extra:\s*([\d.,]+)\s*€\s*\(iva incluido\)/.exec(n)) && (v = lerDecimal(m[1])))
    adicionar(cat, d, "hora_extra", "Hora extra", v, null, local, trecho(t, "hora extra"), { iva: Iva.Incluido });

  if ((m = /refeicoes de profissionais \(ate um maximo de (\d+)\)/.exec(n)))
    adicionar(cat, d, "profissionais_incluidos", "Refeições de profissionais incluídas", Dec.de(m[1]), null, local, trecho(t, "profissionais"));

  if ((m = /criancas ate aos (\d+) anos sao sempre nossas convidadas e dos (\d+) aos (\d+) anos pagam apenas (\d+)%/.exec(n))) {
    adicionar(cat, d, "criancas_pct", "Crianças dos " + m[2] + " aos " + m[3] + " anos pagam (%)", Dec.de(m[4]), null, local, trecho(t, "crianças até aos"));
    adicionar(cat, d, "criancas_gratis_ate", "Crianças gratuitas até (anos)", Dec.de(m[1]), null, local, trecho(t, "crianças até aos"));
  }
  if (n.includes("todos os precos (ementa base e extras) sao por pessoa, aplicando-se a alinea anterior"))
    adicionar(cat, d, "criancas_aplica_extras", "Desconto de crianças aplica-se também aos extras", null, "sim", local, trecho(t, "Todos os preços"));

  if ((m = /([\d.,]+)\s*€ de sinal/.exec(n)) && (v = lerDecimal(m[1])))
    adicionar(cat, d, "sinal", "Sinal com a reserva", v, null, local, trecho(t, "de sinal"), { iva: Iva.Desconhecido });

  if ((m = /(\d+)% de reforco de sinal (\d+) dias antes do evento/.exec(n)))
    adicionar(cat, d, "reforco_pct", "Reforço de sinal (" + m[2] + " dias antes)", Dec.de(m[1]), null, local, trecho(t, "reforço"));

  const rest = /remanescente \(restantes (\d+)% menos o sinal\)\s*([^.]+)\./i.exec(t);
  if (rest) adicionar(cat, d, "momento_restante", "Quando se paga o restante", null, rest[2].trim(), local, rest[0]);

  if ((m = /pagamento de ([\d.,]+)\s*€\s*\(com iva incluido\)\s*por cada adulto a menos/.exec(n)) && (v = lerDecimal(m[1])))
    adicionar(cat, d, "penalizacao_falta", "Por cada adulto em falta", v, null, local, trecho(t, "adulto a menos"), { iva: Iva.Incluido });

  if (n.includes("em epoca alta, os feriados a 6a feira e domingos se 2a feira for feriado contam como sabado"))
    adicionar(cat, d, "regra_feriados", "6.ª feira feriado / domingo antes de feriado = sábado", null, "so em epoca alta", local, trecho(t, "feriados"));

  lerTabelaMinimos(cat, d, p, local);
}

function lerTabelaMinimos(cat, d, p, local) {
  let iCab = -1;
  for (let i = 0; i < p.linhas.length; i++) {
    const n = normalizar(p.linhas[i].texto);
    if (n.includes("sabado") && n.includes("domingo") && n.length < 30) { iCab = i; break; }
  }
  if (iCab < 0) return;   // esta página não tem a tabela
  const cab = normalizar(p.linhas[iCab].texto);
  const sabadoPrimeiro = cab.indexOf("sabado") < cab.indexOf("domingo");

  for (const ep of ["alta", "baixa"]) {
    let iEp = -1;
    for (let i = iCab; i < p.linhas.length; i++) if (normalizar(p.linhas[i].texto).startsWith("epoca " + ep)) { iEp = i; break; }
    if (iEp < 0) { d.problemas.push(local + ": tabela de mínimos sem a linha \"Época " + ep + "\"."); continue; }

    let m = null, meses = null;
    for (let i = Math.max(iCab + 1, iEp - 2); i <= Math.min(p.linhas.length - 1, iEp + 3); i++) {
      const n = normalizar(p.linhas[i].texto);
      const perto = Math.abs(p.linhas[i].y - p.linhas[iEp].y) < 15;
      const mm = /(\d+) adultos (\d+) adultos/.exec(n);
      if (mm && !m && perto) m = mm;
      const me = /^(\w+) a (\w+)$/.exec(n);
      if (me && meses == null && perto) meses = me[1] + "-" + me[2];
    }
    if (!m) { d.problemas.push(local + ": não li os mínimos da época " + ep + "."); continue; }
    const sab = sabadoPrimeiro ? m[1] : m[2], dom = sabadoPrimeiro ? m[2] : m[1];
    const orig = p.linhas[iEp].texto + " — " + m[0];
    adicionar(cat, d, "minimo:sabado_" + ep, "Mínimo sábado época " + ep, Dec.de(sab), null, local, orig);
    adicionar(cat, d, "minimo:domingo_" + ep, "Mínimo domingo época " + ep, Dec.de(dom), null, local, orig);
    if (meses != null) adicionar(cat, d, "epoca_" + ep, "Época " + ep, null, meses, local, orig);
  }
}

/** Um pedaço do texto à volta de uma palavra, para mostrar a origem. */
function trecho(texto, palavra) {
  const i = normalizar(texto).indexOf(normalizar(palavra));
  if (i < 0) return "";
  const ini = Math.max(0, i - 60), fim = Math.min(texto.length, i + 90);
  return (ini > 0 ? "…" : "") + texto.slice(ini, fim).trim() + (fim < texto.length ? "…" : "");
}
