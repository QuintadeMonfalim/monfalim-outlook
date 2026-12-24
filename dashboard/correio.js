// O que o dashboard sabe do correio. Este ficheiro só lê (Microsoft Graph, "Mail.Read"); os rascunhos criam-se em rascunho.js.
// A primeira parte lê a caixa; a segunda decide, por regras fixas e sem IA, o que está pendente com cada cliente.

import { normalizar, chave, data, diasNoMes, MESES } from "../js/texto.js";
import { interpretar } from "../js/pedido.js";

const GRAPH = "https://graph.microsoft.com/v1.0";
const DOMINIO = "@quintademonfalim.com";
const DIA = 864e5;
export const PRAZO = 7;             // dias: follow-up e validade da pré-reserva
const DIAS_FOLLOW = 60;             // depois disto deixa de se insistir
const DIAS_PORTAL = 30;             // pedidos do Casamentos.pt mais antigos não se mostram
const meiaNoite = (d) => new Date(d.getFullYear(), d.getMonth(), d.getDate());
/** Dias de calendário entre duas datas (certo mesmo quando muda a hora). */
export const entre = (a, b) => Math.round((meiaNoite(b) - meiaNoite(a)) / DIA);

// ------------------------------------------------------------------ ler a caixa

/** Devolve as mensagens dos últimos 12 meses, já simplificadas. "Arquivo…" conta como tratado; Eliminados e Rascunhos não se leem. */
export async function lerCorreio(obterToken, hoje) {
  async function pedir(url) {
    for (let vez = 0; ; vez++) {
      const r = await fetch(url.startsWith("http") ? url : GRAPH + url, { headers: { Authorization: "Bearer " + await obterToken(), Prefer: 'outlook.body-content-type="text"' } });
      if (r.ok) return r.json();
      if (vez < 3 && (r.status === 429 || r.status >= 500)) { await new Promise((f) => setTimeout(f, 1000 * Math.min(20, +r.headers.get("Retry-After") || 2 ** vez))); continue; }
      const e = new Error("O correio respondeu " + r.status + (r.status === 403 ? " (sem autorização para ler o correio)" : "")); e.estado = r.status; throw e;
    }
  }
  async function todas(url) { const l = []; while (url) { const j = await pedir(url); l.push(...j.value); url = j["@odata.nextLink"]; } return l; }

  const ids = {};
  await Promise.all(["inbox", "sentitems", "deleteditems", "junkemail", "drafts", "archive", "outbox"].map(async (n) => {
    try { ids[n] = (await pedir(`/me/mailFolders/${n}?$select=id`)).id; } catch (e) { if (e.estado !== 404) throw e; }
  }));
  const pastas = [];
  async function descer(url, arquivo) {
    for (const p of await todas(url)) {
      if ([ids.deleteditems, ids.drafts, ids.outbox].includes(p.id)) continue;
      const a = arquivo || p.id === ids.archive || /^arquivo\b/.test(normalizar(p.displayName));
      pastas.push({ id: p.id, arquivo: a, lixo: p.id === ids.junkemail, evento: (/^20\d\d[.\-]\d\d[.\-]\d\d/.exec(p.displayName) || [""])[0].replace(/\./g, "-"), total: p.totalItemCount });
      if (p.childFolderCount) await descer(`/me/mailFolders/${p.id}/childFolders?$top=100&$select=id,displayName,childFolderCount,totalItemCount`, a);
    }
  }
  await descer("/me/mailFolders?$top=100&$select=id,displayName,childFolderCount,totalItemCount", false);

  const campos = "id,conversationId,subject,from,toRecipients,ccRecipients,receivedDateTime,hasAttachments,flag,webLink";
  const fila = pastas.filter((p) => p.total), mensagens = [];
  async function trabalhador() {
    for (let p; (p = fila.shift());) {
      const desde = new Date(hoje.getTime() - (p.arquivo ? DIAS_FOLLOW : 365) * DIA).toISOString();
      const l = await todas(`/me/mailFolders/${p.id}/messages?$filter=receivedDateTime ge ${desde}&$orderby=receivedDateTime desc&$top=50&$select=${campos}${p.arquivo ? "" : ",body"}`);
      for (const m of l) mensagens.push(simplificar(m, p));
    }
  }
  await Promise.all(Array.from({ length: 4 }, trabalhador));
  return mensagens;
}

export function simplificar(m, pasta) {
  const p = (x) => ({ nome: (x && x.emailAddress && x.emailAddress.name) || "", email: ((x && x.emailAddress && x.emailAddress.address) || "").toLowerCase() });
  return {
    id: m.id, conversa: m.conversationId, assunto: m.subject || "", de: p(m.from), para: [...(m.toRecipients || []), ...(m.ccRecipients || [])].map(p),
    quando: new Date(m.receivedDateTime), anexos: !!m.hasAttachments, concluida: !!m.flag && m.flag.flagStatus === "complete", link: m.webLink || "",
    texto: semCitacao((m.body && m.body.content) || ""), arquivo: pasta.arquivo, lixo: pasta.lixo, evento: pasta.evento,
  };
}

/** Só o que a pessoa escreveu: corta o email anterior que vem citado por baixo. */
export function semCitacao(t) {
  const l = t.replace(/\r/g, "").replace(/[\u200b-\u200f\u034f\u00ad\ufeff]/g, "").replace(/\u00a0/g, " ").split("\n");
  const i = l.findIndex((x, n) => /^\s*(>|_{8,}|-{4,}\s*(mensagem|original|forwarded))/i.test(x) || /^\s*\*?(de|from)\s*:\*?\s*\S/i.test(x) && /^\s*\*?(enviad|sent|data|date|para|to)\b/im.test(l.slice(n + 1, n + 5).join("\n"))
    || /(escreveu|wrote)\s*(\(.*\))?\s*:?\s*$/i.test(x) && /\d/.test(l.slice(Math.max(0, n - 2), n + 1).join(" ")));
  if (i < 0) return t.trim();
  // "No dia…, Fulano <x@y>" pode ocupar duas ou três linhas antes de "escreveu:"
  const inicio = [i, i - 1, i - 2].find((c) => c >= 0 && /^\s*(no dia|em |on |a \w+,)/i.test(l[c]));
  const c = /(escreveu|wrote)/i.test(l[i]) && inicio !== undefined ? inicio : i;
  return l.slice(0, c).join("\n").trim();
}

// ------------------------------------------------------------------ Casamentos.pt

export const ePortal = (e) => /@([\w-]+\.)*casamentos\.pt$/.test(e);
/** Lê um aviso do Casamentos.pt. null se não for de um casal (publicidade, opiniões…). */
export function lerPortal(m) {
  const linha = (r) => (r.exec(m.texto) || [])[1]?.trim() || "";
  let nome = (/^(.{2,60}?) enviou-lhe uma mensagem/i.exec(m.assunto) || [])[1];
  if (nome) {
    const t = m.texto.split(/recebeu uma mensagem de [^\n]*\n/i)[1] || m.texto;
    return { nome, texto: t.split(/\n\s*(Responder a |Ou responda)/)[0].trim(), email: "", novo: false };
  }
  if (!/pedido de informa/i.test(m.assunto)) return null;
  nome = linha(/O utilizador\s+(.{2,60}?)\s+colocou-se/i);
  if (!nome) return null;
  const pedido = (/\d\d?:\d\d\s*\n+([\s\S]*?)\n\s*(Setor|Convidados|Data Evento|Email)\s*:/i.exec(m.texto) || [])[1] || "";
  return { nome, texto: pedido.trim(), email: linha(/Email:\s*([^\s<>]+@[^\s<>]+)/i).toLowerCase(), telefone: linha(/Telefone:\s*([+\d ]{6,})/i),
    convidados: linha(/Convidados:\s*(.+)/i), data: linha(/Data Evento:\s*(.+)/i), lembrete: /^lembre-se/i.test(m.assunto), novo: true };
}

// ------------------------------------------------------------------ perceber o texto

const EVENTO = /casament|casar\b|batizad|baptizad|matrimoni|noiv[oa]s?\b|wedding|baptism|christening|getting married|copo.d.agua|\bevento|aniversari|almoco|jantar|team ?building|\bgala\b|comunhao|bodas/;
const PEDIDO = /disponib|orcament|cotac|informac|condicoes|precos?\b|valores|ementas?|visita|gostari?a|gostava|procura|interessad|realizam|enquiry|inquiry|quote|availab|looking for|reserva/;
// No Lixo é mais provável ser publicidade: aí basta parecer um fornecedor.
const FORNECEDOR = /\b(carros? (classicos?|antigos?|d[ae] noiva)|(os|as|aos|dos) (vossos|seus|vossas|suas) (clientes|noivos|noivas)|saiba mais|orcamento gratuito|a nossa frota|os nossos (autocarros|transfers|veiculos))\b/;
const COMPRAS = /\b(encomendas?|faturas?|facturas?)\b/;
const NAO_CLIENTE = /candidatura|curriculo|fatura|factura|extrato|encomenda|parceria|parceiro|newsletter|webinar|desconto|promoc|os meus servicos|nossos servicos|nossos produtos|apresentar(-vos|-lhe)?\b.{0,40}(empresa|projeto|servic|produt)|venho .{0,20}propor|proposta de (parceria|animac)|cancelar (a )?subscri|unsubscribe|ver online|no navegador|no browser|view (it )?online|premium|fotografo|videograf|dj\b/;
const SEM_RESPOSTA = /no.?reply|nao.?responda|newsletter|mailer|notifica|marketing@/;

/** O cliente ficou à espera de alguma coisa nossa? Na dúvida, sim. */
export function precisaResposta(texto) {
  const n = normalizar(texto);
  if (n.includes("?")) return true;
  if (/\b(qual|quais|quantos?|quando|(e|seria|sera|for) possivel|possibilidade|precos?|valor(es)?)\b|gostari?a|gostava|podem\b|pode(ria)?m?\b.{0,20}(enviar|indicar|dizer|confirmar)|precis|agradec\w+ (que|o envio|a vossa resposta|resposta|uma resposta|desde ja)|aguard|pedimos|solicit|em anexo|duvida|pre-?reserva|please|could you|would (like|love)|let (me|us) know/.test(n)) return true;
  return !(n.length < 400 && /obrigad|combinado|perfeito|fica (assim )?(marcad|combinad)|vamos (ler|analisar|ver|falar)|iremos (ler|analisar|ver|falar)|o meu (numero|contacto|telemovel)|boas festas|ate (la|breve|ja|amanha)|thank/.test(n));
}
const DESISTE = /(escolhemos|escolher|optamos|optar|decidimos|decidir|reservamos|fechamos)\b.{0,30}\boutr[oa]|(adiar|cancelar) (a festa|o casamento|o evento|o batizado)|ja nao (vamos|pretendemos|precisamos)|desistimos|deixou de ter interesse|(went|decided|going) with another/;
const QUER = /((gostari?amos|gostavamos|gostaria|gostava|queremos|queriamos|quero|pretendemos|decidimos|vamos)\b.{0,30}\b(reservar|(fazer|avancar com|confirmar|formalizar) (a |uma |com a )?(pre-?)?reserva|ficar com (a data|o dia|o sabado|o domingo)))|como (se faz|fazemos|podemos fazer|procedemos).{0,20}\breserva/;
const RESERVA = /avancar com a reserva|para finalizar o vosso processo de reserva/;
const COMPROVATIVO = /comprovativ|transferenci|pagamento do sinal|sinal pago/;
const JA_RESPONDIDO = /\b(respondi|respondido|respondemos|ja enviei|enviei as)\b/;

/** O email das contas que o botão prepara: "Quinta de Monfalim | Contas casamento 28/11/2026". */
export const eContas = (m) => /\bcontas\b.{0,12}\b(casamento|evento|batizado)/.test(normalizar(m.assunto)) || TEXTO_CONTAS.test(normalizar(m.texto));
const TEXTO_CONTAS = /vamos entao as contas do vosso casamento/;   // o botão, ao responder, mantém o assunto do cliente

/** Dia da visita combinada, a partir das últimas mensagens; null se não houver. */
export function visita(msgs) {
  if (!msgs.some((m) => /visit|conhecer (o espaco|a quinta)/.test(normalizar(m.texto)))) return null;
  for (const m of [...msgs].reverse().slice(0, 6)) {
    const n = normalizar(m.texto);
    const r = /\bdia (\d{1,2})(?: de ([a-z]+)|\/(\d{1,2}))?[^.?!]{0,25}?(?:as|pelas) \d{1,2}(?:[:h]|\b)/.exec(n);
    if (!r) continue;
    const dia = +r[1], q = m.quando;
    let mes = r[2] ? MESES.map(normalizar).indexOf(r[2]) : r[3] ? r[3] - 1 : q.getMonth() + (dia < q.getDate() ? 1 : 0);
    if (mes < 0 || !dia || dia > 31) continue;
    let d = new Date(q.getFullYear(), mes, dia);
    if (d < meiaNoite(q)) d = new Date(q.getFullYear() + 1, mes, dia);
    if (entre(q, d) <= 90) return d;
  }
  return null;
}

/** Datas do evento de que o texto fala: { dias: [Date], meses: [{ ano, mes }] }. Só datas futuras. */
export function datasDoTexto(texto, quando) {
  const n = normalizar(texto), nomes = MESES.map(normalizar), dias = new Map(), meses = new Map();
  const soAno = [...new Set((n.match(/\b20[2-4]\d\b/g) || []).map(Number))].filter((a) => a >= quando.getFullYear());
  const junta = (a, m, d) => {
    if (a == null) { a = soAno.length ? soAno[0] : quando.getFullYear(); if (!soAno.length && new Date(a, m, d || 28) <= quando) a++; }
    if (d) { if (d <= diasNoMes(a, m + 1) && new Date(a, m, d) > quando) dias.set(a + "-" + m + "-" + d, data(a, m + 1, d)); }
    else if (new Date(a, m + 1, 0) > quando) meses.set(a + "-" + m, { ano: a, mes: m + 1 });
  };
  let resto = n.replace(/\b(\d{1,2})[\/.\-](\d{1,2})[\/.\-](20\d\d)\b/g, (x, d, m, a) => { if (m >= 1 && m <= 12) junta(+a, m - 1, +d); return " "; });
  const M = nomes.join("|");
  // Assuntos da Quinta: "27maio27_Ester e Eduardo - Reserva"
  resto = resto.replace(new RegExp(`\\b(\\d{1,2})_?(${M})_?(?:20)?(\\d\\d)(?!\\d)`, "g"), (x, d, m, a) => { junta(2000 + +a, nomes.indexOf(m), +d); return " "; });
  resto = resto.replace(new RegExp(`((?:\\b\\d{1,2}\\s*(?:,|e|ou|\\/)\\s*(?:dia )?)*\\b\\d{1,2}) (?:de )?(${M})\\b(?:\\s*(?:de |\\/|,)?\\s*(20\\d\\d))?`, "g"), (x, l, m, a) => {
    for (const d of l.match(/\d{1,2}/g)) junta(a ? +a : null, nomes.indexOf(m), +d); return " "; });
  resto.replace(new RegExp(`\\b(${M})\\b(?:\\s*(?:de |do ano de |\\/|,)?\\s*(20\\d\\d))?`, "g"), (x, m, a) => { junta(a ? +a : null, nomes.indexOf(m), 0); return x; });
  return { dias: [...dias.values()].sort((a, b) => a - b).slice(0, 6), meses: [...meses.values()].sort((a, b) => a.ano - b.ano || a.mes - b.mes).slice(0, 4) };
}

// ------------------------------------------------------------------ juntar por cliente e decidir

/** Endereços da equipa fora do domínio da Quinta (pessoais ou de outras empresas). */
let equipa = new Set();
/** Fornecedores e outros que não são clientes (NaoClientes no monfalim.ini). */
let naoClientes = new Set();
// "/o=…" é como o Exchange escreve por vezes os endereços de dentro da organização.
const daQuinta = (e) => e.endsWith(DOMINIO) || e.startsWith("/o=") || equipa.has(e);

/**
 * Descobre a equipa: os endereços da configuração (Equipa e EquipaCC no monfalim.ini) e quem tem o mesmo nome de uma conta da Quinta, mesmo escrevendo de outro endereço.
 * Os nomes vêm dos próprios emails da Quinta, por isso não há aqui nomes de ninguém.
 */
export function reconhecerEquipa(mensagens, cfg = {}) {
  naoClientes = new Set(cfg.naoClientes || []);
  const nomes = new Set(), partes = (s) => normalizar(s).split(/[^a-z]+/).filter((x) => x.length > 2);
  for (const m of mensagens) if (m.de.email.endsWith(DOMINIO))
    for (const p of [m.de, ...m.para]) if (p.email.endsWith(DOMINIO)) { const n = partes(p.nome); if (n.length > 1 && !n.includes("quinta")) nomes.add(n.join(" ")); }
  const lista = [...nomes].map((n) => n.split(" "));
  // "Ana Costa" e "Ana Maria Costa" são a mesma pessoa: o primeiro nome igual e os do nome mais curto todos no outro.
  const igual = (a, b) => { const [c, l] = a.length < b.length ? [a, b] : [b, a]; return c.length > 1 && c[0] === l[0] && c.every((x) => l.includes(x)); };
  equipa = new Set([...(cfg.equipa || []), ...(cfg.equipaCC || [])].map((e) => e.toLowerCase()));
  for (const m of mensagens) for (const p of [m.de, ...m.para])
    if (p.email && !daQuinta(p.email) && !ePortal(p.email)) { const n = partes(p.nome); if (n.length > 1 && lista.some((x) => igual(x, n))) equipa.add(p.email); }
}
const chaveNome = (s) => "nome:" + normalizar(s);

/** Junta as mensagens da mesma conversa, do mesmo endereço ou do mesmo casal do Casamentos.pt. */
export function agrupar(mensagens) {
  const pai = new Map();
  const raiz = (x) => { if (!pai.has(x)) pai.set(x, x); while (pai.get(x) !== x) { pai.set(x, pai.get(pai.get(x))); x = pai.get(x); } return x; };
  const unir = (a, b) => pai.set(raiz(a), raiz(b));
  // Quem vai em cópia em conversas de vários clientes (um parceiro, alguém da equipa) não junta esses clientes num só.
  const escreveu = new Map(), comQuem = new Map(), junta = (mapa, k, v) => (mapa.get(k) || mapa.set(k, new Set()).get(k)).add(v);
  const deFora = (e) => e && !daQuinta(e) && !ePortal(e);
  for (const m of mensagens) if (deFora(m.de.email)) junta(escreveu, m.conversa, m.de.email);
  for (const m of mensagens) if (daQuinta(m.de.email)) for (const p of m.para) if (deFora(p.email))
    for (const e of escreveu.get(m.conversa) || []) if (e !== p.email) junta(comQuem, p.email, e);
  // Encomendas e faturas tratam-se com fornecedores, muitas vezes vários no mesmo email: também não juntam conversas.
  const deCompras = new Set();
  for (const m of mensagens) if (COMPRAS.test(normalizar(m.assunto))) for (const p of [m.de, ...m.para]) if (deFora(p.email)) deCompras.add(p.email);
  const deVarios = (e) => (comQuem.get(e)?.size || 0) >= 3 || deCompras.has(e) || naoClientes.has(e);
  for (const m of mensagens) {
    const c = "conversa:" + m.conversa;
    m.portal = ePortal(m.de.email) ? lerPortal(m) : null;
    raiz(c);
    // Os avisos automáticos partilham o assunto e o Outlook junta-os: aqui cada casal conta por si.
    if (m.portal) { m.chave = chaveNome(m.portal.nome); raiz(m.chave); if (m.portal.email) unir(m.chave, "email:" + m.portal.email); continue; }
    m.chave = c;
    for (const p of [m.de, ...(daQuinta(m.de.email) ? m.para : [])])
      if (p.email && !daQuinta(p.email) && !ePortal(p.email) && !SEM_RESPOSTA.test(p.email) && !(p === m.de ? naoClientes.has(p.email) : deVarios(p.email))) unir(c, "email:" + p.email);
  }
  // Resposta nossa a um aviso do Casamentos.pt, por email: junta ao casal que está nessa conversa, se for só um.
  const casais = new Map();
  for (const m of mensagens) if (m.portal) (casais.get(m.conversa) || casais.set(m.conversa, new Set()).get(m.conversa)).add(m.chave);
  for (const m of mensagens) if (!m.portal && daQuinta(m.de.email) && casais.get(m.conversa)?.size === 1) unir(m.chave, [...casais.get(m.conversa)][0]);
  const g = new Map();
  for (const m of mensagens) { const r = raiz(m.chave); (g.get(r) || g.set(r, []).get(r)).push(m); }
  return [...g.values()].map((l) => l.sort((a, b) => a.quando - b.quando));
}

/** Parece um pedido de cliente? (e não um fornecedor, uma fatura ou publicidade) */
export function eCliente(msgs) {
  const deles = msgs.filter((m) => !daQuinta(m.de.email));
  if (deles.length && deles.every((m) => naoClientes.has(m.de.email))) return false;
  if (msgs.some((m) => m.portal || m.evento)) return true;
  if (msgs.some((m) => daQuinta(m.de.email) && !m.arquivo && (RESERVA.test(normalizar(m.texto)) || eContas(m) || /\brecibo\b.*\bsinal\b/.test(normalizar(m.assunto))))) return true;
  const p = msgs.find((m) => !daQuinta(m.de.email));
  if (!p || SEM_RESPOSTA.test(p.de.email)) return false;
  const n = normalizar(p.assunto + " \n " + p.texto);
  return EVENTO.test(n) && PEDIDO.test(n) && !NAO_CLIENTE.test(n) && !(p.lixo && FORNECEDOR.test(n));
}

/**
 * O que está pendente com um cliente. etapa: "responder" | "portal" | "follow" | "pedir" | "sinal" | "recibo", ou null com o motivo.
 * desde: a data que conta para o prazo.
 */
export function decidir(msgs, hoje) {
  const externas = msgs.filter((m) => !daQuinta(m.de.email) && (m.portal || !ePortal(m.de.email)));
  const paraFora = (m) => daQuinta(m.de.email) && m.para.some((p) => !daQuinta(p.email));
  // Um colega a dizer "já respondi" conta como resposta: pode ter saído de outra caixa.
  const nossas = msgs.filter((m) => paraFora(m) || daQuinta(m.de.email) && JA_RESPONDIDO.test(normalizar(m.texto)) && !/\?/.test(m.texto));
  const ult = msgs[msgs.length - 1], cli = externas.filter((m) => !(m.portal && m.portal.lembrete && externas.some((x) => x !== m && x.portal && x.quando < m.quando))).at(-1), nos = nossas.at(-1);
  const portal = externas.map((m) => m.portal).filter(Boolean), t = (m) => normalizar(m.portal ? m.portal.texto : m.texto);
  const r = (etapa, desde, motivo) => ({ etapa, desde, motivo });

  if (ult.arquivo) return r(null, ult.quando, "Está no Arquivo");
  if (!externas.length && !nossas.length) return r(null, ult.quando, "Conversa interna");

  const recibo = nossas.filter((m) => /recibo/.test(normalizar(m.assunto)) && /sinal/.test(normalizar(m.assunto))).at(-1);
  const pedidoSinal = nossas.filter((m) => RESERVA.test(t(m)) || /reserva/.test(normalizar(m.assunto)) && !/pre-?reserva|pedido/.test(normalizar(m.assunto)) && m === msgs.find((x) => x.conversa === m.conversa)).at(0);
  const comprovativo = !recibo && pedidoSinal && externas.filter((m) => m.quando > pedidoSinal.quando && m.anexos && COMPROVATIVO.test(t(m))).at(0);
  const evento = pedidoSinal && datasDoTexto(pedidoSinal.assunto + "\n" + pedidoSinal.texto, pedidoSinal.quando).dias[0];
  if (comprovativo) return { ...r("recibo", comprovativo.quando), evento };

  // Depois das contas: falta o pagamento dos 50% ou o recibo dele.
  const contas = nossas.filter(eContas).at(-1);
  const contasFechadas = contas && nossas.some((m) => m.quando > contas.quando && /recibo/.test(normalizar(m.assunto)));
  const pagou = contas && !contasFechadas && externas.find((m) => m.quando > contas.quando && m.anexos && COMPROVATIVO.test(t(m)));
  if (pagou) return { ...r("recibo", pagou.quando), contas: true };

  const porResponder = cli && (!nos || cli.quando > nos.quando) && !cli.concluida;
  const quer = !recibo && !pedidoSinal && externas.filter((m) => QUER.test(t(m))).at(-1);
  if (porResponder && precisaResposta(cli.portal ? cli.portal.texto : cli.texto)) {
    // Desde a primeira mensagem ainda sem resposta, não desde a última.
    const desde = externas.find((m) => !nos || m.quando > nos.quando).quando;
    if (cli.portal) return entre(desde, hoje) > DIAS_PORTAL ? r(null, desde, "Pedido antigo do Casamentos.pt") : r("portal", desde);
    return quer && quer.quando >= desde ? r("pedir", desde) : r("responder", desde);
  }
  if (cli && cli.concluida && (!nos || cli.quando > nos.quando)) return r(null, cli.quando, "Marcada como concluída no Outlook");
  if (contas && !contasFechadas) {
    const desde = nos.quando, ha = entre(desde, hoje);
    return ha >= PRAZO && ha <= DIAS_FOLLOW ? { ...r("follow", desde), contas: true } : r(null, desde, "Contas enviadas, à espera do pagamento");
  }
  if (recibo) return r(null, recibo.quando, "Reservado, recibo enviado");
  if (cli && DESISTE.test(t(cli))) return r(null, cli.quando, "O cliente não avança");
  if (pedidoSinal) return { ...r("sinal", pedidoSinal.quando), evento };

  const v = visita(msgs.filter((m) => !m.portal));
  if (quer) return v && v >= meiaNoite(hoje) ? r(null, v, "Visita marcada") : r("pedir", quer.quando);
  if (v && v >= meiaNoite(hoje)) return r(null, v, "Visita marcada");
  if (portal.length && !nos) return r(null, cli.quando, "Última mensagem do Casamentos.pt não pede resposta");

  const desde = [ult.quando, v].filter(Boolean).sort((a, b) => a - b).at(-1), ha = entre(desde, hoje);
  const semResposta = nossas.filter((m) => !cli || m.quando > cli.quando);
  const lembretes = semResposta.filter((m, i) => i && entre(semResposta[i - 1].quando, m.quando) >= 5).length;
  if (ha < PRAZO) return r(null, desde, "À espera do cliente");
  if (ha > DIAS_FOLLOW || lembretes >= 2) return r(null, desde, "Sem resposta do cliente");
  return { ...r("follow", desde), lembretes };
}

/** O sinal também pode estar confirmado pelos ficheiros da pasta do evento (recibos enviados de outra caixa). */
export function confirmarComPastas(lista, pastas) {
  if (pastas) for (const x of lista) if (x.evento && ["sinal", "recibo"].includes(x.etapa) && pastas.get(chave(x.evento))?.sinal) Object.assign(x, { etapa: null, motivo: "Reservado, sinal na pasta do evento" });
  return lista;
}

/** O que se dá a ler ao botão. Os avisos do Casamentos.pt levam só o que o casal escreveu e a data que indicou no site. */
function paraBotao(m) {
  if (!m.portal) return { pedidoAssunto: m.assunto.replace(/^((re|fw|fwd|enc|res):\s*)+/i, ""), pedidoTexto: m.texto };
  const p = m.portal, l = [p.texto];
  if (p.data) l.push("Data do evento: em " + p.data.replace(/^([a-zç]+) (20\d\d)$/i, "$1 de $2"));
  if (p.convidados) l.push("Convidados: " + p.convidados.replace(/\D*(\d+).*/, "$1 pessoas"));
  return { pedidoAssunto: "Casamento", pedidoTexto: l.join("\n") };
}

/** Os eventos marcados para os próximos dias cujo email das contas ainda não seguiu. eventos: Map(chave -> evento). */
export const DIAS_CONTAS = 30, PRAZO_CONTAS = 15;   // dias antes do evento: quando aparece na lista e até quando deve seguir

export function contasPorEnviar(eventos, mensagens, pastas, hoje) {
  const daData = (m) => (/(\d\d)\/(\d\d)\/(20\d\d)/.exec(m.assunto) || []).slice(1).reverse().join("-");
  const contas = mensagens.filter((m) => daQuinta(m.de.email) && eContas(m)), enviadas = contas.map(daData);
  // Sem data no assunto: "Olá Ana e Rui," tem de ter os mesmos nomes das marcações.
  const saudadas = contas.filter((m) => !daData(m) && m.quando > new Date(hoje.getTime() - 90 * DIA)).map((m) => palavras(m.texto.split("\n").find((l) => l.trim()) || ""));
  const conversas = agrupar(mensagens);
  const r = [];
  for (const [k, e] of eventos) {
    const [a, m, d] = k.split("-").map(Number), dia = data(a, m, d), falta = entre(hoje, dia);
    if (e.estado !== "marcado" || falta < 0 || falta > DIAS_CONTAS || enviadas.includes(k)) continue;
    const nomes = e.nome.split(/ e | & /).map((x) => palavras(x)[0]).filter(Boolean);
    if (nomes.length > 1 && saudadas.some((s) => nomes.every((x) => s.includes(x)))) continue;
    // Emails com anexos dos noivos, do mais recente para o mais antigo: é num deles que vem a ficha.
    const comFicha = conversas.filter((c) => c.some((x) => x.evento === k || /reserva|ficha|casamento/.test(normalizar(x.assunto)) && datasDoTexto(x.assunto, x.quando).dias.some((y) => +y === +dia)))
      .flat().filter((x) => x.anexos && !daQuinta(x.de.email)).sort((x, y) => y.quando - x.quando).slice(0, 15).map((x) => x.id);
    const p = pastas && pastas.get(k);
    r.push({ id: "contas" + k, ultima: 0, cliente: true, nome: e.nome, assunto: `${e.casamento ? "Casamento" : e.tipo} de ${d} de ${MESES[m - 1]} de ${a}`, etapa: "contas", desde: dia, evento: dia,
      casamento: e.casamento, ficha: p ? p.ficha : null, comFicha, texto: "", link: "", datas: { dias: [], meses: [] } });
  }
  return r;
}

const palavras = (s) => normalizar(s).split(/[^a-z]+/).filter(Boolean);

/** Identificador curto e sem nomes, para guardar as correções no browser. */
function marca(s) { let a = 5381, b = 52711; for (const c of s) { a = Math.imul(a, 33) ^ c.codePointAt(0); b = Math.imul(b, 31) + c.codePointAt(0) | 0; } return (a >>> 0).toString(36) + (b >>> 0).toString(36); }

/** Lista final para o ecrã: um elemento por cliente. cfg: o que o monfalim.ini diz da equipa e de quem não é cliente. */
export function pendentes(mensagens, hoje, cfg) {
  const r = [];
  reconhecerEquipa(mensagens, cfg);
  for (const msgs of agrupar(mensagens)) {
    if (msgs.every((m) => m.arquivo)) continue;
    const externas = msgs.filter((m) => !daQuinta(m.de.email));
    const cliente = eCliente(msgs), d = decidir(msgs, hoje);
    // Quem escreveu, sem o endereço à vista: serve para lembrar quem não é cliente.
    const remetentes = [...new Set(externas.filter((m) => !m.portal && !ePortal(m.de.email)).map((m) => marca(m.de.email)))];
    if (!cliente || !externas.length && !d.etapa && d.motivo === "Conversa interna") {
      // Os emails da equipa escritos de um endereço de fora ficam à vista nesta lista, para o caso de haver engano no nome.
      const u = externas.at(-1) || msgs.filter((m) => equipa.has(m.de.email)).at(-1);
      if (!u) continue;
      r.push({ id: marca(u.chave), ultima: +u.quando, cliente: false, nome: u.de.nome || u.de.email, assunto: u.assunto, etapa: null, motivo: "Não parece pedido de cliente", desde: u.quando, link: u.link, mensagem: { id: u.id }, remetentes, ...paraBotao(u), texto: "", datas: { dias: [], meses: [] } });
      continue;
    }
    const portais = externas.filter((m) => m.portal), diretas = externas.filter((m) => !m.portal), ficha = Object.assign({}, ...portais.map((m) => Object.fromEntries(Object.entries(m.portal).filter(([, v]) => v))));
    // Um lembrete do Casamentos.pt só repete o pedido: mostra-se a última mensagem que o casal escreveu.
    const ult = externas.filter((m) => !(m.portal && m.portal.lembrete)).at(-1) || externas.at(-1) || msgs.at(-1), dest = msgs.flatMap((m) => m.para).find((p) => !daQuinta(p.email) && !ePortal(p.email));
    const texto = ult.portal ? ult.portal.texto : ult.texto;
    // A que mensagem se responde: à última do cliente; num follow-up, à nossa última, para as mesmas pessoas.
    const nossa = msgs.filter((m) => daQuinta(m.de.email) && m.para.some((p) => !daQuinta(p.email))).at(-1);
    const deles = externas.length ? { id: ult.id, portal: !!ult.portal } : null, nosso = nossa && { id: nossa.id, para: nossa.para.filter((p) => !daQuinta(p.email)).map((p) => p.email) };
    // Valem as datas de que o cliente falou por último.
    let datas = { dias: [], meses: [] };
    const lembrete = (m) => !!(m.portal && m.portal.lembrete);
    for (const m of [...externas].reverse().sort((a, b) => lembrete(a) - lembrete(b))) {
      // A mesma leitura de datas do botão.
      const e = paraBotao(m), x = interpretar(e.pedidoAssunto, e.pedidoTexto, meiaNoite(m.quando), "");
      if (x.datas.length || x.meses.length) { datas = { dias: x.datas.map((d) => d.data).filter((d) => d > hoje), meses: x.meses.filter((y) => new Date(y.ano, y.mes, 0) > hoje) }; break; }
    }
    r.push({ id: marca((externas[0] || msgs[0]).chave), ultima: +ult.quando, cliente: true, nome: ficha.nome || (diretas[0] && (diretas[0].de.nome || diretas[0].de.email)) || (dest && (dest.nome || dest.email)) || "Sem nome",
      assunto: ult.portal ? ["Casamentos.pt", ficha.data, ficha.convidados && ficha.convidados + " convidados"].filter(Boolean).join(", ") : ult.assunto, texto, ...paraBotao(ult), link: ult.link, lixo: externas.some((m) => m.lixo), lembrete: portais.some((m) => m.portal.lembrete),
      email: ficha.email || "", telefone: ficha.telefone || "", convidados: ficha.convidados || "", mensagem: deles || nosso, nossa: nosso || deles, remetentes, datas, ...d });
  }
  return r;
}
