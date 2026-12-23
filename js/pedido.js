// Interpretação do email de um cliente (igual a PedidoCliente.cs do programa clássico).
// Sem IA: procura padrões conhecidos (datas, meses, tipo de evento, n.º de convidados, nome).

import { semAcentos, normalizar, ci, data, diasNoMes, mesmoDia, ddmmaaaa, dois, diaDaSemana } from "./texto.js";

export const Tipo = { Desconhecido: "desconhecido", Casamento: "casamento", Outro: "outro" };
export const Resposta = { Ementas: "ementas", Ficha: "ficha", Reserva: "reserva", Outra: null };

const MESES_N = ["janeiro", "fevereiro", "marco", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"];
const MESES_C = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"];
const MES = "(janeiro|fevereiro|marco|abril|maio|junho|julho|agosto|setembro|outubro|novembro|dezembro|jan|fev|mar|abr|mai|jun|jul|ago|set|out|nov|dez)";
const MES_COMPLETO = "(janeiro|fevereiro|marco|abril|maio|junho|julho|agosto|setembro|outubro|novembro|dezembro)";

function indiceMes(s) {
  const i = MESES_N.indexOf(s);
  return i >= 0 ? i + 1 : MESES_C.indexOf(s.slice(0, 3)) + 1;
}

function todas(re, s) { return Array.from(s.matchAll(re)); }

/**
 * @param remetente nome de quem enviou (como aparece no Outlook), para a saudação
 * @returns { mensagem, datas:[{data, original, anoDeduzido, aviso}], meses:[{ano, mes, original, anoDeduzido}], tipo, porqueTipo,
 *            convidados, falaDeDisponibilidade, diasSemana:[6|0], nome, porqueNome, resposta, porqueResposta }
 */
export function interpretar(assunto, corpo, hoje, remetente) {
  const p = { mensagem: semHistorico(corpo || ""), datas: [], meses: [], tipo: Tipo.Desconhecido, porqueTipo: null, convidados: null,
              falaDeDisponibilidade: false, diasSemana: [], nome: "", porqueNome: null, resposta: null, porqueResposta: null };
  const texto = (assunto || "") + "\n" + p.mensagem;
  let n = semAcentos(texto).toLowerCase().replace(/\s/g, " ");
  let orig = texto;
  if (n.length !== texto.length) { n = normalizar(texto); orig = n; }
  const O = (m) => orig.substr(m.index, m[0].length).trim().replace(/[.,]+$/, "");
  const usados = [];
  const sobrepoe = (i, l) => usados.some((u) => i < u[1] && i + l > u[0]);

  // Se o email só fala de um ano ("em 2027"), é esse o ano das datas e meses sem ano.
  const anos = [];
  for (const a of todas(/\b(20\d\d)\b/g, n)) { const v = +a[0]; if (v >= hoje.getFullYear() && !anos.includes(v)) anos.push(v); }
  const anoUnico = anos.length === 1 ? anos[0] : null;

  // 1) "20 de março de 2027", "20 e 27 de março", "sábado, 20 mar 2027", "dia 5 de junho"
  for (const m of todas(new RegExp("\\b((?:\\d{1,2}\\s*(?:,|ou|e|/|-)\\s*)*)(\\d{1,2})(?:o)?\\s*(?:de\\s+)?" + MES + "\\b\\.?(?:\\s*(?:de|,)?\\s*(20\\d\\d))?", "g"), n)) {
    const mes = indiceMes(m[3]);
    const ano = m[4] ? +m[4] : null;
    const dias = todas(/\d{1,2}/g, m[1] || "").map((d) => +d[0]);
    dias.push(+m[2]);
    let algum = false;
    for (const dia of dias) algum = juntar(p, dia, mes, ano != null ? ano : anoUnico, O(m), n, m.index, hoje) || algum;
    if (algum) usados.push([m.index, m.index + m[0].length]);
  }

  // 2) 20/03/2027, 20-03-27, 20.03.2027, 20/03 (o ponto só com ano, para não confundir com valores)
  for (const m of todas(/(?<![\d/.,-])(\d{1,2})([/.-])(\d{1,2})(?:\2(\d{4}|\d{2}))?(?![\d/-]|[.,]\d)/g, n)) {
    if (sobrepoe(m.index, m[0].length)) continue;
    if (m[2] === "." && !m[4]) continue;
    let ano = null;
    if (m[4]) { const a = +m[4]; ano = a < 100 ? 2000 + a : a; }
    if (juntar(p, +m[1], +m[3], ano != null ? ano : anoUnico, O(m), n, m.index, hoje)) usados.push([m.index, m.index + m[0].length]);
  }

  // 3) 2027-03-20
  for (const m of todas(/\b(20\d\d)-(\d{1,2})-(\d{1,2})\b/g, n)) {
    if (sobrepoe(m.index, m[0].length)) continue;
    if (juntar(p, +m[3], +m[2], +m[1], O(m), n, m.index, hoje)) usados.push([m.index, m.index + m[0].length]);
  }

  // 4) Intervalo de meses: "entre maio e outubro", "de junho a setembro de 2027"
  for (const m of todas(new RegExp("\\b(?:entre|de|desde|do mes de)\\s+" + MES_COMPLETO + "\\s+(?:e|a|ate|ao)\\s+(?:o\\s+)?(?:mes\\s+de\\s+)?" + MES_COMPLETO +
                                   "(?:\\s+(?:(?:de|do)\\s+)?(20\\d\\d))?\\b", "g"), n)) {
    if (sobrepoe(m.index, m[0].length)) continue;
    const m1 = indiceMes(m[1]), m2 = indiceMes(m[2]);
    const duracao = (m2 - m1 + 12) % 12;
    let fimAno, deduzido = false;
    if (m[3]) fimAno = +m[3];
    else if (anoUnico != null) fimAno = anoUnico + (m2 < m1 ? 1 : 0);
    else {
      const ini = m1 >= hoje.getMonth() + 2 ? hoje.getFullYear() : hoje.getFullYear() + 1;
      fimAno = ini + (m2 < m1 ? 1 : 0);
      deduzido = true;
    }
    let d = new Date(fimAno, m2 - 1 - duracao, 1);
    for (let k = 0; k <= duracao; k++, d = new Date(d.getFullYear(), d.getMonth() + 1, 1))
      juntarMes(p, { ano: d.getFullYear(), mes: d.getMonth() + 1, original: O(m), anoDeduzido: deduzido });
    usados.push([m.index, m.index + m[0].length]);
  }

  // 5) Só o mês, ou uma lista de meses: "março de 2027", "julho 2027", "em setembro", "junho ou julho de 2027", "para maio do próximo ano"
  for (const m of todas(new RegExp("\\b(?:(em|para|no mes de|durante|inicio de|fim de|final de|meados de)\\s+)?(" + MES_COMPLETO + "\\b(?:(?:\\s*[,/]\\s*|\\s+)(?:(?:e|ou)\\s+)?(?:(?:de|em|para)\\s+)?" + MES_COMPLETO + "\\b)*)" +
                                   "(?:\\s+(?:(?:de|do)\\s+)?(20\\d\\d|proximo ano|ano que vem))?\\b", "g"), n)) {
    const comAno = m[5] != null;
    if (!m[1] && !comAno) continue;   // "maio" solto não chega
    const lista = todas(new RegExp("\\b" + MES_COMPLETO + "\\b", "g"), m[2]), inicio = m.index + m[0].indexOf(m[2]);
    const ultimo = indiceMes(lista[lista.length - 1][1]);
    for (const x of lista) {
      if (sobrepoe(inicio + x.index, x[0].length)) continue;
      const mes = indiceMes(x[1]);
      const mp = { mes, original: O(m), anoDeduzido: false, ano: 0 };
      if (comAno && /^\d/.test(m[5])) { mp.ano = +m[5]; mp.anoDeduzido = mes > ultimo; }   // "dezembro ou janeiro de 2028": confirmar o ano
      else if (comAno) { mp.ano = hoje.getFullYear() + 1; mp.anoDeduzido = true; }
      else if (anoUnico != null) mp.ano = anoUnico;
      else {
        mp.ano = mes >= hoje.getMonth() + 1 ? hoje.getFullYear() : hoje.getFullYear() + 1;
        if (mes === hoje.getMonth() + 1) mp.ano = hoje.getFullYear() + 1;   // o mês corrente já está praticamente fechado
        mp.anoDeduzido = true;
      }
      juntarMes(p, mp);
    }
  }
  p.meses.sort((a, b) => (a.ano * 12 + a.mes) - (b.ano * 12 + b.mes));

  // Dias da semana preferidos (6 = sábado, 0 = domingo)
  if (/\bsabados?\b/.test(n)) p.diasSemana.push(6);
  if (/\bdomingos?\b/.test(n)) p.diasSemana.push(0);

  nomeParaSaudacao(p, remetente);

  // Tipo de evento
  const casamento = /\b(casamento|casamentos|casar|casarmos|casamo|noivos?|noiva|boda|matrimonio)\b/.test(n);
  const outro = /\b(batizados?|baptizados?|batismos?|baptismos?|comunhao|comunhoes|aniversarios?|jantar(?:es)? de empresas?|eventos? de empresas?|eventos? corporativos?|corporativos?|team building)\b/.exec(n);
  if (casamento && !outro) { p.tipo = Tipo.Casamento; p.porqueTipo = "o email fala em casamento"; }
  else if (outro && !casamento) { p.tipo = Tipo.Outro; p.porqueTipo = "o email fala em \"" + outro[0] + "\""; }

  // Número de convidados
  const c = /(?:cerca de|aproximadamente|aprox\.?|perto de|entre|uns|umas|ate)?\s*\b(\d{2,3})\b(?:\s*(?:a|-|e)\s*\d{2,3})?\s*(convidados|pessoas|pax|adultos)/.exec(n);
  if (c) p.convidados = +c[1];

  p.falaDeDisponibilidade = p.datas.length > 0 || p.meses.length > 0 ||
    /\b(disponibilidade|disponivel|disponiveis|livre|livres|vaga|vagas|data|datas)\b/.test(n);

  // Que resposta preparar (a ficha anexada, que leva às contas, é vista por quem chama)
  let r;
  if ((r = /\b(avancar com a reserva|queremos reservar|gostariamos de reservar|queriamos reservar|confirmar a reserva|confirmamos a (data|reserva)|fechar a data|reservar (a|o) (data|dia)|ficar com (a data|o dia)|decidimos (avancar|ficar|fazer|realizar)|vamos avancar)\b/.exec(n)))
  { p.resposta = Resposta.Reserva; p.porqueResposta = "o email fala em \"" + O(r) + "\""; }
  else if ((r = /\b(enviar|mandar|envio|receber)\b[^.?!]{0,30}\bficha\b|\bficha\b[^.?!]{0,30}\b(preencher|preenchimento)\b/.exec(n)))
  { p.resposta = Resposta.Ficha; p.porqueResposta = "o email pede a ficha"; }
  else if ((r = /\b(ementas?|precos?|orcamentos?|disponibilidade|disponivel|condicoes|valores|tabela|informacoes|informacao)\b/.exec(n)) || p.falaDeDisponibilidade)
  { p.resposta = Resposta.Ementas; p.porqueResposta = r ? "o email fala em \"" + O(r) + "\"" : "o email fala de datas"; }
  else p.porqueResposta = "não reconheci um pedido habitual";

  p.datas.sort((a, b) => a.data - b.data);
  return p;
}

function juntar(p, dia, mes, ano, original, n, posicao, hoje) {
  if (mes < 1 || mes > 12 || dia < 1 || dia > 31) return false;
  const d = { original, anoDeduzido: false, aviso: null, data: null };
  let a;
  if (ano != null) a = ano;
  else {
    a = hoje.getFullYear();
    if (dia > diasNoMes(a, mes) || data(a, mes, Math.min(dia, diasNoMes(a, mes))) < hoje) a++;
    d.anoDeduzido = true;
  }
  if (a < 2000 || a > 2100 || dia > diasNoMes(a, mes)) return false;
  d.data = data(a, mes, dia);
  if (p.datas.some((x) => mesmoDia(x.data, d.data))) return true;

  if (d.data < hoje) d.aviso = "Esta data já passou.";
  // Dia da semana escrito pelo cliente ("sábado, 20 de março") — confere.
  const antes = n.substr(Math.max(0, posicao - 16), Math.min(16, posicao));
  const ds = /(segunda|terca|quarta|quinta|sexta|sabado|domingo)[^a-z]*$/.exec(antes);
  if (ds) {
    const esperado = ["domingo", "segunda", "terca", "quarta", "quinta", "sexta", "sabado"].indexOf(ds[1]);
    if (esperado >= 0 && esperado !== d.data.getDay())
      d.aviso = "O cliente escreveu \"" + ds[1] + "\", mas " + ddmmaaaa(d.data) + " é " + diaDaSemana(d.data) + ".";
  }
  p.datas.push(d);
  return true;
}

function juntarMes(p, mp) {
  if (p.meses.some((x) => x.ano === mp.ano && x.mes === mp.mes)) return;
  if (p.datas.some((x) => x.data.getFullYear() === mp.ano && x.data.getMonth() + 1 === mp.mes)) return;
  p.meses.push(mp);
}

// ------------------------------------------------------------------ nome

const NOME = "(\\p{Lu}[\\p{Ll}'-]+)";
const GENERICO = /^(casamento|casamentos|wedding|noivos|noiva|noivo|familia|família|family|the|batizados?|baptizados?|info|geral|contacto|eventos?)$/i;

function nomeParaSaudacao(p, remetente) {
  const msg = p.mensagem;
  let eu = null, par = null, m;
  if ((m = new RegExp("(?:" + ci("chamo-me") + "|" + ci("o meu nome") + " (?:" + ci("é") + "|" + ci("e") + ")|" + ci("sou") + " (?:" + ci("a") + "|" + ci("o") + "))\\s+" + NOME, "u").exec(msg))) eu = m[1];
  if ((m = new RegExp("(?:" + ["o meu", "a minha", "meu", "minha"].map(ci).join("|") + ")\\s+(?:" +
      ["noivo", "noiva", "namorado", "namorada", "companheiro", "companheira", "futuro marido", "futura mulher", "marido", "mulher"].map(ci).join("|") +
      ")\\s*,?\\s+" + NOME, "u").exec(msg))) par = m[1];
  // "Somos a Marta e o Pedro", "Somos o Pedro e a Marta"
  const ao = "(?:(?:" + ci("a") + "|" + ci("o") + ")\\s+)?";
  if ((m = new RegExp(ci("somos") + "\\s+" + ao + NOME + "\\s+" + ci("e") + "\\s+" + ao + NOME, "u").exec(msg))) { eu = m[1]; par = m[2]; }

  // Remetente sem palavras genéricas: "Casamento Rebeca e João" -> "Rebeca e João"
  let rem = null;
  if (remetente && !remetente.includes("@")) {
    rem = remetente.trim().split(/\s+/).filter((w) => !GENERICO.test(w)).join(" ").trim();
    if (rem.includes(",")) rem = rem.slice(rem.indexOf(",") + 1).trim();   // "Apelido, Nome"
  }
  let casalRem = null;
  if (rem) {
    const c = new RegExp("^" + NOME + "(?:\\s+\\S+)*?\\s+(?:e|&)\\s+" + NOME, "u").exec(rem);
    if (c) casalRem = c[1] + " e " + c[2];
  }

  // Assinatura: a linha a seguir à despedida
  let assin = null;
  const linhas = msg.replace(/\r\n/g, "\n").split("\n");
  for (let i = 0; i < linhas.length - 1; i++) {
    if (!/^(obrigad|agradec|cumprimentos|melhores cumprimentos|atenciosamente|beijinhos|bjs|abraco|grat)/.test(normalizar(linhas[i]))) continue;
    for (let j = i + 1; j < linhas.length; j++) {
      const l = linhas[j].trim();
      if (l.length === 0) continue;
      const s = new RegExp("^" + NOME + "(?:\\s+(?:e|&)\\s+" + NOME + ")?(?:\\s+\\p{Lu}[\\p{Ll}'-]+){0,3}$", "u").exec(l);
      if (s) assin = s[2] ? s[1] + " e " + s[2] : s[1];
      break;
    }
  }

  if (eu && par) { p.nome = eu + " e " + par; p.porqueNome = "pela apresentação no email"; }
  else if (casalRem) { p.nome = casalRem; p.porqueNome = "pelo nome do remetente"; }
  else if (eu) { p.nome = eu; p.porqueNome = "pela apresentação no email"; }
  else if (assin) { p.nome = assin; p.porqueNome = "pela assinatura"; }
  else if (rem && new RegExp("^" + NOME, "u").test(rem)) { p.nome = rem.split(" ")[0]; p.porqueNome = "pelo nome do remetente"; }
  if (p.nome.length > 0 && !p.nome.includes(" e ") && par && par !== p.nome) p.nome += " e " + par;
}

/** Corta o histórico citado ("De: ...", "-----Original Message-----", "Em ... escreveu:", linhas com ">"). */
export function semHistorico(corpo) {
  const r = [];
  for (const linha of corpo.replace(/\r\n/g, "\n").split("\n")) {
    const t = linha.trim();
    if (/^(De|From|Enviado|Sent)\s*:/i.test(t)) break;
    if (/^-{2,}\s*(Original|Mensagem|Forwarded|Reencaminhad)/i.test(t)) break;
    if (/^_{8,}$/.test(t)) break;
    if (/^(Em|On)\s.+(escreveu|wrote)\s*:?\s*$/i.test(t)) break;
    if (t.startsWith(">")) continue;
    r.push(linha.replace(/\s+$/, ""));
  }
  return r.join("\n").replace(/(\r?\n){3,}/g, "\n\n").trim();
}

// ------------------------------------------------------------------ lista de datas escrita no ecrã

/** "20/03/2027; 27/03/2027; 05/2027" (o último = mês inteiro). Devolve o erro, ou null se estiver bem. */
export function lerListaDatas(s, dias, meses) {
  for (const bruto of (s || "").split(/[;,\s]+/)) {
    const t = bruto.trim();
    if (t.length === 0 || t === "e") continue;
    const d = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})$/.exec(t);
    const m = /^(\d{1,2})[/.-](\d{4})$/.exec(t);
    if (d) {
      const dia = +d[1], mes = +d[2], ano = +d[3];
      if (mes < 1 || mes > 12 || ano < 2000 || ano > 2100 || dia < 1 || dia > diasNoMes(ano, mes)) return "Data inválida: " + t;
      const dt = data(ano, mes, dia);
      if (!dias.some((x) => mesmoDia(x, dt))) dias.push(dt);
    } else if (m) {
      const mes = +m[1], ano = +m[2];
      if (mes < 1 || mes > 12 || ano < 2000 || ano > 2100) return "Mês inválido: " + t;
      if (!meses.some((x) => x[0] === ano && x[1] === mes)) meses.push([ano, mes]);
    } else return "Não percebi \"" + t + "\". Escreva 20/03/2027 (um dia) ou 03/2027 (um mês).";
  }
  dias.sort((a, b) => a - b);
  return null;
}

/** O que o interpretador encontrou, no formato da caixa do ecrã. */
export function listaDatas(p) {
  return p.datas.map((d) => ddmmaaaa(d.data)).concat(p.meses.map((m) => dois(m.mes) + "/" + m.ano)).join("; ");
}
