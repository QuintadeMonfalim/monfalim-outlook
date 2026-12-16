// Resposta a pedidos (igual a RespostaPedido.cs do programa clássico).
// O texto vem SEMPRE do modelo Word da Quinta, que não é alterado. Só se adapta a saudação e as frases de disponibilidade.
// A assinatura do modelo não é copiada: o Outlook junta a assinatura de quem responde.

import { normalizar, nomeMes, diaDaSemana, dataPorExtenso } from "./texto.js";
import { Tipo } from "./pedido.js";

const ESTILO = "font-size:10.0pt;font-family:Verdana,sans-serif;color:black";

// ================================================================== ficheiros da Quinta
// ficheiros: [{ nome, modificado: Date, ... }]

function doTipo(n, tipo) { return tipo === Tipo.Casamento ? n.includes("casament") : (n.includes("bapti") || n.includes("batiz")); }
function anoMaximo(nome) { let m = 0; for (const a of nome.matchAll(/20\d\d/g)) m = Math.max(m, +a[0]); return m; }
function anoMinimo(nome) { let m = Infinity; for (const a of nome.matchAll(/20\d\d/g)) m = Math.min(m, +a[0]); return m === Infinity ? 0 : m; }
function maisRecente(a, b) {
  if (!a) return b;
  if (anoMaximo(b.nome) !== anoMaximo(a.nome)) return anoMaximo(b.nome) > anoMaximo(a.nome) ? b : a;
  return b.modificado > a.modificado ? b : a;
}

/** Modelo de email (Word com "Mail" no nome) para o tipo de evento. null se não houver. */
export function modelo(ficheiros, tipo) {
  let melhor = null;
  for (const f of ficheiros) {
    if (f.nome.startsWith("~$") || !/\.docx$/i.test(f.nome)) continue;
    const n = normalizar(f.nome);
    if (n.includes("mail") && doTipo(n, tipo)) melhor = maisRecente(melhor, f);
  }
  return melhor;
}

/** Documento Word cujo nome tem todas as palavras indicadas e o tipo de evento. */
export function documento(ficheiros, tipo, ...palavras) {
  let melhor = null;
  for (const f of ficheiros) {
    if (f.nome.startsWith("~$") || !/\.docx$/i.test(f.nome)) continue;
    const n = normalizar(f.nome);
    if (doTipo(n, tipo) && palavras.every((p) => n.includes(p))) melhor = maisRecente(melhor, f);
  }
  return melhor;
}

/** PDF das ementas para o tipo de evento; prefere o que cobre o ano do evento. Devolve { ficheiro, aviso }. */
export function ementas(ficheiros, tipo, anoEvento, nomePasta) {
  let melhor = null, cobre = false;
  for (const f of ficheiros) {
    if (!/\.pdf$/i.test(f.nome)) continue;
    const n = normalizar(f.nome);
    if (!doTipo(n, tipo)) continue;
    const c = anoEvento != null && anoMinimo(f.nome) <= anoEvento && anoEvento <= anoMaximo(f.nome);
    if (!melhor || (c && !cobre) || (c === cobre && anoMaximo(f.nome) > anoMaximo(melhor.nome))) { melhor = f; cobre = c; }
  }
  let aviso = null;
  if (!melhor) aviso = "Não encontrei as ementas de " + (tipo === Tipo.Casamento ? "casamentos" : "batizados") + " em " + nomePasta + ".";
  else if (anoEvento != null && !cobre && anoMaximo(melhor.nome) > 0) aviso = "As ementas encontradas (" + melhor.nome + ") não são de " + anoEvento + ".";
  return { ficheiro: melhor, aviso };
}

// ================================================================== reserva e ficha

/** Adapta uma linha do modelo de confirmação de reserva: data do evento e ano das provas. */
export function adaptarReserva(linha, d) {
  const txt = d.getDate() + " de " + nomeMes(d.getMonth() + 1) + " de " + d.getFullYear();
  let t = linha.replace(/(reserva do dia )(\d{1,2}\s+de\s+\p{L}+\s+de\s+\d{4}|[….\s]{2,}\S*?)(?=\s+para\b)/iu, (_, a) => a + txt);
  t = t.replace(/(n[oa] (?:início|inicio|princípio|principio) de )(20\d\d)/iu, (_, a) => a + d.getFullYear());
  return t;
}

/** Texto do email de envio da ficha (aprovado pela Quinta; não há modelo Word). */
export function textoFicha(tipo, d) {
  const evento = tipo === Tipo.Casamento ? "do vosso casamento" : "do vosso evento";
  const quando = d ? " (" + d.getDate() + " de " + nomeMes(d.getMonth() + 1) + " de " + d.getFullYear() + ")" : "";
  return [
    "Bom dia,",
    "Conforme combinado, envio em anexo a Ficha de Evento " + evento + quando + ".",
    "Pedimos que a preencham e nos devolvam por email até 15 dias antes do evento. Os campos a " + (tipo === Tipo.Casamento ? "verde" : "amarelo") + " são o mínimo indispensável para organizarmos o vosso dia; os restantes são facultativos e permitem personalizar ainda mais o evento.",
    "Qualquer dúvida no preenchimento, estamos à vossa disposição.",
    "Com os melhores cumprimentos,"];
}

// ================================================================== frases de disponibilidade

function lista(dias, completo) {
  const p = dias.map((d) => completo ? dataPorExtenso(d) : d.getDate() + " (" + diaDaSemana(d) + ")");
  return p.length === 1 ? p[0] : p.slice(0, -1).join(", ") + " e " + p[p.length - 1];
}

/**
 * Datas específicas pedidas pelo cliente: diz-se se estão ou não disponíveis.
 * Nos meses, só se indicam os dias livres. meses: [{ ano, mes, dias: [Date], pedidoPeloCliente }].
 * queDias: "sábados", "domingos" ou "sábados e domingos".
 */
export function frasesDisponibilidade(livres, ocupadas, meses, queDias = "sábados e domingos") {
  const f = [];
  livres = [...livres].sort((a, b) => a - b);
  ocupadas = [...ocupadas].sort((a, b) => a - b);
  if (livres.length > 0)
    f.push(livres.length === 1 ? "Informamos que o dia " + dataPorExtenso(livres[0]) + " ainda se encontra disponível."
                               : "Informamos que os dias " + lista(livres, true) + " ainda se encontram disponíveis.");
  if (ocupadas.length > 0)
    f.push(ocupadas.length === 1 ? "Infelizmente, o dia " + dataPorExtenso(ocupadas[0]) + " já se encontra reservado."
                                 : "Infelizmente, os dias " + lista(ocupadas, true) + " já se encontram reservados.");
  // Vários meses pedidos pelo cliente ("entre maio e outubro"): uma lista, mês a mês, só com os meses que têm dias livres.
  const pedidos = meses.filter((x) => x.pedidoPeloCliente);
  if (pedidos.length >= 2) {
    const ambos = queDias.includes(" e ");
    const comDias = pedidos.filter((m) => m.dias.length > 0);
    if (comDias.length === 0) {
      const ord = [...pedidos].sort((a, b) => (a.ano * 12 + a.mes) - (b.ano * 12 + b.mes));
      const i = ord[0], u = ord[ord.length - 1];
      const periodo = i.ano === u.ano ? nomeMes(i.mes) + " e " + nomeMes(u.mes) + " de " + u.ano
                                      : nomeMes(i.mes) + " de " + i.ano + " e " + nomeMes(u.mes) + " de " + u.ano;
      f.push("Infelizmente, já não temos " + (ambos ? "sábados nem domingos" : queDias) + " disponíveis entre " + periodo + ".");
    } else {
      f.push("Temos ainda disponíveis os seguintes " + queDias + ":");
      for (const m of comDias) {
        const p = [...m.dias].sort((a, b) => a - b).map((d) => ambos ? d.getDate() + " (" + diaDaSemana(d) + ")" : String(d.getDate()));
        const l = p.length === 1 ? p[0] : p.slice(0, -1).join(", ") + " e " + p[p.length - 1];
        f.push("- " + nomeMes(m.mes) + " de " + m.ano + ": " + l);
      }
    }
    meses = meses.filter((x) => !x.pedidoPeloCliente);
  }
  for (const m of meses) {
    const mes = nomeMes(m.mes) + " de " + m.ano;
    const dias = [...m.dias].sort((a, b) => a - b);
    if (dias.length === 0) f.push("Em " + mes + " já não temos " + (queDias.includes(" e ") ? "sábados nem domingos" : queDias) + " disponíveis.");
    else if (m.pedidoPeloCliente) f.push("Para " + mes + ", temos ainda " + (dias.length === 1 ? "disponível o dia " : "disponíveis os dias ") + lista(dias, false) + ".");
    else f.push("Temos ainda " + (dias.length === 1 ? "disponível" : "disponíveis") + ", em " + mes + ", " + (dias.length === 1 ? "o dia " : "os dias ") + lista(dias, false) + ".");
  }
  return f;
}

// ================================================================== email

export function saudacao(agora) {
  const h = agora.getHours();
  return h < 13 ? "Bom dia" : h < 20 ? "Boa tarde" : "Boa noite";
}

/** Corpo HTML: o modelo, com a saudação adaptada e as frases de disponibilidade. ajustar: alteração a cada linha (ou null). */
export function gerar(modelo, nome, agora, frases, ajustar) {
  const linhas = modelo.map((s) => ajustar ? ajustar((s || "").trim()) : (s || "").trim());

  const saud = saudacao(agora) + (!nome ? "," : " " + nome.trim() + ",");
  let iSaud = -1;
  for (let i = 0; i < linhas.length; i++) {
    if (linhas[i].length === 0) continue;
    if (/^(bom dia|boa tarde|boa noite|ola|caro|cara|exm)/.test(normalizar(linhas[i]))) { linhas[i] = saud; iSaud = i; }
    break;
  }
  if (iSaud < 0) { linhas.unshift(saud); iSaud = 0; }

  if (frases && frases.length > 0) {
    let pos = iSaud + 1;
    for (let i = iSaud + 1; i < linhas.length; i++) {
      const n = normalizar(linhas[i]);
      if (n.includes("obrigad") && n.includes("contacto")) { pos = i + 1; break; }
    }
    linhas.splice(pos, 0, ...frases);
  }

  // Termina na despedida (a assinatura é a do Outlook de quem responde)
  for (let i = 0; i < linhas.length; i++) {
    if (/^((com os )?(melhores )?cumprimentos|ate breve|atenciosamente|beijinhos)/.test(normalizar(linhas[i]))) { linhas.splice(i + 1); break; }
  }

  const p = (t) => "<p style=\"margin:0\"><span style=\"" + ESTILO + "\">" + t + "</span></p>\r\n";
  let h = "", emLista = false;
  for (const l of linhas) {
    if (l.length === 0) continue;
    const item = /^[-–•]\s*/.test(l);
    if (!item && emLista) { h += p("&nbsp;"); emLista = false; }
    h += p(esc(l));
    if (item) emLista = true;
    else if (!l.endsWith(":")) h += p("&nbsp;");
  }
  return h;
}

export function esc(s) {
  return (s || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}
