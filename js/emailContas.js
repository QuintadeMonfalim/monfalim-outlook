// Gera a proposta de email de contas (HTML), com base no modelo do email de referência — igual ao GeradorEmail.cs.
// Só produz texto: quem abre o rascunho no Outlook é o painel. Nunca envia nada.

import { Dec } from "./decimal.js";
import { totalQuartos, TratamentoIva, BaseMinimo, Liquidacao } from "./calculo.js";
import { NOMES } from "./preparacao.js";
import { ddmmaaaa } from "./texto.js";

const ESTILO = "font-size:10.0pt;font-family:Verdana,sans-serif;color:black";
const AGRUPADOS = [NOMES.CIVIL, NOMES.PRESUNTO, NOMES.MARCADORES, NOMES.ALMOFADAS, NOMES.BALOICO, NOMES.CANDY, NOMES.FOGO, NOMES.SPARKLES];

/**
 * p = resultado da preparação (concluído), cfg = { iban, contactoExtras, equipaCC: [] }, remetenteFicha = endereço de quem enviou a ficha.
 * Devolve { responder, para: [], cc: [], assunto, corpoHtml }.
 */
export function gerarEmailContas(p, cfg, remetenteFicha) {
  const f = p.ficha, e = p.entrada, r = p.calculo;
  if (!r || !p.concluido) throw new Error("As contas ainda não estão concluídas.");

  const m = { responder: !!remetenteFicha && contemEmail(f.emails, remetenteFicha), para: [...f.emails], cc: [], assunto: "", corpoHtml: "" };
  for (const c of cfg.equipaCC || []) if (!contemEmail(m.para, c)) m.cc.push(c);
  m.assunto = "Quinta de Monfalim | Contas casamento " + ddmmaaaa(e.dataEvento);

  const h = [];
  par(h, "Olá " + saudacaoNoivos(f) + ",");
  vazio(h);
  par(h, "Muito obrigado pelo envio da Ficha. Vamos então às contas do vosso casamento:");
  vazio(h);

  // 1. Preço por pessoa
  const staff = e.staffExtra > 0 && e.precoStaffExtra;
  titulo(h, "1. Preço por pessoa");
  par(h, "Ementa " + e.ementa + " = " + eur(e.precoEmenta.valor) + "/pax");
  for (const x of e.extrasPorPessoa) par(h, x.nome + " = " + eur(x.precoIvaIncluido.valor) + "/pax");
  if (e.extrasPorPessoa.length > 0) par(h, "Total = " + eur(r.precoPorPessoa) + "/pax");
  if (r.pessoasEmFalta.maior(0)) par(h, "Pessoas em falta (até perfazer o mínimo exigido) = " + eur(e.penalizacaoPorPessoaEmFalta.valor) + "/pax");
  if (staff) par(h, "Staff extra = " + eur(e.precoStaffExtra.valor) + "/pax");
  vazio(h);

  // 2. Número de pessoas
  titulo(h, "2. Número de pessoas");
  const quem = [e.adultos + " adultos"];
  if (e.criancas50 > 0) quem.push(e.criancas50 + (e.criancas50 === 1 ? " criança" : " crianças") + " a " + e.percentagemCriancas.valor.numero() + "%");
  par(h, r.pagantesEquivalentes.numero() + " pagantes a 100% (" + quem.join(" + ") + ")");
  if (r.pessoasEmFalta.maior(0)) {
    const baseMin = e.baseMinimo === BaseMinimo.Adultos ? " adultos" : " pagantes a 100%";
    par(h, r.pessoasEmFalta.numero() + " pessoas em falta (até perfazer o mínimo de " + e.minimoAdultos.valor.numero() + baseMin + ")");
  }
  if (staff) par(h, e.staffExtra + " Staff extra");
  vazio(h);

  // 3. Custo total
  const extrasNoTotal = e.liquidacaoExtras === Liquidacao.IncluidaNoTotal && e.extrasIndividuais.length > 0;
  titulo(h, "3. Custo total");
  par(h, r.pagantesEquivalentes.numero() + " pagantes x " + eur(r.precoPorPessoa) + " = " + eur(r.refeicoes));
  if (r.pessoasEmFalta.maior(0)) par(h, r.pessoasEmFalta.numero() + " pessoas em falta x " + eur(e.penalizacaoPorPessoaEmFalta.valor) + " = " + eur(r.penalizacao));
  if (staff) par(h, e.staffExtra + " Staff extra x " + eur(e.precoStaffExtra.valor) + " = " + eur(r.staff));
  if (extrasNoTotal) par(h, "Extras (ver ponto 5) = " + eur(r.extrasComIva) + " (IVA incluído)");
  par(h, "TOTAL = <u>" + eur(r.totalServico) + "</u>", true);
  vazio(h);

  // 4. Pagamento
  const pct = e.percentagemReforco.valor;
  const resto = r.totalServico.menos(r.reforco);
  titulo(h, "4. Pagamento");
  sub(h, "4.1. A pagar agora");
  par(h, pct.numero() + "% = <b><u>" + eur(r.reforco) + "</u></b>", true);
  vazio(h);
  par(h, "Este pagamento deverá ser feito por transferência bancária para a conta da Quinta:");
  par(h, cfg.iban ? "IBAN " + cfg.iban : "IBAN [preencher — não está no monfalim.ini]");
  vazio(h);
  par(h, "Pedimos que nos enviem sff comprovativo por mail.");
  vazio(h);
  sub(h, "4.2. A pagar " + e.momentoRestante);
  par(h, Dec.de(100).menos(pct).numero() + "% - Sinal = " + eur(resto) + " - " + eur(r.sinal) + " = <b><u>" + eur(r.restante) + "</u></b>", true);
  if (r.quartos.maior(0))
    par(h, "A este valor acrescem os quartos (ver ponto 6): " + eur(r.restante) + " + " + eur(r.quartos) + " = <b><u>" + eur(r.pagarNoDia) + "</u></b>", true);
  vazio(h);
  par(h, "O pagamento no dia pode ser feito através de Multibanco (ou entrega do comprovativo de transferência bancária, caso já a tenham efetuado).");
  vazio(h);

  // 5. Vários (extras individuais), pela ordem do modelo
  if (e.extrasIndividuais.length > 0) {
    titulo(h, "5. Vários");
    const n = { v: 0 };
    grupo(h, n, "Cerimónia Civil", e, [NOMES.CIVIL]);
    grupo(h, n, "Presunto cortado à vista", e, [NOMES.PRESUNTO]);
    grupo(h, n, "Decoração extra", e, [NOMES.MARCADORES, NOMES.ALMOFADAS, NOMES.BALOICO, NOMES.CANDY]);
    grupo(h, n, temExtra(e, NOMES.SPARKLES) ? "Fogo preso e sparkles" : "Fogo Preso", e, [NOMES.FOGO, NOMES.SPARKLES]);
    grupo(h, n, "Outros", e, null);
    n.v++;
    sub(h, "5." + n.v + ". Resumo");
    const todosMaisIva = e.extrasIndividuais.every((x) => x.iva === TratamentoIva.MaisIva);
    const total = todosMaisIva ? "total = " + eur(r.extrasSemIva) + " + IVA" : "total = " + eur(r.extrasComIva) + " com IVA";
    if (extrasNoTotal) par(h, "Os valores acima (<b><u>" + esc(total) + "</u></b>) já estão incluídos no total e nos pagamentos do ponto 4.", true);
    else par(h, "Podem combinar o pagamento dos valores acima (<b><u>" + esc(total) + "</u></b>) diretamente com " +
      (cfg.contactoExtras ? "a " + esc(cfg.contactoExtras) : "a Quinta") + ".", true);
    vazio(h);
  }

  // 6. Quartos
  const q = e.quartos;
  const tq = q && q.numero > 0 ? totalQuartos(q) : null;
  if (tq) {
    titulo(h, (e.extrasIndividuais.length > 0 ? "6" : "5") + ". Quartos");
    let precos = "O valor de cada quarto é de " + eur(q.precoPrimeiraNoite.valor);
    if (q.precoCamaExtra) precos += " e cada cama extra tem um custo adicional de " + eur(q.precoCamaExtra.valor);
    if (q.noites > 1) precos += ". Cada noite adicional custa " + eur(q.precoNoiteAdicional.valor) + " por quarto" + (q.precoCamaExtra ? " (a cama extra paga-se em cada noite)" : "");
    par(h, precos + ".");
    vazio(h);
    const quartos = q.numero + (q.numero === 1 ? " quarto alugado" : " quartos alugados") +
      (q.camasExtra > 0 ? " (" + q.camasExtra + " com cama extra)" : "") + (q.noites > 1 ? ", durante " + q.noites + " noites" : "");
    if (q.pagosPelosNoivos)
      par(h, "Temos a indicação de que serão os noivos a pagar os quartos, pelo que o valor correspondente aos " + quartos +
        ", num total de " + eur(tq) + ", também acresce ao valor a pagar no dia.");
    else
      par(h, "Temos a indicação de que serão os convidados a pagar os quartos (" + quartos + ", num total de " + eur(tq) +
        "). O pagamento deverá ser feito no momento da entrega da chave (por favor transmitam aos convidados que poderão pagar com MB, dinheiro ou levar comprovativo de transferência bancária já efetuada).");
    vazio(h);
  }
  // Nota do vinho (só se a ficha falar em desconto)
  const vinho = notaVinho(f.vinhoTexto);
  if (vinho) { par(h, vinho); vazio(h); }

  par(h, "Estamos à disposição para qualquer dúvida que tenham.");
  vazio(h);
  par(h, "Com os melhores cumprimentos,");
  vazio(h);
  m.corpoHtml = h.join("");
  return m;
}

function grupo(h, n, tituloGrupo, e, nomes) {
  const itens = e.extrasIndividuais.filter((x) => nomes == null ? !AGRUPADOS.includes(x.nome) : nomes.includes(x.nome));
  if (itens.length === 0) return;
  n.v++;
  sub(h, "5." + n.v + ". " + tituloGrupo);
  // Um só item, com quantidade 1: "Valor = 250€ + IVA" (como no modelo)
  if (itens.length === 1 && itens[0].quantidade === 1 && nomes != null && (nomes.length === 1 || itens[0].nome === NOMES.FOGO))
    par(h, "Valor = " + eur(itens[0].precoUnitario.valor) + (itens[0].iva === TratamentoIva.MaisIva ? " + IVA" : ""));
  else for (const x of itens) par(h, linhaExtra(x));
  vazio(h);
}

function temExtra(e, nome) { return e.extrasIndividuais.some((x) => x.nome === nome); }

function linhaExtra(x) {
  const q = x.quantidade, s = x.precoUnitario.valor.vezes(q);
  const sufixo = x.iva === TratamentoIva.MaisIva ? " + IVA" : "";
  if (q === 1) return x.nome + " = " + eur(s) + sufixo;
  return q + " " + x.nome + " x " + eur(x.precoUnitario.valor) + " cada = " + eur(s) + sufixo;
}

/** "Sofia Serra" + "Gonçalo Gomes" -> "Sofia e Gonçalo". */
export function saudacaoNoivos(f) {
  return [f.nome1, f.nome2].filter((s) => s && s.trim()).map((s) => s.trim().split(" ")[0]).join(" e ");
}

function notaVinho(vinho) {
  if (!vinho) return null;
  const m = /descontar\s+(\d+(?:,\d+)?\s*€)/i.exec(vinho);
  if (!m) return null;
  return "Nota: no dia seguinte, fazemos o acerto do vinho (descontar " + m[1].replace(/ /g, "") + " por garrafa de vinho consumida).";
}

/** 85 -> "85€"; 8445.5 -> "8.445,50€" (como no email de referência). */
export function eur(v) { return (v.inteiro ? v.numero() : v.formatar(2, 2, true)) + "€"; }

function contemEmail(lista, email) { return lista.some((s) => s.trim().toLowerCase() === email.trim().toLowerCase()); }

function esc(s) { return (s || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;"); }

function par(h, texto, html) { h.push("<p style=\"margin:0\"><span style=\"" + ESTILO + "\">" + (html ? texto : esc(texto)) + "</span></p>\r\n"); }
function titulo(h, t) { h.push("<p style=\"margin:0\"><b><span style=\"" + ESTILO + "\">" + esc(t) + "</span></b></p>\r\n"); vazio(h); }
function sub(h, t) { h.push("<p style=\"margin:0\"><u><span style=\"" + ESTILO + "\">" + esc(t) + "</span></u></p>\r\n"); vazio(h); }
function vazio(h) { h.push("<p style=\"margin:0\"><span style=\"" + ESTILO + "\">&nbsp;</span></p>\r\n"); }
