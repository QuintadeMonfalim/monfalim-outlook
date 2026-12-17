// Motor de cálculo determinístico das contas de um casamento — igual ao MotorCalculo.cs / Calendario.cs do programa clássico.
// Não tem preços próprios: usa só o que recebe na entrada (cada valor com a sua fonte).
// Quando falta um dado que possa alterar valores, NÃO assume: acrescenta uma pergunta e o resultado fica não definitivo.

import { Dec } from "./decimal.js";

export const Epoca = { Alta: "alta", Baixa: "baixa" };
export const TipoDia = { Sabado: "sabado", Domingo: "domingo", SemRegra: "semregra" };
export const BaseMinimo = { NaoDefinida: 0, Adultos: 1, PagantesEquivalentes: 2 };
export const Arredondamento = { NaoDefinida: 0, Centimo: 1, EuroParaBaixo: 2 };
export const TratamentoIva = { IvaIncluido: 0, MaisIva: 1 };
export const Liquidacao = { NaoDefinida: 0, Separada: 1, IncluidaNoTotal: 2 };

export const P = {
  PRECO_EMENTA: "PRECO_EMENTA", PRECO_EXTRA: "PRECO_EXTRA", PERCENTAGEM_CRIANCAS: "PERCENTAGEM_CRIANCAS",
  ARREDONDAMENTO: "ARREDONDAMENTO", MINIMO: "MINIMO", BASE_MINIMO: "BASE_MINIMO", PENALIZACAO: "PENALIZACAO",
  PESSOAS_EM_FALTA_FRACAO: "PESSOAS_EM_FALTA_FRACAO", QUANTIDADE: "QUANTIDADE", TAXA_IVA: "TAXA_IVA",
  LIQUIDACAO_EXTRAS: "LIQUIDACAO_EXTRAS", SINAL: "SINAL", PERCENTAGEM_REFORCO: "PERCENTAGEM_REFORCO",
};
export const NOME_STAFF = "Staff extra";

/** Um valor e a indicação de onde veio. */
export function vf(valor, fonte) { return { valor: Dec.de(valor), fonte }; }

// ================================================================== calendário

export function obterEpoca(d) { const m = d.getMonth() + 1; return m >= 5 && m <= 10 ? Epoca.Alta : Epoca.Baixa; }

function maisDias(d, n) { return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n); }
function mesmoDia(a, b) { return a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate(); }

/** Algoritmo gregoriano anónimo (Meeus/Jones/Butcher). */
export function domingoDePascoa(ano) {
  const a = ano % 19, b = Math.floor(ano / 100), c = ano % 100, d = Math.floor(b / 4), e = b % 4;
  const f = Math.floor((b + 8) / 25), g = Math.floor((b - f + 1) / 3), h = (19 * a + b - d - g + 15) % 30;
  const i = Math.floor(c / 4), k = c % 4, l = (32 + 2 * e + 2 * i - h - k) % 7, m = Math.floor((a + 11 * h + 22 * l) / 451);
  const mes = Math.floor((h + l - 7 * m + 114) / 31), dia = ((h + l - 7 * m + 114) % 31) + 1;
  return new Date(ano, mes - 1, dia);
}

/** Feriados obrigatórios em Portugal (fixos e móveis; Código do Trabalho, art. 234.º). */
export function feriadosNacionais(ano) {
  const p = domingoDePascoa(ano);
  return [new Date(ano, 0, 1), maisDias(p, -2), p, new Date(ano, 3, 25), new Date(ano, 4, 1), maisDias(p, 60),
    new Date(ano, 5, 10), new Date(ano, 7, 15), new Date(ano, 9, 5), new Date(ano, 10, 1), new Date(ano, 11, 1),
    new Date(ano, 11, 8), new Date(ano, 11, 25)];
}

export function eFeriado(d, extra) {
  return (extra || []).some((f) => mesmoDia(f, d)) || feriadosNacionais(d.getFullYear()).some((f) => mesmoDia(f, d));
}

/**
 * Sábado -> Sábado; Domingo -> Domingo. Em época alta: 6.ª feira feriado e domingo antes de 2.ª feira feriado contam como Sábado.
 * Restantes dias -> SemRegra (o funcionário tem de decidir).
 */
export function obterTipoDia(d, extra) {
  const ep = obterEpoca(d), dia = d.getDay();
  if (dia === 6) return TipoDia.Sabado;
  if (dia === 0) return ep === Epoca.Alta && eFeriado(maisDias(d, 1), extra) ? TipoDia.Sabado : TipoDia.Domingo;
  if (dia === 5 && ep === Epoca.Alta && eFeriado(d, extra)) return TipoDia.Sabado;
  return TipoDia.SemRegra;
}

export function nomeEpoca(e) { return e === Epoca.Alta ? "época alta" : "época baixa"; }
export function nomeTipoDia(t) { return t === TipoDia.Sabado ? "sábado" : t === TipoDia.Domingo ? "domingo" : "dia sem regra"; }

/** Coluna de preço das ementas: "sabado_alta" ou "domingo_ou_baixa" (null = dia sem regra). */
export function colunaPreco(epoca, dia) {
  if (dia === TipoDia.SemRegra) return null;
  return epoca === Epoca.Alta && dia === TipoDia.Sabado ? "sabado_alta" : "domingo_ou_baixa";
}

// ================================================================== entrada

export function novaEntrada() {
  return {
    dataEvento: null, ementa: null, precoEmenta: null, extrasPorPessoa: [],
    adultos: 0, criancas50: 0, criancasGratis: 0, percentagemCriancas: null,
    minimoAdultos: null, penalizacaoPorPessoaEmFalta: null, baseMinimo: BaseMinimo.NaoDefinida, pessoasEmFaltaManual: null,
    arredondamento: Arredondamento.NaoDefinida,
    sinal: null, percentagemReforco: null, momentoRestante: null,
    extrasIndividuais: [], liquidacaoExtras: Liquidacao.NaoDefinida,
    staffExtra: 0, precoStaffExtra: null, quartos: null,
  };
}

/** { nome, quantidade (int|null), precoUnitario (vf|null), iva, taxaIva (vf|null) } */
export function extraIndividual(nome, quantidade, precoUnitario, iva, taxaIva) { return { nome, quantidade, precoUnitario, iva, taxaIva }; }

/** Quartos: valor = quartos × (1.ª noite + noites adicionais) + camas extra × noites. null se faltar algum preço. */
export function totalQuartos(q) {
  if (!q.precoPrimeiraNoite || (q.camasExtra > 0 && !q.precoCamaExtra) || (q.noites > 1 && !q.precoNoiteAdicional)) return null;
  let t = q.precoPrimeiraNoite.valor.vezes(q.numero);
  if (q.noites > 1) t = t.mais(q.precoNoiteAdicional.valor.vezes(q.numero * (q.noites - 1)));
  if (q.camasExtra > 0) t = t.mais(q.precoCamaExtra.valor.vezes(q.camasExtra * q.noites));
  return t;
}

// ================================================================== cálculo

export function calcular(e) {
  const Z = Dec.de(0);
  const r = {
    pagantesEquivalentes: Z, precoPorPessoa: Z, refeicoes: Z, pessoasEmFalta: Z, penalizacao: Z, totalServico: Z,
    reforco: Z, sinal: Z, restante: Z, extrasSemIva: Z, extrasIva: Z, extrasComIva: Z, extrasSeparados: Z,
    totalEvento: Z, staff: Z, quartos: Z, pagarNoDia: Z, linhas: [], perguntas: [], avisos: [],
    get definitivo() { return this.perguntas.length === 0; },
    temPergunta(c) { return this.perguntas.some((p) => p.codigo === c); },
  };

  pagantes(e, r);
  precoPorPessoa(e, r);
  r.refeicoes = arredondar(r.pagantesEquivalentes.vezes(r.precoPorPessoa), "Refeições", e, r);
  linha(r, "Refeições", r.pagantesEquivalentes.numero() + " pagantes × " + r.precoPorPessoa.euros(), r.refeicoes, "Cálculo", "IVA incluído");
  penalizacao(e, r);
  staff(e, r);
  extrasIndividuais(e, r);
  pagamentos(e, r);
  return r;
}

function pagantes(e, r) {
  if (e.adultos < 0 || e.criancas50 < 0 || e.criancasGratis < 0) r.avisos.push("Há números de convidados negativos. Verificar a ficha.");
  let fracao = Dec.de(0), fonteCriancas = "";
  if (e.criancas50 > 0) {
    if (!e.percentagemCriancas) perguntar(r, P.PERCENTAGEM_CRIANCAS, "Que percentagem pagam as crianças dos 4 aos 9 anos?");
    else { fracao = e.percentagemCriancas.valor.divide(100); fonteCriancas = "; % crianças: " + e.percentagemCriancas.fonte; }
  }
  r.pagantesEquivalentes = Dec.de(e.adultos).mais(fracao.vezes(e.criancas50));
  const pct = e.percentagemCriancas ? e.percentagemCriancas.valor.numero() : "?";
  linha(r, "Pagantes equivalentes", e.adultos + " adultos + " + e.criancas50 + " crianças × " + pct + "% (" + e.criancasGratis + " crianças gratuitas não pagam)",
    r.pagantesEquivalentes, "Ficha do evento" + fonteCriancas, null);
  if (!r.pagantesEquivalentes.inteiro) r.avisos.push("O número de pagantes não é inteiro (" + r.pagantesEquivalentes.numero() + ").");
}

function precoPorPessoa(e, r) {
  let total = Dec.de(0);
  if (!e.precoEmenta) perguntar(r, P.PRECO_EMENTA, "Qual é o preço por pessoa da ementa " + e.ementa + " (IVA incluído)?");
  else { total = total.mais(e.precoEmenta.valor); linha(r, "Ementa " + e.ementa, "por pessoa", e.precoEmenta.valor, e.precoEmenta.fonte, "IVA incluído"); }
  for (const x of e.extrasPorPessoa) {
    if (!x.precoIvaIncluido) { perguntar(r, P.PRECO_EXTRA + ":" + x.nome, "Qual é o preço por pessoa de \"" + x.nome + "\" (IVA incluído)?"); continue; }
    total = total.mais(x.precoIvaIncluido.valor);
    linha(r, x.nome, "por pessoa", x.precoIvaIncluido.valor, x.precoIvaIncluido.fonte, "IVA incluído");
  }
  r.precoPorPessoa = total;
  linha(r, "Preço por pessoa", "ementa + extras por pessoa", total, "Cálculo", "IVA incluído");
}

function penalizacao(e, r) {
  if (!e.minimoAdultos) { perguntar(r, P.MINIMO, "Qual é o mínimo de adultos aplicável a este evento?"); return; }
  const minimo = e.minimoAdultos.valor;
  const faltaAdultos = Dec.max(0, minimo.menos(e.adultos));
  const faltaPagantes = Dec.max(0, minimo.menos(r.pagantesEquivalentes));
  let falta, base;
  if (faltaAdultos.igual(faltaPagantes)) { falta = faltaAdultos; base = "adultos"; }   // a base não altera o resultado
  else if (e.baseMinimo === BaseMinimo.Adultos) { falta = faltaAdultos; base = "adultos"; }
  else if (e.baseMinimo === BaseMinimo.PagantesEquivalentes) { falta = faltaPagantes; base = "pagantes equivalentes"; }
  else {
    perguntar(r, P.BASE_MINIMO, "O mínimo de " + minimo.numero() + " conta adultos (" + e.adultos + " → faltam " + faltaAdultos.numero() +
      ") ou pagantes equivalentes (" + r.pagantesEquivalentes.numero() + " → faltam " + faltaPagantes.numero() + ")?");
    falta = faltaAdultos;   // provisório: o texto dos documentos diz "adultos"
    base = "adultos (provisório: o documento diz \"adultos\")";
  }
  r.pessoasEmFalta = falta;
  if (falta.zero) { linha(r, "Mínimo de convidados", "mínimo " + minimo.numero() + ", sem pessoas em falta", Dec.de(0), e.minimoAdultos.fonte, null); return; }

  if (!falta.inteiro && e.pessoasEmFaltaManual) {
    base += " (" + falta.numero() + ", contado como " + e.pessoasEmFaltaManual.numero() + " pelo funcionário)";
    falta = e.pessoasEmFaltaManual;
    r.pessoasEmFalta = falta;
  }
  if (!falta.inteiro) perguntar(r, P.PESSOAS_EM_FALTA_FRACAO, "Faltam " + falta.numero() + " pessoas para o mínimo (número não inteiro). Como contar?");
  if (!e.penalizacaoPorPessoaEmFalta) { perguntar(r, P.PENALIZACAO, "Qual é o valor a pagar por cada pessoa em falta (IVA incluído)?"); return; }

  r.penalizacao = arredondar(falta.vezes(e.penalizacaoPorPessoaEmFalta.valor), "Penalização", e, r);
  linha(r, "Pessoas em falta", "mínimo " + minimo.numero() + " − " + base + " = " + falta.numero(), falta, e.minimoAdultos.fonte, null);
  linha(r, "Penalização por mínimo", falta.numero() + " × " + e.penalizacaoPorPessoaEmFalta.valor.euros(), r.penalizacao, e.penalizacaoPorPessoaEmFalta.fonte, "IVA incluído");
}

function staff(e, r) {
  if (e.staffExtra <= 0) return;
  if (!e.precoStaffExtra) { perguntar(r, P.PRECO_EXTRA + ":" + NOME_STAFF, "Qual é o preço de cada profissional extra (IVA incluído)?"); return; }
  r.staff = e.precoStaffExtra.valor.vezes(e.staffExtra);
  linha(r, NOME_STAFF, e.staffExtra + " × " + e.precoStaffExtra.valor.euros(), r.staff, e.precoStaffExtra.fonte, "IVA incluído");
}

function extrasIndividuais(e, r) {
  let semIva = Dec.de(0), iva = Dec.de(0), jaComIva = Dec.de(0);
  for (const x of e.extrasIndividuais) {
    let ok = true;
    if (x.quantidade == null) { perguntar(r, P.QUANTIDADE + ":" + x.nome, "Qual é a quantidade de \"" + x.nome + "\"?"); ok = false; }
    if (!x.precoUnitario) { perguntar(r, P.PRECO_EXTRA + ":" + x.nome, "Qual é o preço unitário de \"" + x.nome + "\"?"); ok = false; }
    if (x.iva === TratamentoIva.MaisIva && !x.taxaIva) { perguntar(r, P.TAXA_IVA + ":" + x.nome, "Qual é a taxa de IVA de \"" + x.nome + "\" (o documento diz só \"+ IVA\")?"); ok = false; }
    if (!ok) continue;

    const subtotal = x.precoUnitario.valor.vezes(x.quantidade);
    const formula = x.quantidade + " × " + x.precoUnitario.valor.euros();
    if (x.iva === TratamentoIva.MaisIva) {
      const ivaLinha = subtotal.vezes(x.taxaIva.valor).divide(100).aoCentimo();
      semIva = semIva.mais(subtotal);
      iva = iva.mais(ivaLinha);
      linha(r, x.nome, formula + " = " + subtotal.euros() + " + IVA " + x.taxaIva.valor.numero() + "% (" + ivaLinha.euros() + ") = " + subtotal.mais(ivaLinha).euros(),
        subtotal.mais(ivaLinha), x.precoUnitario.fonte + "; IVA: " + x.taxaIva.fonte, "sem IVA + IVA " + x.taxaIva.valor.numero() + "%");
    } else {
      jaComIva = jaComIva.mais(subtotal);
      linha(r, x.nome, formula, subtotal, x.precoUnitario.fonte, "IVA incluído");
    }
  }
  r.extrasSemIva = semIva;
  r.extrasIva = iva;
  r.extrasComIva = semIva.mais(iva).mais(jaComIva);
  if (e.extrasIndividuais.length > 0)
    linha(r, "Extras individuais (total)", semIva.euros() + " sem IVA + " + iva.euros() + " IVA + " + jaComIva.euros() + " já com IVA", r.extrasComIva, "Cálculo", "IVA incluído");
}

function pagamentos(e, r) {
  r.totalServico = r.refeicoes.mais(r.penalizacao).mais(r.staff);
  let liq = e.liquidacaoExtras;
  if (e.extrasIndividuais.length > 0 && liq === Liquidacao.NaoDefinida) {
    perguntar(r, P.LIQUIDACAO_EXTRAS, "Os extras individuais são pagos à parte ou entram no total (e nos pagamentos de 50%)?");
    liq = Liquidacao.Separada;   // provisório, para mostrar valores
  }
  if (liq === Liquidacao.IncluidaNoTotal) { r.totalServico = r.totalServico.mais(r.extrasComIva); r.extrasSeparados = Dec.de(0); }
  else r.extrasSeparados = r.extrasComIva;
  linha(r, "Total do serviço", (r.staff.maior(0) ? "refeições + penalização + staff extra" : "refeições + penalização") + (liq === Liquidacao.IncluidaNoTotal ? " + extras" : ""),
    r.totalServico, "Cálculo", "IVA incluído");

  if (!e.percentagemReforco) perguntar(r, P.PERCENTAGEM_REFORCO, "Qual é a percentagem do reforço de sinal?");
  else {
    r.reforco = arredondar(r.totalServico.vezes(e.percentagemReforco.valor).divide(100), "Reforço", e, r);
    linha(r, "Reforço (" + e.percentagemReforco.valor.numero() + "%)", r.totalServico.euros() + " × " + e.percentagemReforco.valor.numero() + "%",
      r.reforco, e.percentagemReforco.fonte, "IVA incluído");
  }

  if (!e.sinal) perguntar(r, P.SINAL, "Qual foi o sinal pago nesta reserva?");
  else { r.sinal = e.sinal.valor; linha(r, "Sinal já pago", "", r.sinal, e.sinal.fonte, null); }

  r.restante = r.totalServico.menos(r.reforco).menos(r.sinal);
  const quando = e.momentoRestante ? " (" + e.momentoRestante + ")" : "";
  linha(r, "Restante" + quando, r.totalServico.euros() + " − " + r.reforco.euros() + " − " + r.sinal.euros(), r.restante, "Cálculo", "IVA incluído");
  if (!e.momentoRestante) r.avisos.push("Não está indicado quando se paga o restante (no dia ou na véspera).");
  if (r.restante.menor(0)) r.avisos.push("O restante é negativo: os pagamentos já excedem o total. Verificar.");

  // Quartos pagos pelos noivos: acrescem ao valor a pagar no dia (não entram nos 50%).
  if (e.quartos && e.quartos.numero > 0) {
    const q = totalQuartos(e.quartos);
    if (q == null) perguntar(r, P.PRECO_EXTRA + ":Quartos", "Falta o preço dos quartos (quarto, noite adicional ou cama extra).");
    else if (e.quartos.pagosPelosNoivos) {
      r.quartos = q;
      linha(r, "Quartos (pagos pelos noivos, no dia)", e.quartos.numero + " quarto(s), " + e.quartos.camasExtra + " cama(s) extra, " + e.quartos.noites + " noite(s)",
        r.quartos, e.quartos.precoPrimeiraNoite.fonte, null);
    }
  }
  r.pagarNoDia = r.restante.mais(r.quartos);
  r.totalEvento = r.totalServico.mais(r.extrasSeparados).mais(r.quartos);
  linha(r, "Total do evento", r.extrasSeparados.maior(0) ? "total do serviço + extras pagos à parte" : "total do serviço", r.totalEvento, "Cálculo", "IVA incluído");
}

function arredondar(exato, oQue, e, r) {
  switch (e.arredondamento) {
    case Arredondamento.Centimo: return exato.aoCentimo();
    case Arredondamento.EuroParaBaixo: {
      const v = exato.piso();
      if (!v.igual(exato))
        r.avisos.push(oQue + ": " + exato.aoCentimo().euros() + " arredondado para " + v.euros() + " (euro para baixo, menos " + exato.menos(v).aoCentimo().euros() + ").");
      return v;
    }
    default:
      if (exato.inteiro) return exato;
      perguntar(r, P.ARREDONDAMENTO, oQue + " dá " + exato.aoCentimo().euros() + " (com cêntimos). Arredondar ao cêntimo ou ao euro para baixo?");
      return exato.aoCentimo();   // provisório
  }
}

function perguntar(r, codigo, texto) { if (!r.temPergunta(codigo)) r.perguntas.push({ codigo, texto }); }

function linha(r, descricao, formula, valor, fonte, fiscal) { r.linhas.push({ descricao, formula, valor, fonte, fiscal }); }
