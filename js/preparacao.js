// Junta a ficha do evento, as regras lidas da pasta e as respostas do funcionário, e prepara a entrada do motor de cálculo
// — igual ao Preparacao.cs do programa clássico.
// Regra de ouro: quando não sabe um valor, PERGUNTA (com o valor da tabela pré-preenchido, se existir).

import { Dec, lerDecimal } from "./decimal.js";
import { normalizar, lerSimNao, lerData, ddmmaaaa } from "./texto.js";
import { Iva, novaRegra, fonte } from "./catalogo.js";
import {
  calcular, novaEntrada, extraIndividual, vf, obterEpoca, obterTipoDia, colunaPreco, nomeEpoca, nomeTipoDia,
  Epoca, TipoDia, BaseMinimo, Arredondamento, TratamentoIva, Liquidacao, P, NOME_STAFF,
} from "./calculo.js";

export const TipoQuestao = { SimNao: "simnao", Numero: "numero", Texto: "texto", Opcao: "opcao" };

export const Q = {
  RESERVA_DIFERENTE: "RESERVA_DIFERENTE", SINAL: "SINAL", TIPO_DIA: "TIPO_DIA", CEIA: "CONFIRMAR_CEIA",
  TAXA_IVA: "TAXA_IVA_EXTRAS", HORAS_EXTRA: "HORAS_EXTRA", CRIANCAS_EXTRAS: "CRIANCAS_EXTRAS",
  PESSOAS_EM_FALTA: "PESSOAS_EM_FALTA", MOMENTO: "PRECO:momento_restante", CIVIL: "FICHA:civil",
  N_QUARTOS: "QUARTOS:numero", CAMAS: "QUARTOS:camas", NOITES: "QUARTOS:noites", PAGA_QUARTOS: "QUARTOS:quem_paga",
};

export const NOMES = {
  MARCADORES: "Pratos marcadores", ALMOFADAS: "Almofadas nas cadeiras", FOGO: "Fogo preso", SPARKLES: "Sparkles",
  CIVIL: "Cerimónia civil", PRESUNTO: "Presunto cortado à vista", BALOICO: "Baloiço de flores", CANDY: "Candy bar",
};

export function questao(codigo, tipo, texto) {
  return { codigo, tipo, texto, ajuda: null, sugestao: null, minimo: 0, maximo: null, opcional: false, opcoes: [],
    opcao(v, t) { this.opcoes.push([v, t]); return this; } };
}

/** Preços que não estão nos documentos de regras mas estão no modelo do email das contas (monfalim.ini). */
export function acrescentarPrecosDoModelo(c, cfg) {
  if (!c || !cfg) return;
  if (cfg.precoPresunto && c.todas("presunto").length === 0)
    c.regras.push(novaRegra({ chave: "presunto", descricao: NOMES.PRESUNTO, valor: cfg.precoPresunto, iva: Iva.MaisIva,
      ficheiro: "monfalim.ini", local: "preço do modelo do email das contas", textoOriginal: "PrecoPresunto=" + cfg.precoPresunto }));
}

/** f = ficha, c = catálogo, r = respostas { codigo: valor }. Devolve o resultado da preparação. */
export function preparar(f, c, r, feriadosExtra) {
  r = r || {};
  const p = { ficha: f, catalogo: c, entrada: novaEntrada(), calculo: null, questoes: [], consultadas: [], bloqueios: [], avisos: [], observacoes: [], regrasUsadas: [],
    get concluido() { return this.bloqueios.length === 0 && this.questoes.length === 0 && this.calculo != null && this.calculo.definitivo; } };
  const e = p.entrada;
  const x = { f, c, r, p, reservaDiferente: false };

  // 1. Documentos de regras: leitura duvidosa = não calcula
  for (const prob of c.problemas) p.bloqueios.push("Leitura duvidosa dos documentos de regras — " + prob);

  // 2. Tipo de evento
  let casamento = f.eCasamento;
  if (casamento == null) casamento = simNao(x, "FICHA:casamento", "Este evento é um casamento?", f.tipoEventoTexto);
  if (casamento === false) p.bloqueios.push("Esta versão só faz contas de casamentos. A ficha diz: \"" + f.tipoEventoTexto + "\".");

  // 3. O calendário do programa tem de coincidir com o que os documentos dizem
  verificarRegra(x, "epoca_alta", "maio-outubro", "Época alta");
  verificarRegra(x, "regra_feriados", "so em epoca alta", "Regra dos feriados (6.ª feira / domingo antes de feriado)");

  // 4. Data e tipo de dia
  let data = f.data;
  if (!data) {
    const d = resposta(x, "FICHA:data", TipoQuestao.Texto, "Qual é a data do evento (dd/mm/aaaa)?", null, "Não encontrei a data na ficha.");
    const dd = d != null ? lerDataDMA(d) : null;
    if (dd) data = dd;
    else if (d != null) delete x.r["FICHA:data"];
  }
  if (!data) return p;
  e.dataEvento = data;
  const epoca = obterEpoca(data);
  let dia = obterTipoDia(data, feriadosExtra);
  if (dia === TipoDia.SemRegra) {
    const td = resposta(x, Q.TIPO_DIA, TipoQuestao.Opcao,
      ddmmaaaa(data) + " não é sábado nem domingo e os documentos não têm regra para este dia. Para preços e mínimos, conta como:",
      null, null, "sabado", "Sábado", "domingo", "Domingo");
    if (td == null) return p;
    dia = td === "sabado" ? TipoDia.Sabado : TipoDia.Domingo;
  }

  // 5. Convidados
  e.adultos = inteiro(x, f.adultos, "FICHA:adultos", "Quantos adultos (incluindo os noivos)?");
  e.criancas50 = inteiro(x, f.criancas50, "FICHA:criancas50", "Quantas crianças dos 4 aos 9 anos?");
  e.criancasGratis = inteiro(x, f.criancasGratis, "FICHA:criancas0", "Quantas crianças até aos 3 anos?");

  // 6. Preço especial da reserva?
  const dif = resposta(x, Q.RESERVA_DIFERENTE, TipoQuestao.SimNao, "Esta reserva tem preço diferente da tabela?", "nao",
    "Ex.: reservas antigas com preços de anos anteriores, ou condições combinadas. Se responder Sim, cada preço aparece com o valor da tabela e pode corrigi-lo.");
  if (dif == null) return p;
  x.reservaDiferente = dif === "sim";

  // 7. Ementa
  let ementa = f.ementa;
  if (!ementa) {
    const q = questao("FICHA:ementa", TipoQuestao.Opcao, "Que ementa foi escolhida?");
    for (const em of c.ementas) q.opcao(em.nome, em.nome);
    ementa = perguntarQ(x, q);
    if (ementa == null) return p;
  }
  e.ementa = ementa;
  const coluna = colunaPreco(epoca, dia);
  const chaveEmenta = "ementa:" + normalizar(ementa) + ":" + coluna;
  const nomeColuna = coluna === "sabado_alta" ? "sábado em época alta" : "domingo em época alta / época baixa";
  if (c.obter(chaveEmenta) == null && !c.emConflito(chaveEmenta)) p.avisos.push("A ementa \"" + ementa + "\" não foi encontrada nos documentos de preços.");
  e.precoEmenta = valor(x, "ementa", "Preço por pessoa da ementa " + ementa + " (" + nomeColuna + "), IVA incluído", chaveEmenta);

  // 8. Crianças
  if (e.criancas50 > 0) {
    e.percentagemCriancas = valor(x, "criancas_pct", "Percentagem paga pelas crianças dos 4 aos 9 anos", "criancas_pct");
    const ext = c.obter("criancas_aplica_extras");
    if (!ext) {
      const s = simNao(x, Q.CRIANCAS_EXTRAS, "O desconto das crianças aplica-se também aos extras por pessoa (ceia, etc.)?", "Os documentos não o dizem.");
      if (s === false) p.bloqueios.push("Esta versão só calcula com o desconto das crianças aplicado também aos extras por pessoa.");
    } else usar(p, ext);
  }

  // 9. Extras por pessoa: ceia, tira-gosto, candy bar
  extrasPorPessoa(x, e, ementa);

  // 10. Mínimo de convidados
  const chaveMin = "minimo:" + (dia === TipoDia.Sabado ? "sabado" : "domingo") + "_" + (epoca === Epoca.Alta ? "alta" : "baixa");
  e.minimoAdultos = valor(x, "minimo", "Mínimo de adultos (" + nomeTipoDia(dia) + ", " + nomeEpoca(epoca) + ")", chaveMin);
  e.penalizacaoPorPessoaEmFalta = valor(x, "penalizacao", "Valor a pagar por cada adulto em falta (IVA incluído)", "penalizacao_falta");

  // 11. Pagamentos
  e.sinal = sinal(x);
  e.percentagemReforco = valor(x, "reforco_pct", "Percentagem do reforço de sinal", "reforco_pct");
  e.momentoRestante = momento(x);

  // 12. Extras individuais
  extrasIndividuais(x, e);

  // 13. Respostas a perguntas do motor (antes, uma passagem sem essas respostas descobre todas as perguntas do motor,
  //     para o ecrã as continuar a mostrar depois de respondidas).
  for (const pm of calcular(e).perguntas) consultar(p, converter(x, pm));
  aplicarRespostasDoMotor(x, e);

  // 14. Calcular e juntar as perguntas do motor
  p.calculo = calcular(e);
  for (const pm of p.calculo.perguntas) adicionar(p, converter(x, pm));

  observacoes(x);
  return p;
}

function lerDataDMA(s) {
  const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(s.trim());
  return m ? lerData(s.trim()) : null;
}

function usar(p, r) { if (!p.regrasUsadas.includes(r)) p.regrasUsadas.push(r); }

// ================================================================== extras

function extrasPorPessoa(x, e, ementa) {
  const em = x.c.obterEmenta(ementa);

  // Ceia
  const ceia = x.f.ceiaTexto;
  if (ceia && lerSimNao(ceia) !== false) {
    if (em && em.seccoes.includes("CEIA")) x.p.observacoes.push("A ceia está incluída na ementa " + ementa + " (não é cobrada à parte).");
    else {
      const itens = procurarExtras(x.c, "ceia", ceia);
      if (itens.length === 0) x.p.bloqueios.push("Não percebi a ceia escolhida na ficha: \"" + ceia + "\". Corrija a ficha e volte a carregar no botão.");
      else {
        const ok = simNao(x, Q.CEIA, "Na ficha, a ceia diz \"" + ceia + "\". Percebi: " + itens.map((r) => r.descricao).join(" + ") + ". Está certo?", null, "sim");
        if (ok === false) x.p.bloqueios.push("Corrija a linha \"Ceia\" na ficha e volte a carregar no botão.");
        for (const r of itens)
          e.extrasPorPessoa.push({ nome: r.descricao, precoIvaIncluido: valor(x, "extra:" + r.descricao, "Preço por pessoa de \"" + r.descricao + "\" (IVA incluído)", r.chave) });
      }
    }
  }

  // Tira-gosto
  let tira = x.f.tiraGosto;
  if (tira == null) tira = simNao(x, "FICHA:tiragosto", "Na ficha, o tira-gosto é Sim?", x.f.tiraGostoTexto);
  if (tira === true) {
    if (em && em.seccoes.includes("TIRA-GOSTO")) x.p.observacoes.push("O tira-gosto está incluído na ementa " + ementa + ".");
    else {
      const itens = procurarExtras(x.c, "tira gosto", null);
      if (itens.length === 0)
        e.extrasPorPessoa.push({ nome: "Tira-gosto", precoIvaIncluido: valor(x, "extra:Tira-gosto", "Preço por pessoa do tira-gosto (IVA incluído)", null) });
      for (const r of itens)
        e.extrasPorPessoa.push({ nome: r.descricao, precoIvaIncluido: valor(x, "extra:" + r.descricao, "Preço por pessoa de \"" + r.descricao + "\" (IVA incluído)", r.chave) });
    }
  }

  // Candy bar
  if (simNaoFicha(x, x.f.candyBar, "candybar", "Candy bar") === true) {
    const r = x.c.obter("candy_bar");
    if (r && r.porPessoa && r.iva === Iva.Incluido)
      e.extrasPorPessoa.push({ nome: NOMES.CANDY, precoIvaIncluido: valor(x, "extra:Candy bar", "Preço por pessoa do candy bar (IVA incluído)", "candy_bar") });
    else e.extrasIndividuais.push(individual(x, NOMES.CANDY, null, "candy_bar"));
  }
}

/** Extras por pessoa da categoria indicada (ex.: "ceia") cujo nome aparece no texto da ficha. */
function procurarExtras(c, categoria, textoFicha) {
  const t = normalizar(textoFicha);
  return c.regras.filter((x) => x.chave && x.chave.startsWith("extra_pp:") && normalizar(x.texto) === categoria &&
    (textoFicha == null || t.includes(palavraChave(x.descricao))));
}

/** "Pregos no pão" -> "prego"; "Caldo verde e broa" -> "caldo". */
function palavraChave(nome) {
  const n = normalizar(nome), esp = n.indexOf(" ");
  let p = esp > 0 ? n.slice(0, esp) : n;
  if (p.length > 4 && p.endsWith("s")) p = p.slice(0, -1);
  return p;
}

function extrasIndividuais(x, e) {
  const f = x.f;
  if (simNaoFicha(x, f.pratosMarcadores, "marcadores", "Pratos marcadores") === true) e.extrasIndividuais.push(individual(x, NOMES.MARCADORES, null, "pratos_marcadores"));
  if (simNaoFicha(x, f.almofadas, "almofadas", "Almofada nas cadeiras") === true) e.extrasIndividuais.push(individual(x, NOMES.ALMOFADAS, null, "almofadas"));
  if (simNaoFicha(x, f.fogoPreso, "fogopreso", "Fogo preso") === true) e.extrasIndividuais.push(individual(x, NOMES.FOGO, 1, "fogo_preso"));
  if (simNaoFicha(x, f.sparkles, "sparkles", "Sparkles") === true) e.extrasIndividuais.push(individual(x, NOMES.SPARKLES, null, "sparkles"));
  if (simNaoFicha(x, f.baloico, "baloico", "Baloiço de flores") === true) e.extrasIndividuais.push(individual(x, NOMES.BALOICO, 1, "baloico"));

  // Cerimónia civil na Quinta (a ficha diz "Casamento Religioso / Casamento Civil"; apaga-se o que não interessa)
  const civilFicha = f.cerimoniaCivil === true ? "sim" : f.cerimoniaCivil === false ? "nao" : null;
  const civil = simNao(x, Q.CIVIL, "Há cerimónia civil na Quinta?",
    "A ficha diz: \"" + (f.tipoEventoTexto ?? "?") + "\"" + (civilFicha == null ? " (não percebi)." : "."), civilFicha);
  if (civil === true) e.extrasIndividuais.push(individual(x, NOMES.CIVIL, 1, "civil"));

  if (simNaoFicha(x, f.presunto, "presunto", "Presunto (extra)") === true) e.extrasIndividuais.push(individual(x, NOMES.PRESUNTO, 1, "presunto"));

  // Profissionais (staff) acima dos incluídos: no preço por pessoa e no TOTAL (como no modelo das contas)
  if (f.refeicoesStaff != null) {
    const incl = x.c.obter("profissionais_incluidos");
    if (incl && incl.valor) {
      usar(x.p, incl);
      const extra = f.refeicoesStaff - incl.valor.int;
      if (extra > 0) {
        e.staffExtra = extra;
        e.precoStaffExtra = valor(x, "extra:" + NOME_STAFF, "Preço de cada profissional extra (IVA incluído)", "profissional_extra");
      }
    } else x.p.avisos.push("Não encontrei nos documentos quantas refeições de profissionais estão incluídas.");
  } else x.p.avisos.push("Não encontrei na ficha o n.º de refeições de staff.");

  // Hora extra
  if (simNaoFicha(x, f.horaExtra, "horaextra", "Hora extra") === true) {
    const h = resposta(x, Q.HORAS_EXTRA, TipoQuestao.Numero, "Quantas horas extra?", null, "A ficha diz: \"" + f.horaExtraTexto + "\"");
    const n = h != null ? lerDecimal(h) : null;
    e.extrasIndividuais.push(individual(x, "Horas extra", n ? n.int : null, "hora_extra"));
  }

  // Quartos de convidados: valor pelas regras (1.ª noite, noite adicional, cama extra)
  let nq = f.quartosConvidados;
  if (nq == null && f.quartosTexto) {
    const s = resposta(x, Q.N_QUARTOS, TipoQuestao.Numero, "Quantos quartos para convidados?", null, "A ficha diz: \"" + f.quartosTexto + "\"");
    const d = s != null ? lerDecimal(s) : null;
    if (d) nq = d.int;
  }
  if (nq != null && nq > 0) {
    const q = { numero: nq, camasExtra: 0, noites: 1, precoPrimeiraNoite: null, precoNoiteAdicional: null, precoCamaExtra: null, pagosPelosNoivos: false };
    const ajudaFicha = "A ficha diz: \"" + (f.quartosTexto || "") + "\"";
    if (f.camasExtra != null) q.camasExtra = f.camasExtra;
    else {
      const s = resposta(x, Q.CAMAS, TipoQuestao.Numero, "Quantas camas extra nos quartos?", null, ajudaFicha + " (0 se não houver).");
      const d = s != null ? lerDecimal(s) : null;
      if (d) q.camasExtra = d.int;
    }
    const sn = resposta(x, Q.NOITES, TipoQuestao.Numero, "Quantas noites?", "1", "Normalmente 1 (a noite do casamento).");
    const dn = sn != null ? lerDecimal(sn) : null;
    if (dn && !dn.menor(1)) q.noites = dn.int;
    const quem = resposta(x, Q.PAGA_QUARTOS, TipoQuestao.Opcao, "Quem paga os quartos?",
      f.quartosPagosPelosNoivos === true ? "noivos" : f.quartosPagosPelosNoivos === false ? "convidados" : null,
      f.quartosPagosPelosNoivos != null ? "Percebi pela ficha." : "Não percebi pela ficha.",
      "noivos", "Os noivos (acresce ao valor a pagar no dia)", "convidados", "Os convidados (pagam na entrega da chave)");
    q.pagosPelosNoivos = quem === "noivos";
    q.precoPrimeiraNoite = valor(x, "quarto_noite", "Preço de cada quarto (1.ª noite)", "quarto_noite");
    if (q.camasExtra > 0) q.precoCamaExtra = valor(x, "cama_extra", "Preço de cada cama extra (por noite)", "cama_extra");
    if (q.noites > 1) q.precoNoiteAdicional = valor(x, "quarto_noite_adicional", "Preço de cada noite adicional (por quarto)", "quarto_noite_adicional");
    if (quem != null) e.quartos = q;
  }
}

function individual(x, nome, quantidade, chave) {
  const r = x.c.obter(chave);
  let desc = "Preço unitário de \"" + nome + "\"";
  if (r && r.iva === Iva.MaisIva) desc += " (sem IVA)";
  else if (r && r.iva === Iva.Incluido) desc += " (IVA incluído)";
  const preco = valor(x, "extra:" + nome, desc, chave);
  const iva = r && r.iva === Iva.MaisIva ? TratamentoIva.MaisIva : TratamentoIva.IvaIncluido;
  const taxa = iva === TratamentoIva.MaisIva && r.taxaIva ? vf(r.taxaIva, fonte(r)) : null;
  return extraIndividual(nome, quantidade, preco, iva, taxa);
}

// ================================================================== pagamentos

function sinal(x) {
  const r = x.c.obter("sinal");
  if (r) usar(x.p, r);
  const q = questao(Q.SINAL, TipoQuestao.Numero, "Qual foi o sinal pago nesta reserva?");
  q.sugestao = r && r.valor ? r.valor.duasCasas() : "2000,00";
  q.ajuda = r ? "Referência atual: " + r.valor.euros() + " — " + fonte(r) : "Não encontrei o sinal nos documentos; 2.000 € é a referência indicada pela Quinta.";
  const s = perguntarQ(x, q);
  const v = s != null ? lerDecimal(s) : null;
  if (!v) return null;
  if (r && r.valor && !v.igual(r.valor)) x.p.avisos.push("Sinal diferente da referência atual: " + v.euros() + " (referência " + r.valor.euros() + ").");
  return vf(v, "Reserva — confirmado pelo funcionário");
}

function momento(x) {
  const r = x.c.obter("momento_restante");
  if (r) usar(x.p, r);
  if (r && !x.reservaDiferente) return r.texto;
  const q = questao(Q.MOMENTO, TipoQuestao.Texto, "Quando se paga o restante (ex.: \"na véspera do evento\", \"no dia do evento\")?");
  if (r) { q.sugestao = r.texto; q.ajuda = "Tabela: " + r.texto + " — " + fonte(r); }
  return perguntarQ(x, q);
}

// ================================================================== respostas do motor

function aplicarRespostasDoMotor(x, e) {
  const a = x.r[P.ARREDONDAMENTO];
  if (a === "centimo") e.arredondamento = Arredondamento.Centimo;
  else if (a === "euro") e.arredondamento = Arredondamento.EuroParaBaixo;
  const b = x.r[P.BASE_MINIMO];
  if (b === "pagantes") e.baseMinimo = BaseMinimo.PagantesEquivalentes;
  else if (b === "adultos") e.baseMinimo = BaseMinimo.Adultos;
  const l = x.r[P.LIQUIDACAO_EXTRAS];
  if (l === "separada") e.liquidacaoExtras = Liquidacao.Separada;
  else if (l === "incluida") e.liquidacaoExtras = Liquidacao.IncluidaNoTotal;

  const pf = x.r[Q.PESSOAS_EM_FALTA];
  const dpf = pf != null ? lerDecimal(pf) : null;
  if (dpf) e.pessoasEmFaltaManual = dpf;

  const taxa = x.r[Q.TAXA_IVA];
  const dt = taxa != null ? lerDecimal(taxa) : null;
  for (const ex of e.extrasIndividuais) {
    if (ex.quantidade == null) {
      const qv = x.r[P.QUANTIDADE + ":" + ex.nome];
      const d = qv != null ? lerDecimal(qv) : null;
      if (d) ex.quantidade = d.int;
    }
    if (ex.iva === TratamentoIva.MaisIva && !ex.taxaIva && dt) ex.taxaIva = vf(dt, "Funcionário (o documento diz só \"+ IVA\")");
  }
}

function converter(x, pm) {
  const cod = pm.codigo;
  if (cod === P.ARREDONDAMENTO)
    return questao(cod, TipoQuestao.Opcao, pm.texto).opcao("centimo", "Ao cêntimo").opcao("euro", "Ao euro, para baixo");
  if (cod === P.BASE_MINIMO)
    return questao(cod, TipoQuestao.Opcao, pm.texto).opcao("pagantes", "Pagantes equivalentes (crianças a 50% contam meio)")
      .opcao("adultos", "Só adultos (como diz o texto dos documentos)");
  if (cod === P.LIQUIDACAO_EXTRAS)
    return questao(cod, TipoQuestao.Opcao, pm.texto).opcao("separada", "Pagos à parte (não entram nos pagamentos de 50%)")
      .opcao("incluida", "Entram no total e nos pagamentos de 50%");
  if (cod === P.PESSOAS_EM_FALTA_FRACAO) return questao(Q.PESSOAS_EM_FALTA, TipoQuestao.Numero, pm.texto + " Indique quantas pessoas em falta cobrar.");
  if (cod.startsWith(P.QUANTIDADE + ":")) {
    const q = questao(cod, TipoQuestao.Numero, pm.texto);
    q.ajuda = ajudaQuantidade(x, cod.slice(P.QUANTIDADE.length + 1));
    return q;
  }
  if (cod.startsWith(P.TAXA_IVA + ":")) {
    const q = questao(Q.TAXA_IVA, TipoQuestao.Numero, "Que taxa de IVA (%) aplicar aos extras em que os documentos dizem só \"+ IVA\"?");
    q.maximo = Dec.de(23);
    const explicitas = [];
    for (const r of x.c.regras) if (r.iva === Iva.MaisIva && r.taxaIva && !explicitas.includes(r.taxaIva.numero())) explicitas.push(r.taxaIva.numero());
    if (explicitas.length === 1) {
      q.sugestao = explicitas[0];
      q.ajuda = "Nos mesmos documentos, os serviços com taxa indicada usam " + explicitas[0] + "% (civil, transporte).";
    }
    return q;
  }
  // Valores em falta: perguntas de preço com os mesmos códigos da preparação
  let id = null;
  if (cod === P.PRECO_EMENTA) id = "ementa";
  else if (cod === P.MINIMO) id = "minimo";
  else if (cod === P.PENALIZACAO) id = "penalizacao";
  else if (cod === P.PERCENTAGEM_CRIANCAS) id = "criancas_pct";
  else if (cod === P.PERCENTAGEM_REFORCO) id = "reforco_pct";
  else if (cod === P.SINAL) return questao(Q.SINAL, TipoQuestao.Numero, pm.texto);
  else if (cod.startsWith(P.PRECO_EXTRA + ":")) id = "extra:" + cod.slice(P.PRECO_EXTRA.length + 1);
  const qm = questao(id != null ? "PRECO:" + id : cod, TipoQuestao.Numero, pm.texto);
  if (id != null && id.endsWith("_pct")) qm.maximo = Dec.de(100);
  return qm;
}

function ajudaQuantidade(x, nome) {
  const f = x.f;
  let t = "Ficha: " + (f.convidadosFinal != null ? f.convidadosFinal : "?") + " convidados (" + f.adultos + " adultos, " +
    f.criancas50 + " crianças a 50%, " + f.criancasGratis + " até 3 anos)";
  if (f.cadeirasBebe != null) t += "; cadeiras de bebé: " + f.cadeirasBebe;
  if (nome === NOMES.MARCADORES && f.pratosMarcadoresTexto) t += ". Ficha diz: \"" + f.pratosMarcadoresTexto + "\"";
  if (nome === NOMES.ALMOFADAS && f.almofadasTexto) t += ". Ficha diz: \"" + f.almofadasTexto + "\"";
  return t + ".";
}

// ================================================================== observações e verificações

function observacoes(x) {
  const f = x.f, p = x.p;
  for (const a of f.avisos) p.avisos.push("Ficha: " + a);
  for (const pr of f.problemas) p.avisos.push("Ficha: " + pr);
  if (f.pagantesFinal != null && p.calculo && !p.calculo.pagantesEquivalentes.igual(f.pagantesFinal))
    p.avisos.push("A ficha diz " + String(f.pagantesFinal).replace(".", ",") + " pagantes, mas o cálculo dá " + p.calculo.pagantesEquivalentes.numero() + ".");
  if (f.vinhoTexto) p.observacoes.push("Vinho (ficha): " + f.vinhoTexto);
  if (f.observacoesExtras && lerSimNao(f.observacoesExtras) !== false && normalizar(f.observacoesExtras) !== "n/a")
    p.observacoes.push("Observações/extras (ficha): " + f.observacoesExtras);
  for (const k of x.c.conflitos())
    p.avisos.push("Contradição nos documentos de regras (não usada nestas contas): " + k.versoes[0].descricao + " — " +
      k.versoes.map((r) => descrever(r) + " (" + r.ficheiro + ")").join(" vs ") + ". Convém corrigir a pasta de regras.");
}

function verificarRegra(x, chave, esperado, nome) {
  if (x.c.emConflito(chave)) { x.p.bloqueios.push(textoConflito(x.c, chave, nome)); return; }
  const r = x.c.obter(chave);
  if (!r) { x.p.avisos.push(nome + ": não encontrei esta regra nos documentos; o programa usa \"" + esperado + "\"."); return; }
  usar(x.p, r);
  if (normalizar(r.texto) !== esperado)
    x.p.bloqueios.push(nome + ": os documentos dizem \"" + r.texto + "\", mas o programa está feito para \"" + esperado + "\". É preciso atualizar o programa.");
}

// ================================================================== perguntas e valores

/**
 * Valor de um preço/número: da tabela, ou perguntado (com a tabela pré-preenchida) quando a reserva tem preços diferentes
 * ou quando não está nos documentos. Contradição nos documentos = bloqueio.
 */
function valor(x, id, descricao, chave) {
  if (chave != null && x.c.emConflito(chave)) { x.p.bloqueios.push(textoConflito(x.c, chave, descricao)); return null; }
  const r = chave != null ? x.c.obter(chave) : null;
  if (r) usar(x.p, r);
  const temValor = !!(r && r.valor);
  if (temValor && !x.reservaDiferente) return vf(r.valor, fonte(r));

  const q = questao("PRECO:" + id, TipoQuestao.Numero, descricao + "?");
  if (id.endsWith("_pct")) q.maximo = Dec.de(100);
  if (temValor) {
    q.sugestao = eDinheiro(r) ? r.valor.duasCasas() : r.valor.numero();
    q.ajuda = "Tabela: " + descrever(r) + " — " + fonte(r);
  } else if (r) q.ajuda = "Tabela: " + descrever(r) + " — " + fonte(r);
  else q.ajuda = "Não encontrei este valor nos documentos de regras.";

  const s = perguntarQ(x, q);
  const v = s != null ? lerDecimal(s) : null;
  if (!v) return null;
  if (temValor && v.igual(r.valor)) return vf(v, fonte(r) + " (confirmado)");
  if (temValor) x.p.avisos.push("Reserva com valor diferente da tabela — " + descricao + ": " + v.numero() + " (tabela: " + r.valor.numero() + ").");
  return vf(v, "Reserva — indicado pelo funcionário");
}

function eDinheiro(r) { return r.iva !== Iva.Desconhecido || r.chave === "sinal"; }

export function descrever(r) {
  let s = r.intervalo ? r.texto : r.valor ? (eDinheiro(r) ? r.valor.euros() : r.valor.numero()) : r.texto;
  if (r.iva === Iva.Incluido) s += " (IVA incluído)";
  else if (r.iva === Iva.MaisIva) s += " + IVA" + (r.taxaIva ? " " + r.taxaIva.numero() + "%" : "");
  if (r.porPessoa) s += " por pessoa";
  return s;
}

function textoConflito(c, chave, descricao) {
  return "Os documentos de regras contradizem-se — " + descricao + ": " + c.todas(chave).map((r) => descrever(r) + " em " + fonte(r)).join(" / ") +
    ". Não calculo este item até a pasta de regras ser corrigida.";
}

function resposta(x, codigo, tipo, texto, sugestao, ajuda, ...opcoes) {
  const q = questao(codigo, tipo, texto);
  q.sugestao = sugestao;
  q.ajuda = ajuda;
  for (let i = 0; i + 1 < opcoes.length; i += 2) q.opcao(opcoes[i], opcoes[i + 1]);
  return perguntarQ(x, q);
}

/** Devolve a resposta, ou regista a pergunta e devolve null. */
function perguntarQ(x, q) {
  consultar(x.p, q);
  const r = x.r[q.codigo];
  if (r != null) return r;
  adicionar(x.p, q);
  return null;
}

function simNao(x, codigo, texto, ajuda, sugestao) {
  const r = resposta(x, codigo, TipoQuestao.SimNao, texto, sugestao || null, ajuda);
  return r == null ? null : r === "sim";
}

/** Valor Sim/Não da ficha; se não foi percebido, pergunta. */
function simNaoFicha(x, v, campo, nome) {
  if (v != null) return v;
  let texto = null;
  for (const cf of x.f.campos) if (cf.rotulo === nome) texto = cf.valor;
  return simNao(x, "FICHA:" + campo, "Na ficha, \"" + nome + "\" é Sim?", texto != null ? "A ficha diz: \"" + texto + "\"" : "Não encontrei esta linha na ficha.");
}

function inteiro(x, v, codigo, texto) {
  if (v != null) return v;
  const r = resposta(x, codigo, TipoQuestao.Numero, texto, null, "Não encontrei este número na ficha.");
  const d = r != null ? lerDecimal(r) : null;
  return d ? d.int : 0;
}

function adicionar(p, q) {
  consultar(p, q);
  if (!p.questoes.some((e) => e.codigo === q.codigo)) p.questoes.push(q);
}

function consultar(p, q) {
  if (!p.consultadas.some((e) => e.codigo === q.codigo)) p.consultadas.push(q);
}
