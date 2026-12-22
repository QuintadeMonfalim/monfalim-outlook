// O painel "Preparar resposta" (igual à janela JanelaPedido do programa clássico):
// mostra o que se percebeu do email, a disponibilidade no documento de marcações e o que vai ser escrito.
// O funcionário confirma ou corrige; depois abre-se a resposta em rascunho (nunca é enviada).
// Perguntas óbvias (o email diz explicitamente, ou as marcações são claras) não se mostram, salvo "Ver tudo o que assumi".

import { normalizar, capitalizar, nomeMes, diaDaSemana, dataPorExtenso, ddmmaaaa, lerData, contem, epocaAlta, hojeSemHoras } from "./texto.js";
import { Tipo, lerListaDatas, listaDatas } from "./pedido.js";
import { Estado } from "./marcacoes.js";
import { lerModelo } from "./docx.js";
import { modelo as achaModelo, documento, ementas as achaEmentas, adaptarReserva, textoFicha, frasesDisponibilidade, gerar, saudacao, esc } from "./resposta.js";

const Q_TIPO = "TIPO", Q_DATAS = "DATAS", Q_NOME = "NOME", Q_ANEXO = "ANEXO", Q_SEMANA = "SEMANA", Q_MESES = "MESES", Q_RESPOSTA = "RESPOSTA", Q_DATAEV = "DATAEV";

const TEXTO_RESPOSTA = { ementas: "envio de ementas", ficha: "envio da ficha", reserva: "confirmação da reserva", contas: "contas do evento" };

/**
 * ctx: { pedido, nomeCliente, emailCliente, assunto, interno, temFicha,
 *        marcacoes, f01: [ficheiros da pasta 01], f02: [ficheiros da pasta 02], minimos: { alta, baixa } | null, pasta01, pasta02,
 *        criarResposta: async (html, anexos[{ nome, ler }]) => void }
 */
export class Painel {
  constructor(raiz, ctx) {
    this.ctx = ctx;
    this.p = ctx.pedido;
    this.hoje = hojeSemHoras();
    this.valores = {};
    this.erros = new Set();   // caixas de texto com o formato errado
    this.textos = {};         // o que foi escrito em cada caixa de texto
    this.mostrarTudo = false;
    this.modelos = new Map();   // nome do ficheiro -> linhas do modelo (lidas uma vez)
    this.temporizador = null;
    this.montar(raiz);

    const p = this.p;
    if (ctx.temFicha) { this.sugestao = "contas"; this.porqueSugestao = "o email traz a ficha do evento preenchida"; }
    else { this.sugestao = p.resposta; this.porqueSugestao = p.porqueResposta || ""; }
    // Quem já marcou: procurar a data pelo nome no documento de marcações
    const nomes = (p.nome || "").split(/\s+e\s+|[,;&]|\s+/).map((x) => x.trim()).filter((x) => x.length > 2);
    this.datasPeloNome = nomes.length ? ctx.marcacoes.procurarNomes(nomes, this.hoje) : [];

    if (this.sugestao) this.valores[Q_RESPOSTA] = this.sugestao;
    if (p.tipo !== Tipo.Desconhecido) this.valores[Q_TIPO] = p.tipo;
    this.valores[Q_DATAS] = listaDatas(p);
    if (p.datas.length === 1) this.valores[Q_DATAEV] = ddmmaaaa(p.datas[0].data);
    else if (this.datasPeloNome.length === 1) this.valores[Q_DATAEV] = ddmmaaaa(this.datasPeloNome[0]);
    this.valores[Q_NOME] = p.nome.length > 0 ? p.nome : primeiroNome(ctx.nomeCliente);
    this.atualizar();
  }

  // ================================================================== estrutura do painel

  montar(raiz) {
    raiz.innerHTML = "";
    const cab = el("header", "cab");
    cab.append(el("div", "marca", "QUINTA DE MONFALIM · PREPARAR RESPOSTA"),
               el("div", /@/.test(this.ctx.nomeCliente || this.ctx.emailCliente || "") ? "cliente email" : "cliente",
                  this.ctx.nomeCliente || this.ctx.emailCliente || "Cliente"),
               el("div", "resumo", resumo(this.ctx, this.p)));
    this.corpo = el("main", "corpo");
    const rod = el("footer", "rodape");
    this.estado = el("div", "estado");
    this.verTudo = el("button", "ligacao", "Ver tudo o que assumi");
    this.verTudo.type = "button";
    this.verTudo.onclick = () => { this.mostrarTudo = !this.mostrarTudo; this.verTudo.textContent = this.mostrarTudo ? "Mostrar só o essencial" : "Ver tudo o que assumi"; this.atualizar(); };
    this.botao = el("button", "principal", "Criar resposta");
    this.botao.type = "button";
    this.botao.onclick = () => this.criar();
    const linha = el("div", "linha-rodape");
    linha.append(this.estado, this.botao);
    rod.append(linha, this.verTudo);
    raiz.append(cab, this.corpo, rod);
    this.assinatura = "";
  }

  valor(c) { const v = this.valores[c]; return v == null ? null : v; }

  // ================================================================== atualização (igual a AtualizarAgora)

  atualizar() {
    const ctx = this.ctx, p = this.p, m = ctx.marcacoes;
    const lista = [];
    this.bloqueios = []; this.avisos = []; this.livres = []; this.ocupadas = []; this.meses = []; this.assumidas = new Set();
    this.frases = []; this.previa = []; this.tituloPrevia = ""; this.modelo = null; this.anexo = null; this.dataEvento = null;

    if (ctx.interno) this.avisos.push("Este email veio de alguém da Quinta. A resposta vai para essa pessoa: confirme o destinatário no rascunho.");
    for (const pr of m.problemas) this.avisos.push(pr);

    // 0. Que resposta preparar
    const qr = q(Q_RESPOSTA, "opcao", "Que resposta quer preparar?", [["ementas", "Envio de ementas (e disponibilidade de datas)"],
      ["ficha", "Envio da ficha para preencher"], ["reserva", "Confirmação da reserva"], ["contas", "Contas do evento (a partir da ficha preenchida)"]]);
    qr.ajuda = this.sugestao ? "Sugestão: " + TEXTO_RESPOSTA[this.sugestao] + " — " + this.porqueSugestao + ". Mude se não for isto."
                             : "Não reconheci um pedido habitual neste email. Escolha a resposta (ou escreva o email à mão).";
    lista.push(qr);
    const resp = this.valor(Q_RESPOSTA) || "";
    this.resposta = resp;
    if (!resp) return this.fim(lista);

    if (resp === "contas") {
      if (!ctx.abrirContas) this.bloqueios.push("As contas do evento não estão disponíveis aqui.");
      else if (!ctx.temFicha && !ctx.anexoEmail)
        this.bloqueios.push("Este email não tem a ficha do evento (anexo Word .docx). Abra o email com a ficha preenchida e carregue outra vez no botão.");
      else {
        this.tituloPrevia = "Contas do evento";
        this.previa = ["Ao carregar em \"Fazer as contas\", leio a ficha anexada e os preços da pasta 01, e mostro as dúvidas a confirmar.",
          "No fim, abre-se a proposta de email em rascunho (nunca é enviada)."];
      }
      return this.fim(lista);
    }

    // 1. Tipo de evento
    const qt = q(Q_TIPO, "opcao", "Que tipo de evento é?", [["casamento", "Casamento"], ["outro", "Batizado ou outro evento"]]);
    qt.ajuda = p.tipo === Tipo.Desconhecido ? "Não consegui perceber pelo email. Escolha." : "Percebi pelo email (" + p.porqueTipo + "). Corrija se for preciso.";
    lista.push(qt);
    if (p.tipo !== Tipo.Desconhecido) this.assumidas.add(Q_TIPO);
    const tipoV = this.valor(Q_TIPO);
    const tipo = tipoV === "casamento" ? Tipo.Casamento : tipoV === "outro" ? Tipo.Outro : Tipo.Desconhecido;
    this.tipo = tipo;
    const dias = [], mesesPedidos = [];

    if (resp === "ementas") {
      // 2. Datas
      const qd = q(Q_DATAS, "texto", "Que datas pede o cliente?");
      qd.opcional = true;
      qd.validacao = (s) => lerListaDatas(s, [], []);
      qd.ajuda = this.ajudaDatas();
      lista.push(qd);
      const datasV = this.valor(Q_DATAS);
      if (datasV != null) lerListaDatas(datasV, dias, mesesPedidos);
      let duvidosas = p.datas.length + p.meses.length === 0 && p.falaDeDisponibilidade;
      for (const d of p.datas) {
        if (d.aviso || d.anoDeduzido) duvidosas = true;
        if (!contem(dias, d.data)) continue;
        if (d.aviso) this.avisos.push(ddmmaaaa(d.data) + ": " + d.aviso);
        if (d.anoDeduzido) this.avisos.push("O cliente escreveu \"" + d.original + "\" sem ano: assumi " + d.data.getFullYear() + ". Corrija nas datas se não for.");
      }
      for (const mp of p.meses) if (mp.anoDeduzido) { duvidosas = true; this.avisos.push("O cliente escreveu \"" + mp.original + "\" sem ano: assumi " + mp.ano + ". Corrija nas datas se não for."); }
      if (!duvidosas) this.assumidas.add(Q_DATAS);

      // 3. Disponibilidade de cada dia
      const mesesOcupados = [];
      for (const d of dias) {
        const info = m.consultar(d);
        const cod = "DISP:" + ddmmaaaa(d);
        const qq = q(cod, "opcao", capitalizar(diaDaSemana(d)) + ", " + d.getDate() + " de " + nomeMes(d.getMonth() + 1) + " de " + d.getFullYear(),
                     [["livre", "Disponível"], ["ocupada", "Já reservada"]]);
        if (info.estado === Estado.Livre) { qq.ajuda = "Marcações: livre — " + info.registo; qq.sugestao = "livre"; }
        else if (info.estado === Estado.Ocupada) { qq.ajuda = "Marcações: ocupada — " + info.registo; qq.sugestao = "ocupada"; }
        else qq.ajuda = info.registo + " Confirme e escolha.";
        if (d < this.hoje) qq.ajuda += " (Esta data já passou.)";
        if (qq.sugestao && this.valores[cod] == null) this.valores[cod] = qq.sugestao;
        if (qq.sugestao && d >= this.hoje) this.assumidas.add(cod);
        lista.push(qq);
        const v = this.valor(cod);
        if (v === "livre") this.livres.push(d);
        else if (v === "ocupada") {
          this.ocupadas.push(d);
          const ja = mesesOcupados.concat(mesesPedidos).some((x) => x[0] === d.getFullYear() && x[1] === d.getMonth() + 1);
          if (!ja) mesesOcupados.push([d.getFullYear(), d.getMonth() + 1]);
        }
      }

      // 4. Dias da semana e meses
      if (mesesPedidos.length > 0 || mesesOcupados.length > 0) {
        const qs = q(Q_SEMANA, "opcao", "Que dias da semana indicar?", [["sabados", "Sábados"], ["domingos", "Domingos"], ["ambos", "Sábados e domingos"]]);
        const sab = p.diasSemana.includes(6), dom = p.diasSemana.includes(0);
        const semMinimo = sab ? null : this.sabadoAbaixoDoMinimo(mesesPedidos.concat(mesesOcupados));
        if (sab !== dom) {
          qs.ajuda = "O cliente fala em " + (sab ? "sábado" : "domingo") + ".";
          if (this.valores[Q_SEMANA] == null) this.valores[Q_SEMANA] = sab ? "sabados" : "domingos";
          this.assumidas.add(Q_SEMANA);
        } else if (semMinimo) {
          qs.ajuda = semMinimo;
          this.avisos.push(semMinimo);
          if (this.valores[Q_SEMANA] == null) this.valores[Q_SEMANA] = "domingos";
          this.assumidas.add(Q_SEMANA);
        } else {
          qs.ajuda = "O cliente não diz se prefere sábado ou domingo. Escolha o que quer indicar no email.";
          if (this.valores[Q_SEMANA] == null) this.valores[Q_SEMANA] = "ambos";
        }
        lista.push(qs);
      }
      const semana = this.valor(Q_SEMANA) || "ambos";
      const filtro = semana === "sabados" ? [6] : semana === "domingos" ? [0] : null;
      this.queDias = semana === "sabados" ? "sábados" : semana === "domingos" ? "domingos" : "sábados e domingos";
      if (mesesPedidos.length > 0) this.mesesPedidos(lista, mesesPedidos, filtro, dias);
      for (const x of mesesOcupados) this.mesAlternativo(lista, x[0], x[1], filtro, dias);
    } else if (resp === "ficha" || resp === "reserva") {
      this.cartaoDataEvento(lista, resp === "reserva");
    }

    // Nome na saudação
    const qn = q(Q_NOME, "texto", "Nome na saudação");
    qn.opcional = true;
    const nomeV = this.valor(Q_NOME) || "";
    qn.ajuda = (p.porqueNome ? "Percebi " + p.porqueNome + ". " : "") + "Fica: «" + saudacao(new Date()) + (nomeV ? " " + nomeV : "") + ",». Deixe vazio para não pôr nome.";
    lista.push(qn);
    if (p.nome.length > 0) this.assumidas.add(Q_NOME);

    // Modelo e anexos
    if (tipo !== Tipo.Desconhecido) {
      const ev = tipo === Tipo.Casamento ? "casamentos" : "batizados";
      if (resp === "ementas") {
        this.modelo = achaModelo(ctx.f01, tipo);
        if (!this.modelo) this.bloqueios.push("Não encontrei o modelo de email de envio de ementas de " + ev + " (Word com \"Mail\" no nome) em: " + ctx.pasta01);
        const ano = dias.length > 0 ? dias[0].getFullYear() : mesesPedidos.length > 0 ? mesesPedidos[0][0] : null;
        const e = achaEmentas(ctx.f01, tipo, ano, ctx.pasta01);
        this.cartaoAnexo(lista, "Enviar as ementas em anexo?", e.ficheiro, e.aviso, "O modelo diz \"envio desde já, em anexo, as nossas ementas\".");
      } else {
        if (resp === "reserva") {
          this.modelo = documento(ctx.f02, tipo, "reserva");
          if (!this.modelo) this.bloqueios.push("Não encontrei o modelo de email de confirmação da reserva (Word com \"reserva\" no nome) em: " + ctx.pasta02);
        }
        const ficha = documento(ctx.f02, tipo, "ficha");
        this.cartaoAnexo(lista, "Enviar a ficha do evento em anexo?", ficha, ficha ? null : "Não encontrei a ficha (Word com \"Ficha\" no nome) em: " + ctx.pasta02,
          resp === "reserva" ? "O modelo diz \"Junto envio a Ficha de Reserva\"." : "É a ficha que os clientes vão preencher.");
      }
    }

    // O que vai ser escrito
    if (resp === "ementas") {
      this.frases = frasesDisponibilidade(this.livres, this.ocupadas, this.meses, this.queDias);
      this.tituloPrevia = "O que vai ser escrito sobre datas";
      this.previa = this.frases.length ? [...this.frases] : ["Nada — o email segue o modelo, sem falar de datas."];
    } else if (resp === "ficha" && tipo !== Tipo.Desconhecido) {
      this.tituloPrevia = "Texto do email";
      this.previa = textoFicha(tipo, this.dataEvento);
      this.previa[0] = saudacao(new Date()) + (nomeV ? " " + nomeV : "") + ",";
    } else if (resp === "reserva" && this.modelo && this.dataEvento) {
      this.tituloPrevia = "O que muda no modelo";
      const linhas = this.modelos.get(this.modelo.nome);
      if (!linhas) { this.previa = ["A ler o modelo…"]; this.carregarModelo(this.modelo); }
      else {
        for (const l of linhas) { const a = adaptarReserva(l, this.dataEvento); if (a !== l) this.previa.push(a); }
        if (this.previa.length === 0) {
          this.previa.push("Não encontrei no modelo o sítio da data do evento. O email sai como o modelo: acrescente a data à mão no rascunho.");
          this.avisos.push("O modelo da reserva não tem a frase \"reserva do dia … para\": a data não vai ser escrita automaticamente.");
        }
      }
    }
    this.fim(lista);
  }

  async carregarModelo(f) {
    try { this.modelos.set(f.nome, await lerModelo(await f.ler())); }
    catch (e) { this.modelos.set(f.nome, []); this.bloqueios.push("Não consegui ler o modelo " + f.nome + ": " + e.message); }
    this.atualizar();
  }

  cartaoDataEvento(lista, obrigatoria) {
    const m = this.ctx.marcacoes;
    const qq = q(Q_DATAEV, "texto", "Data do evento");
    qq.opcional = !obrigatoria;
    qq.validacao = (s) => lerData(s) ? null : "Escreva a data assim: 20/03/2027";
    const a = [];
    if (this.datasPeloNome.length > 0) a.push("No documento de marcações, «" + this.p.nome + "» aparece em: " + this.datasPeloNome.map(ddmmaaaa).join(", ") + ".");
    const v = this.valor(Q_DATAEV);
    const dv = v ? lerData(v) : null;
    if (dv) {
      this.dataEvento = dv;
      const info = m.consultar(dv);
      a.push(dataPorExtenso(dv) + " — marcações: " + (info.estado === Estado.Ocupada ? info.registo : info.estado === Estado.Livre ? "sem nada registado (confirme que é esta a data)." : info.registo));
      if (info.estado === Estado.Ocupada && !contem(this.datasPeloNome, dv))
        this.avisos.push("No documento de marcações, " + ddmmaaaa(dv) + " está registada com outro nome (" + info.registo + "). Confirme que é a data certa deste cliente antes de enviar.");
      if (info.estado === Estado.Livre && obrigatoria)
        this.avisos.push("A data " + ddmmaaaa(dv) + " não tem nada no documento de marcações. Confirme a data antes de confirmar a reserva.");
      const doEmail = this.p.datas.length === 1 && this.p.datas[0].data - dv === 0 && !this.p.datas[0].anoDeduzido;
      const conflito = (info.estado === Estado.Ocupada && !contem(this.datasPeloNome, dv)) || (info.estado !== Estado.Ocupada && obrigatoria);
      if ((contem(this.datasPeloNome, dv) || doEmail) && !conflito) this.assumidas.add(Q_DATAEV);
    }
    a.push(obrigatoria ? "Vai para o email da confirmação." : "Opcional: aparece no email entre parênteses. Deixe vazio para não pôr data.");
    qq.ajuda = a.join("\n");
    lista.push(qq);
  }

  cartaoAnexo(lista, pergunta, ficheiro, aviso, porque) {
    if (aviso) this.avisos.push(aviso);
    if (!ficheiro) return;
    const qq = q(Q_ANEXO, "simnao", pergunta);
    qq.ajuda = ficheiro.nome + ". " + porque;
    if (this.valores[Q_ANEXO] == null) this.valores[Q_ANEXO] = "sim";
    lista.push(qq);
    if (!aviso) this.assumidas.add(Q_ANEXO);
    this.anexo = this.valor(Q_ANEXO) === "sim" ? ficheiro : null;
  }

  mesesPedidos(lista, pedidos, filtro, jaFalados) {
    const m = this.ctx.marcacoes, lm = [], ajuda = [];
    for (const x of pedidos) {
      const nm = nomeMes(x[1]) + " de " + x[0];
      if (!m.temAno(x[0])) { this.avisos.push("Não há documento de marcações de " + x[0] + ": não sei que dias estão livres em " + nm + ". Escreva-o no email à mão."); continue; }
      const dias = m.finsDeSemanaLivres(x[0], x[1], this.hoje, filtro).filter((d) => !contem(jaFalados, d));
      lm.push({ ano: x[0], mes: x[1], dias, pedidoPeloCliente: true });
      ajuda.push(nm + ": " + diasTexto(dias));
    }
    if (lm.length === 0) return;
    const periodo = nomeMes(lm[0].mes) + (lm[0].ano !== lm[lm.length - 1].ano ? " de " + lm[0].ano : "") +
      (lm.length > 1 ? " a " + nomeMes(lm[lm.length - 1].mes) : "") + " de " + lm[lm.length - 1].ano;
    const qq = q(Q_MESES, "simnao", "Indicar os " + this.queDias + " livres de " + periodo + "?");
    qq.ajuda = "Livres no documento de marcações:\n" + ajuda.join("\n");
    if (this.valores[Q_MESES] == null) this.valores[Q_MESES] = "sim";
    lista.push(qq);
    this.assumidas.add(Q_MESES);
    if (this.valor(Q_MESES) === "sim") this.meses.push(...lm);
  }

  mesAlternativo(lista, ano, mes, filtro, jaFalados) {
    const m = this.ctx.marcacoes, nm = nomeMes(mes) + " de " + ano;
    if (!m.temAno(ano)) { this.avisos.push("Não há documento de marcações de " + ano + ": não sei que dias estão livres em " + nm + ". Escreva-o no email à mão."); return; }
    const lv = m.finsDeSemanaLivres(ano, mes, this.hoje, filtro).filter((d) => !contem(jaFalados, d));
    const cod = "ALT:" + ano + "-" + mes;
    const qq = q(cod, "simnao", "Sugerir outros " + this.queDias + " livres de " + nm + "?");
    qq.ajuda = lv.length ? "Livres no documento de marcações: " + diasTexto(lv) + "." : "Não há " + this.queDias + " livres nesse mês, no documento de marcações.";
    if (this.valores[cod] == null) this.valores[cod] = this.livres.length === 0 ? "sim" : "nao";
    lista.push(qq);
    this.assumidas.add(cod);
    if (this.valor(cod) === "sim") this.meses.push({ ano, mes, dias: lv, pedidoPeloCliente: false });
  }

  /** Se os convidados do email ficam abaixo do mínimo de sábado (regras) em todos os meses em causa: a explicação. */
  sabadoAbaixoDoMinimo(mesesEmCausa) {
    const mins = this.ctx.minimos;
    if (this.p.convidados == null || mesesEmCausa.length === 0 || !mins) return null;
    const t = [];
    for (const x of mesesEmCausa) {
      const alta = epocaAlta(x[0], x[1]);
      const v = alta ? mins.alta : mins.baixa;
      if (v == null || this.p.convidados >= v) return null;
      const s = "mínimo de " + v + " ao sábado em época " + (alta ? "alta" : "baixa");
      if (!t.includes(s)) t.push(s);
    }
    return "O cliente fala em cerca de " + this.p.convidados + " convidados, abaixo do " + t.join(" / ") + " (regras). Por isso indico só domingos.";
  }

  ajudaDatas() {
    const orig = [];
    for (const d of this.p.datas) if (!orig.includes("«" + d.original + "»")) orig.push("«" + d.original + "»");
    for (const m of this.p.meses) if (!orig.includes("«" + m.original + "»")) orig.push("«" + m.original + "»");
    let s = orig.length ? "Encontrei no email: " + orig.join(", ") + ". "
          : this.p.falaDeDisponibilidade ? "O cliente parece falar de datas, mas não encontrei nenhuma. "
          : "O email não fala de datas: a resposta segue o modelo sem frases de disponibilidade. ";
    return s + "Formato: 20/03/2027 (um dia) ou 03/2027 (um mês), separados por ;";
  }

  // ================================================================== desenhar

  fim(lista) {
    let escondidas = 0;
    const visiveis = lista.filter((x) => {
      const obvia = this.assumidas && this.assumidas.has(x.codigo) && (this.valores[x.codigo] != null || x.opcional);
      if (obvia) escondidas++;
      return !obvia || this.mostrarTudo;
    });
    this.verTudo.hidden = !(escondidas > 0 || this.mostrarTudo);
    const ass = visiveis.map((x) => x.codigo + "|" + x.texto + "|" + x.ajuda).join("\n");
    if (ass !== this.assinatura) { this.assinatura = ass; this.desenharCartoes(visiveis); }
    else for (const x of visiveis) this.marcarCartao(x);
    this.desenharNotas();
    this.desenharEstado(visiveis);
  }

  desenharCartoes(lista) {
    const foco = document.activeElement && document.activeElement.dataset ? document.activeElement.dataset.codigo : null;
    const pos = foco ? document.activeElement.selectionStart : null;
    this.cartoes = new Map();
    const zona = el("div", "cartoes");
    for (const x of lista) {
      const c = el("section", "cartao");
      c.append(el("h2", null, x.texto));
      if (x.ajuda) c.append(el("p", "ajuda", x.ajuda));
      if (x.tipo === "texto") {
        const i = el("input", "caixa");
        // O que está escrito na caixa (mesmo que ainda esteja mal) mantém-se quando o painel se redesenha.
        const escrito = this.textos[x.codigo];
        i.type = "text"; i.value = escrito != null ? escrito : (this.valores[x.codigo] || ""); i.dataset.codigo = x.codigo;
        const erro = el("p", "erro");
        if (x.validacao && i.value.trim()) erro.textContent = x.validacao(i.value.trim()) || "";
        i.oninput = () => {
          this.textos[x.codigo] = i.value;
          const v = i.value.trim();
          const e = x.validacao && v ? x.validacao(v) : null;
          erro.textContent = e || "";
          if (e) { this.valores[x.codigo] = null; this.erros.add(x.codigo); }
          else { this.erros.delete(x.codigo); this.valores[x.codigo] = v.length || x.opcional ? v : null; }
          clearTimeout(this.temporizador);
          this.temporizador = setTimeout(() => this.atualizar(), 450);
        };
        c.append(i, erro);
      } else {
        const ops = x.tipo === "simnao" ? [["sim", "Sim"], ["nao", "Não"]] : x.opcoes;
        const g = el("div", x.tipo === "simnao" ? "opcoes lado" : "opcoes");
        for (const [v, t] of ops) {
          const b = el("button", "opcao", t);
          b.type = "button"; b.dataset.valor = v;
          b.onclick = () => { this.valores[x.codigo] = v; this.atualizar(); };
          g.append(b);
        }
        c.append(g);
      }
      this.cartoes.set(x.codigo, c);
      zona.append(c);
      this.marcarCartao(x);
    }
    const antiga = this.corpo.querySelector(".cartoes");
    if (antiga) antiga.replaceWith(zona); else this.corpo.append(zona);
    if (foco) {
      const i = zona.querySelector("input[data-codigo=\"" + foco + "\"]");
      if (i) { i.focus(); if (pos != null) i.setSelectionRange(pos, pos); }
    }
  }

  marcarCartao(x) {
    const c = this.cartoes && this.cartoes.get(x.codigo);
    if (!c) return;
    const v = this.valores[x.codigo];
    c.classList.toggle("falta", v == null && !x.opcional);
    for (const b of c.querySelectorAll("button.opcao")) b.classList.toggle("escolhida", b.dataset.valor === v);
  }

  desenharNotas() {
    const msg = this.p.mensagem.length > 1200 ? this.p.mensagem.slice(0, 1200) + " …" : this.p.mensagem;
    const antes = el("div", "notas-antes"), depois = el("div", "notas-depois");
    if (this.bloqueios.length) antes.append(nota("Não é possível criar a resposta", "• " + this.bloqueios.join("\n• "), "vermelha"));
    if (this.avisos.length) antes.append(nota("A ter em conta", "• " + this.avisos.join("\n• "), "ambar"));
    if (this.previa.length) depois.append(nota(this.tituloPrevia, this.previa.join("\n"), "verde"));
    // A mensagem do cliente já está à vista no Outlook: fica no fim, fechada; abre-se se for preciso.
    const aberta = this.corpo.querySelector("details.mensagem-cliente")?.open;
    const d = el("details", "nota neutra mensagem-cliente");
    if (aberta) d.open = true;
    d.append(el("summary", null, "Mensagem do cliente"), el("div", null, msg || "(sem texto)"));
    depois.append(d);
    for (const [cls, novo] of [["notas-antes", antes], ["notas-depois", depois]]) {
      const v = this.corpo.querySelector("." + cls);
      if (v) v.replaceWith(novo);
    }
    if (!this.corpo.querySelector(".notas-antes")) this.corpo.prepend(antes);
    if (!this.corpo.querySelector(".notas-depois")) this.corpo.append(depois);
  }

  pronto(lista) {
    let falta = 0;
    for (const x of lista) if ((this.valores[x.codigo] == null && !x.opcional) || this.erros.has(x.codigo)) falta++;
    this.falta = falta;
    if (falta > 0 || this.bloqueios.length > 0) return false;
    switch (this.resposta) {
      case "ementas": return !!this.modelo;
      case "reserva": return !!this.modelo && !!this.dataEvento;
      case "ficha": return this.tipo !== Tipo.Desconhecido;
      case "contas": return !!this.ctx.abrirContas && (!!this.ctx.temFicha || !!this.ctx.anexoEmail);
      default: return false;
    }
  }

  desenharEstado(lista) {
    const ok = this.pronto(lista);
    const e = this.estado;
    if (this.bloqueios.length) { e.textContent = "Há um problema a resolver (ver a vermelho)."; e.className = "estado vermelho"; }
    else if (!this.resposta) { e.textContent = "Escolha a resposta a preparar."; e.className = "estado ambar"; }
    else if (this.falta > 0) { e.textContent = this.falta === 1 ? "Falta responder a 1 pergunta." : "Falta responder a " + this.falta + " perguntas."; e.className = "estado ambar"; }
    else if (!ok) { e.textContent = "Ainda não é possível criar a resposta."; e.className = "estado ambar"; }
    else if (this.resposta === "contas") { e.textContent = "Pronto para fazer as contas."; e.className = "estado verde"; }
    else { e.textContent = "Tudo pronto. Confira e crie a resposta."; e.className = "estado verde"; }
    this.botao.textContent = this.resposta === "contas" ? "Fazer as contas" : "Criar resposta";
    this.botao.disabled = !ok || this.aCriar;
  }

  // ================================================================== criar a resposta (rascunho; nunca é enviada)

  async criar() {
    clearTimeout(this.temporizador);
    this.atualizar();
    if (this.botao.disabled) return;
    this.aCriar = true;
    this.botao.disabled = true;
    if (this.resposta === "contas") {
      this.estado.textContent = "A ler a ficha e os preços…";
      this.estado.className = "estado";
      try { await this.ctx.abrirContas(); }
      catch (e) { this.estado.textContent = "Não consegui abrir as contas: " + e.message; this.estado.className = "estado vermelho"; }
      finally { this.aCriar = false; this.botao.disabled = false; }
      return;
    }
    this.estado.textContent = "A preparar a resposta…";
    try {
      const nome = this.valor(Q_NOME) || "";
      let html;
      if (this.resposta === "ficha") html = gerar(textoFicha(this.tipo, this.dataEvento), nome, new Date(), null);
      else {
        let linhas = this.modelos.get(this.modelo.nome);
        if (!linhas) { linhas = await lerModelo(await this.modelo.ler()); this.modelos.set(this.modelo.nome, linhas); }
        if (this.resposta === "reserva") { const d = this.dataEvento; html = gerar(linhas, nome, new Date(), null, (l) => adaptarReserva(l, d)); }
        else html = gerar(linhas, nome, new Date(), this.frases);
      }
      await this.ctx.criarResposta(html, this.anexo ? [this.anexo] : []);
      this.estado.textContent = "Resposta aberta, como ao carregar em Responder. Confira e envie no Outlook (se fechar, fica nos Rascunhos).";
      this.estado.className = "estado verde";
    } catch (e) {
      this.estado.textContent = "Não consegui preparar a resposta: " + e.message;
      this.estado.className = "estado vermelho";
    } finally {
      this.aCriar = false;
      this.botao.disabled = false;
    }
  }
}

// ================================================================== auxiliares

function q(codigo, tipo, texto, opcoes) { return { codigo, tipo, texto, opcoes: opcoes || [], ajuda: "", opcional: false, validacao: null, sugestao: null }; }

function el(tag, cls, texto) {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (texto != null) e.textContent = texto;
  return e;
}

function nota(titulo, texto, cor) {
  const n = el("div", "nota " + cor);
  n.append(el("strong", null, titulo), el("div", null, texto));
  return n;
}

function diasTexto(lv) { return lv.length ? lv.map((d) => d.getDate() + " (" + diaDaSemana(d) + ")").join(", ") : "nenhum livre"; }

function primeiroNome(nome) {
  if (!nome || nome.includes("@")) return "";
  let t = nome.trim();
  if (t.includes(",")) t = t.slice(t.indexOf(",") + 1).trim();
  const p = t.split(" ")[0];
  return p.length > 1 ? p[0].toUpperCase() + p.slice(1).toLowerCase() : p;
}

function resumo(ctx, p) {
  const r = [];
  if (ctx.emailCliente) r.push(ctx.emailCliente);
  if (ctx.assunto) r.push("«" + (ctx.assunto.length > 60 ? ctx.assunto.slice(0, 60) + "…" : ctx.assunto) + "»");
  if (p.convidados != null) r.push("cerca de " + p.convidados + " convidados");
  return r.join("  ·  ");
}
