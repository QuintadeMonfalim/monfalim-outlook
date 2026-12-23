// O painel "Contas do casamento" (igual à janela JanelaContas do programa clássico):
// resumo do evento, dúvidas a responder (todas juntas, já pré-preenchidas com a tabela) e o botão para criar a proposta de email.
// Não envia nada: abre a proposta em rascunho, para conferir e enviar à mão.

import { lerDecimal } from "./decimal.js";
import { ddmmaaaa, diaDaSemana, capitalizar } from "./texto.js";
import { lerCatalogo, fonte, Iva } from "./catalogo.js";
import { preparar, acrescentarPrecosDoModelo, TipoQuestao, Q } from "./preparacao.js";
import { P, obterEpoca, Epoca } from "./calculo.js";
import { gerarEmailContas } from "./emailContas.js";
import { caminho, nomePastaValido } from "./pastaEvento.js";

const Q_VERSAO = "__VERSAO";

/** Perguntas do motor: depois de respondidas o motor deixa de as fazer, mas continuam visíveis. */
function fixa(c) {
  return c.startsWith(P.QUANTIDADE + ":") || c === P.ARREDONDAMENTO || c === P.BASE_MINIMO || c === P.LIQUIDACAO_EXTRAS ||
    c === Q.PESSOAS_EM_FALTA || c === Q.TAXA_IVA;
}

/**
 * ctx: { ficha, documentosRegras: [{ nome, item, emArquivo }], catalogo (em vigor), cfg, remetente,
 *        criarRascunho: async (proposta) => texto a mostrar, voltar: () => void | null }
 */
export class PainelContas {
  constructor(raiz, ctx) {
    this.ctx = ctx;
    this.f = ctx.ficha;
    this.catalogo = ctx.catalogo;
    acrescentarPrecosDoModelo(this.catalogo, ctx.cfg);
    this.arquivo = ctx.documentosRegras.filter((d) => d.emArquivo);
    this.versaoLida = "vigor";
    this.valores = {};          // código -> texto escrito / opção escolhida ("" = por responder)
    this.questoesVistas = new Map();
    this.assinatura = "";
    this.temporizador = null;
    this.verRegras = false;
    this.montar(raiz);
    this.atualizar();
  }

  // ================================================================== estrutura

  montar(raiz) {
    raiz.innerHTML = "";
    const f = this.f;
    const cab = el("header", "cab");
    const nomes = [f.nome1, f.nome2].filter((s) => s && s.trim()).map((s) => s.trim().split(" ")[0]);
    cab.append(el("div", "marca", "QUINTA DE MONFALIM · CONTAS DO CASAMENTO"),
               el("div", "cliente", nomes.length ? nomes.join(" & ") : "Casamento"),
               el("div", "resumo", this.resumo()));
    this.corpo = el("main", "corpo");
    this.zonaNotas = el("div", "notas-antes");
    this.zonaCartoes = el("div", "cartoes");
    this.zonaRegras = el("div", "notas-depois");
    this.zonaPasta = el("div", "notas-depois");
    this.corpo.append(this.zonaNotas, this.zonaCartoes, this.zonaPasta, this.zonaRegras);
    // Pasta do evento (ficha e comprovativos): prepara-se já, grava-se só ao criar a proposta.
    // O funcionário vê a pasta e os documentos e pode corrigir (outra pasta, outro nome, tirar documentos, não guardar).
    if (this.ctx.arrumacao) {
      this.resultadoPasta = ["A procurar a pasta do evento e os comprovativos de pagamento…"];
      this.desenharPasta();
      this.arrumacao = this.ctx.arrumacao
        .catch((e) => ({ problema: e.message }))
        .then((a) => {
          this.arr = a;
          this.resultadoPasta = null;
          if (!a.problema) {
            const d = a.destino;
            this.escolhaPasta = { modo: d.varias ? "outra" : "aqui", outra: "", novaNome: d.nova ? d.nome : d.sugestao, marcados: a.docs.map(() => true) };
          }
          this.desenharPasta();
          if (this.lista) this.desenharEstado();
          return a;
        });
    }
    const rod = el("footer", "rodape");
    this.estado = el("div", "estado");
    this.botao = el("button", "principal", "Criar proposta de email");
    this.botao.type = "button";
    this.botao.onclick = () => this.criar();
    const linha = el("div", "linha-rodape");
    linha.append(this.estado, this.botao);
    const ligacoes = el("div", "ligacoes");
    const ver = el("button", "ligacao", "Ver preços e regras lidos");
    ver.type = "button";
    ver.onclick = () => { this.verRegras = !this.verRegras; ver.textContent = this.verRegras ? "Esconder preços e regras" : "Ver preços e regras lidos"; this.desenharRegras(); };
    ligacoes.append(ver);
    if (this.ctx.voltar) {
      const v = el("button", "ligacao", "Voltar à escolha da resposta");
      v.type = "button";
      v.onclick = () => this.ctx.voltar();
      ligacoes.append(v);
    }
    rod.append(linha, ligacoes);
    raiz.append(cab, this.corpo, rod);
  }

  resumo() {
    const f = this.f, p = [];
    if (f.data) p.push(capitalizar(diaDaSemana(f.data)) + ", " + ddmmaaaa(f.data) + " (época " + (obterEpoca(f.data) === Epoca.Alta ? "alta" : "baixa") + ")");
    if (f.ementa) p.push("Ementa " + f.ementa);
    if (f.adultos != null) {
      let c = f.adultos + " adultos";
      if ((f.criancas50 || 0) > 0) c += " + " + f.criancas50 + " crianças a 50%";
      if ((f.criancasGratis || 0) > 0) c += " + " + f.criancasGratis + " grátis";
      p.push(c);
    }
    return p.join("  ·  ");
  }

  // ================================================================== respostas

  /** Resposta válida de uma pergunta, ou null se ainda não respondida / inválida. */
  valorValido(q) {
    const v = this.valores[q.codigo];
    if (v == null || v === "") return q.opcional ? "" : null;
    if (q.tipo === TipoQuestao.Numero && erroNumero(q, v)) return null;
    return v;
  }

  async atualizar() {
    // Versão das condições (só quando há versões antigas no arquivo)
    const versao = this.valores[Q_VERSAO] || "vigor";
    if (versao !== this.versaoLida) {
      this.versaoLida = versao;
      this.estado.textContent = "A ler as condições escolhidas…";
      try {
        this.catalogo = versao === "vigor" ? this.ctx.catalogo : await lerCatalogo(this.ctx.documentosRegras, [versao]);
        acrescentarPrecosDoModelo(this.catalogo, this.ctx.cfg);
      } catch (e) { this.catalogo = this.ctx.catalogo; this.erroVersao = e.message; }
    }

    const r = {};
    for (const [c, v] of Object.entries(this.valores)) {
      const q = this.questoesVistas.get(c);
      const ok = q ? this.valorValido(q) : v;
      if (ok != null && ok !== "") r[c] = ok;
    }

    let prep;
    for (let i = 0; i < 10; i++) {
      prep = preparar(this.f, this.catalogo, r, this.ctx.cfg.feriadosExtra);
      let novo = false;
      for (const q of prep.consultadas) {
        if (c(this.valores, q.codigo) || !q.sugestao) continue;
        this.valores[q.codigo] = q.sugestao;   // valor da tabela pré-preenchido (pode ser corrigido)
        r[q.codigo] = q.sugestao;
        novo = true;
      }
      if (!novo) break;
    }
    this.prep = prep;

    const lista = [];
    if (this.arquivo.length > 0) {
      const qv = { codigo: Q_VERSAO, tipo: TipoQuestao.Opcao, texto: "Esta reserva usa as condições em vigor?",
        ajuda: "Há versões antigas na pasta de regras. Para reservas antigas, escolha a versão que se aplica.",
        opcoes: [["vigor", "Sim — condições em vigor"], ...this.arquivo.map((d) => [d.nome, "Não — usar " + d.nome])], opcional: false };
      if (!c(this.valores, Q_VERSAO)) this.valores[Q_VERSAO] = "vigor";
      lista.push(qv);
    }
    for (const q of prep.consultadas) lista.push(q);
    for (const q of this.questoesVistas.values()) {
      if (!fixa(q.codigo) || !c(this.valores, q.codigo)) continue;
      if (!lista.some((x) => x.codigo === q.codigo)) lista.push(q);
    }
    for (const q of lista) this.questoesVistas.set(q.codigo, q);
    this.lista = lista;

    const ass = lista.map((q) => q.codigo + "|" + q.texto + "|" + (q.ajuda || "")).join("\n");
    if (ass !== this.assinatura) { this.assinatura = ass; this.desenharCartoes(lista); }
    else for (const q of lista) this.marcarCartao(q);
    this.desenharNotas();
    this.desenharEstado();
    if (this.verRegras) this.desenharRegras();
  }

  // ================================================================== desenhar

  desenharCartoes(lista) {
    const foco = document.activeElement && document.activeElement.dataset ? document.activeElement.dataset.codigo : null;
    const pos = foco ? document.activeElement.selectionStart : null;
    this.cartoes = new Map();
    const zona = el("div", "cartoes");
    for (const q of lista) {
      const cartao = el("section", "cartao");
      cartao.append(el("h2", null, q.texto));
      if (q.ajuda) cartao.append(el("p", "ajuda", q.ajuda));
      if (q.tipo === TipoQuestao.Numero || q.tipo === TipoQuestao.Texto) {
        const i = el("input", "caixa" + (q.tipo === TipoQuestao.Numero ? " numero" : ""));
        i.type = "text"; i.value = this.valores[q.codigo] || ""; i.dataset.codigo = q.codigo;
        if (q.tipo === TipoQuestao.Numero) i.inputMode = "decimal";
        const erro = el("p", "erro");
        const validar = () => { erro.textContent = q.tipo === TipoQuestao.Numero && i.value.trim() ? (erroNumero(q, i.value.trim()) || "") : ""; };
        validar();
        i.oninput = () => {
          this.valores[q.codigo] = i.value.trim();   // vazio = por responder (não volta a pré-preencher)
          validar();
          this.marcarCartao(q);
          clearTimeout(this.temporizador);
          this.temporizador = setTimeout(() => this.atualizar(), 450);
        };
        cartao.append(i, erro);
      } else {
        const ops = q.tipo === TipoQuestao.SimNao ? [["sim", "Sim"], ["nao", "Não"]] : q.opcoes;
        const g = el("div", q.tipo === TipoQuestao.SimNao ? "opcoes lado" : "opcoes");
        for (const [v, t] of ops) {
          const b = el("button", "opcao", t);
          b.type = "button"; b.dataset.valor = v;
          b.onclick = () => { this.valores[q.codigo] = v; this.atualizar(); };
          g.append(b);
        }
        cartao.append(g);
      }
      this.cartoes.set(q.codigo, cartao);
      zona.append(cartao);
      this.marcarCartao(q);
    }
    this.zonaCartoes.replaceWith(zona);
    this.zonaCartoes = zona;
    if (foco) {
      const i = zona.querySelector("input[data-codigo=\"" + CSS.escape(foco) + "\"]");
      if (i) { i.focus(); if (pos != null) i.setSelectionRange(pos, pos); }
    }
  }

  marcarCartao(q) {
    const cartao = this.cartoes && this.cartoes.get(q.codigo);
    if (!cartao) return;
    cartao.classList.toggle("falta", this.valorValido(q) == null);
    const v = this.valores[q.codigo];
    for (const b of cartao.querySelectorAll("button.opcao")) b.classList.toggle("escolhida", b.dataset.valor === v);
  }

  desenharNotas() {
    const p = this.prep;
    const bloq = [...p.bloqueios], avisos = [...p.avisos];
    if (this.erroVersao) avisos.unshift("Não consegui ler a versão antiga escolhida: " + this.erroVersao);
    for (const x of this.ctx.cfg.problemas) avisos.push(x);
    if (p.calculo) avisos.push(...p.calculo.avisos);
    const z = el("div", "notas-antes");
    if (bloq.length) z.append(nota("Não é possível concluir as contas", "• " + bloq.join("\n• "), "vermelha"));
    if (avisos.length) z.append(nota("A ter em conta", "• " + avisos.join("\n• "), "ambar"));
    if (p.observacoes.length) z.append(nota("Observações", "• " + p.observacoes.join("\n• "), "neutra"));
    this.zonaNotas.replaceWith(z);
    this.zonaNotas = z;
  }

  desenharRegras() {
    const z = el("div", "notas-depois");
    if (this.verRegras) {
      const c = this.catalogo, linhas = [];
      for (const k of c.conflitos()) for (const r of k.versoes) linhas.push("CONTRADIÇÃO — " + r.descricao + ": " + valorRegra(r) + " — " + fonte(r));
      for (const r of c.regras) if (r.chave && !c.emConflito(r.chave)) linhas.push(r.descricao + ": " + valorRegra(r) + " — " + fonte(r));
      for (const em of c.ementas) if (em.seccoes.length) linhas.push("A ementa " + em.nome + " inclui: " + em.seccoes.join(", "));
      const docs = c.documentos.filter((d) => !d.emArquivo || d.lido).map((d) => d.nome).join("  ·  ");
      z.append(nota("Preços e regras lidos (pasta 01)", "Documentos: " + docs + "\n\n" + linhas.join("\n"), "neutra"));
    }
    this.zonaRegras.replaceWith(z);
    this.zonaRegras = z;
  }

  // ------------------------------------------------------------------ pasta do evento

  /** Onde guardar, segundo a escolha: { nome, nova } ; null = não guardar ; undefined = falta escolher / nome inválido. */
  alvoPasta() {
    const a = this.arr, s = this.escolhaPasta;
    if (!a || a.problema || !s) return null;
    if (s.modo === "nao" || !s.marcados.some((m) => m)) return null;
    const d = a.destino;
    const nova = () => { const n = nomePastaValido(s.novaNome); return n ? { nome: n, nova: !d.pastasDoAno.some((p) => p.nome.toLowerCase() === n.toLowerCase()) } : undefined; };
    if (s.modo === "aqui") return d.nova ? nova() : { nome: d.nome, nova: false };
    if (s.outra === "") return undefined;
    if (s.outra === "__nova") return nova();
    return { nome: s.outra, nova: false };
  }

  pastaEmFalta() { return !!this.escolhaPasta && !this.guardado && this.alvoPasta() === undefined; }

  desenharPasta() {
    const z = el("div", "notas-depois");
    const a = this.arr;
    if (this.resultadoPasta) z.append(nota("Pasta do evento", this.resultadoPasta.join("\n"), "neutra"));
    else if (a && a.nada) z.append(nota("Pasta do evento", a.problema, "neutra"));
    else if (a && a.problema) z.append(nota("Pasta do evento", "Não vou guardar a ficha na pasta do evento: " + a.problema + "\nGuarde os documentos à mão.", "ambar"));
    else if (a) z.append(this.cartaoPasta());
    this.zonaPasta.replaceWith(z);
    this.zonaPasta = z;
  }

  cartaoPasta() {
    const a = this.arr, d = a.destino, s = this.escolhaPasta;
    const cartao = el("section", "cartao pasta-evento");
    const dia = ddmmaaaa(new Date(+d.prefixo.slice(0, 4), +d.prefixo.slice(5, 7) - 1, +d.prefixo.slice(8, 10)));
    const titulo = d.varias ? "Pasta do evento: há várias pastas para " + dia + ". Qual é a deste evento?"
      : d.nova ? "Pasta do evento: ainda não existe. Vou criar uma nova" : "Pasta do evento: encontrei a pasta";
    cartao.append(el("h2", null, titulo));
    cartao.append(el("p", "ajuda", d.varias ? "Pastas desse dia: " + d.candidatas.map((p) => p.nome).join(" · ")
      : d.nova ? "Em " + caminho(d) + ". Pode corrigir o nome (deve começar pela data, " + d.prefixo + ")." : caminho(d, d.nome)));

    // Escolha: aqui / outra pasta / não guardar
    const ops = [];
    if (!d.varias) ops.push(["aqui", d.nova ? "Criar esta pasta" : "Guardar aqui"]);
    ops.push(["outra", d.varias ? "Escolher a pasta" : "Escolher outra pasta"], ["nao", "Não guardar nada"]);
    const g = el("div", "opcoes");
    for (const [v, t] of ops) {
      const b = el("button", "opcao" + (s.modo === v ? " escolhida" : ""), t);
      b.type = "button";
      b.onclick = () => { s.modo = v; this.desenharPasta(); this.desenharEstado(); };
      g.append(b);
    }
    cartao.append(g);

    const caixaNome = () => {
      const i = el("input", "caixa");
      i.type = "text"; i.value = s.novaNome || ""; i.setAttribute("aria-label", "Nome da pasta nova");
      i.oninput = () => { s.novaNome = i.value; this.avisoNome(cartao); this.desenharEstado(); cartao.classList.toggle("falta", this.pastaEmFalta()); };
      return i;
    };
    if (s.modo === "aqui" && d.nova) cartao.append(caixaNome());
    if (s.modo === "outra") {
      const sel = el("select", "caixa");
      sel.setAttribute("aria-label", "Pasta do evento");
      const opcao = (v, t) => { const o = el("option", null, t); o.value = v; return o; };
      sel.append(opcao("", "— escolha a pasta —"));
      if (d.candidatas.length) {
        const grupo = el("optgroup"); grupo.label = "Pastas de " + dia;
        for (const p of d.candidatas) grupo.append(opcao(p.nome, p.nome));
        sel.append(grupo);
      }
      const outras = d.pastasDoAno.filter((p) => !d.candidatas.includes(p));
      if (outras.length) {
        const grupo = el("optgroup"); grupo.label = "Outras pastas de " + d.ano;
        for (const p of outras) grupo.append(opcao(p.nome, p.nome));
        sel.append(grupo);
      }
      sel.append(opcao("__nova", "Criar uma pasta nova…"));
      sel.value = s.outra;
      sel.onchange = () => { s.outra = sel.value; this.desenharPasta(); this.desenharEstado(); };
      cartao.append(sel);
      if (s.outra === "__nova") cartao.append(caixaNome());
    }
    cartao.append(el("p", "erro aviso-nome"));

    // Documentos (cada um pode ser tirado)
    if (s.modo !== "nao") {
      const lista = el("div", "docs-pasta");
      lista.append(el("p", "ajuda", "Ao criar a proposta, guardo estes documentos (tire o visto aos que não são deste evento):"));
      a.docs.forEach((doc, k) => {
        const l = el("label", "doc-pasta");
        const c = el("input"); c.type = "checkbox"; c.checked = s.marcados[k];
        c.onchange = () => { s.marcados[k] = c.checked; this.desenharEstado(); cartao.classList.toggle("falta", this.pastaEmFalta()); };
        l.append(c, el("span", null, doc.nome));
        lista.append(l);
      });
      cartao.append(lista);
    }
    if (a.avisos.length) cartao.append(el("p", "ajuda", a.avisos.join("\n")));
    cartao.classList.toggle("falta", this.pastaEmFalta());
    this.avisoNome(cartao);
    return cartao;
  }

  /** Avisos sobre o nome da pasta nova (vazio, já existe, não começa pela data). */
  avisoNome(cartao) {
    const p = cartao.querySelector(".aviso-nome");
    if (!p) return;
    const s = this.escolhaPasta, d = this.arr.destino;
    const comNome = (s.modo === "aqui" && d.nova) || (s.modo === "outra" && s.outra === "__nova");
    let t = "";
    if (comNome) {
      const n = nomePastaValido(s.novaNome);
      if (!n) t = "Escreva o nome da pasta.";
      else if (d.pastasDoAno.some((x) => x.nome.toLowerCase() === n.toLowerCase())) t = "Já existe uma pasta com este nome: guardo lá.";
      else if (!n.startsWith(d.prefixo)) t = "Atenção: o nome não começa pela data do evento (" + d.prefixo + ").";
    }
    p.textContent = t;
  }

  desenharEstado() {
    if (!this.lista || !this.prep) return;
    const falta = this.lista.filter((q) => this.valorValido(q) == null).length;
    const p = this.prep, e = this.estado;
    if (p.bloqueios.length) { e.textContent = "Há um problema a resolver (ver a vermelho)."; e.className = "estado vermelho"; }
    else if (this.pastaEmFalta() && falta === 0 && p.concluido) {
      e.textContent = "Falta escolher a pasta do evento (ou \"Não guardar nada\")."; e.className = "estado ambar";
      this.pronto = false; this.botao.disabled = true; return;
    }
    else if (falta > 0 || !p.concluido) {
      const n = Math.max(falta, 1);
      e.textContent = n === 1 ? "Falta responder a 1 pergunta (marcada com •)." : "Falta responder a " + n + " perguntas (marcadas com •).";
      e.className = "estado ambar";
    } else { e.textContent = "Tudo respondido. Confirme os valores e crie a proposta."; e.className = "estado verde"; }
    this.pronto = p.concluido && falta === 0;
    this.botao.disabled = !this.pronto || this.aCriar;
  }

  // ================================================================== proposta (rascunho; nunca é enviada)

  async criar() {
    clearTimeout(this.temporizador);
    await this.atualizar();
    if (!this.pronto) return;
    this.aCriar = true;
    this.botao.disabled = true;
    this.estado.textContent = "A preparar a proposta…";
    try {
      const proposta = gerarEmailContas(this.prep, this.ctx.cfg, this.ctx.remetente);
      // Primeiro guarda os documentos (o painel pode fechar quando o rascunho se abre).
      let pasta = "";
      if (this.arrumacao) {
        const a = await this.arrumacao;
        if (!a.problema && !this.guardado) {
          const alvo = this.alvoPasta();
          if (alvo === undefined) { this.desenharEstado(); return; }
          if (alvo === null) { pasta = " Os documentos não foram guardados na pasta do evento (escolheu não guardar)."; }
          else {
            this.estado.textContent = "A guardar os documentos na pasta do evento…";
            const escolhidos = a.docs.filter((x, k) => this.escolhaPasta.marcados[k]);
            try {
              const r = await a.guardar(alvo.nome, escolhidos);
              if (a.teste) {
                this.resultadoPasta = ["(Modo de teste: nada foi gravado.) Guardaria em " + caminho(a.destino, alvo.nome) + (alvo.nova ? " (pasta nova)" : "") + ":", ...r];
                pasta = " (Teste: os documentos não foram gravados.)";
              } else {
                this.resultadoPasta = ["Guardado em " + caminho(a.destino, alvo.nome) + ":", ...r];
                pasta = " Documentos guardados na pasta do evento.";
              }
              this.guardado = true;
            } catch (e) {
              this.resultadoPasta = ["Não consegui guardar os documentos na pasta do evento: " + e.message, "Guarde-os à mão."];
              pasta = " Atenção: os documentos NÃO foram guardados na pasta do evento.";
            }
            this.desenharPasta();
          }
        }
      }
      const texto = await this.ctx.criarRascunho(proposta, this.prep);
      this.estado.textContent = (texto || "Proposta aberta. Confira e envie no Outlook (se fechar, fica nos Rascunhos).") + pasta;
      this.estado.className = pasta.includes("NÃO") ? "estado ambar" : "estado verde";
    } catch (err) {
      this.estado.textContent = "Não consegui preparar a proposta: " + err.message;
      this.estado.className = "estado vermelho";
    } finally {
      this.aCriar = false;
      this.botao.disabled = !this.pronto;
    }
  }
}

// ================================================================== auxiliares

function c(obj, k) { return Object.prototype.hasOwnProperty.call(obj, k); }

function erroNumero(q, s) {
  const d = lerDecimal(s);
  if (!d) return "Escreva um número (ex.: 85 ou 0,60).";
  if (d.menor(q.minimo || 0) || (q.maximo && d.maior(q.maximo))) return "Valor fora do intervalo aceite.";
  return null;
}

function valorRegra(r) {
  let s;
  if (r.intervalo) s = r.texto;
  else if (r.valor) {
    const euros = r.iva !== Iva.Desconhecido || r.chave === "sinal";
    s = euros ? r.valor.euros() : r.valor.numero();
    if (r.chave && r.chave.endsWith("_pct")) s += "%";
  } else s = r.texto || "";
  if (r.iva === Iva.Incluido) s += " c/IVA";
  else if (r.iva === Iva.MaisIva) s += " + IVA" + (r.taxaIva ? " " + r.taxaIva.numero() + "%" : "");
  if (r.porPessoa) s += "/pessoa";
  return s;
}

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
