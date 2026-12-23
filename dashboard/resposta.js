// O botão "Preparar resposta" dentro do dashboard: os mesmos painéis (js/painel.js e js/painelContas.js), os mesmos modelos e as mesmas contas.
// Só muda o que fala com o Outlook: em vez das funções do suplemento usa-se o Microsoft Graph (rascunho.js). Nunca envia nada.
// Fica numa página própria (dentro de um iframe) porque o painel do botão traz o seu próprio estilo.

import { interpretar } from "../js/pedido.js";
import { fonteSharePoint, fonteLocal, numerada } from "../js/fonte.js";
import { hojeSemHoras, normalizar, ddmmaaaa, chave } from "../js/texto.js";
import { anexosEml } from "../js/eml.js";
import { nomeComprovativo, pareceComprovativo, juntarSemRepetir } from "../js/pastaEvento.js";
import { comprovativosNoCorreio } from "../js/correio.js";
import { lerDocumentos, mostrar, abrirContas, latin1 } from "../js/comum.js";
import { correioDe } from "./rascunho.js";
import { eFicha } from "./dados.js";

const raiz = document.getElementById("app"), feito = document.getElementById("feito");
const el = (tag, cls, texto) => { const e = document.createElement(tag); if (cls) e.className = cls; e.textContent = texto; return e; };
const eDocx = (nome) => /\.docx$/i.test(nome || "");
const eEmail = (a) => a["@odata.type"] === "#microsoft.graph.itemAttachment" || /\.eml$/i.test(a.name || "");
const dominio = (s) => ((s || "").split("@")[1] || "").toLowerCase();

function mensagem(titulo, texto, fechar) {
  const d = el("div", "mensagem", "");
  d.append(el("h1", "", titulo), el("p", "", texto || ""));
  if (fechar) { const b = el("button", "principal", "Fechar"); b.onclick = fechar; d.append(b); }
  raiz.replaceChildren(d);
}

/**
 * o: { x (cliente da lista), modo: "auto" | "rever" | "texto" | "contas", html, anexos e avisos (só em "texto"), resposta: "reserva" | null,
 *      obterToken, conta, teste, criado(), abrirNoOutlook(id) => promessa (null fora do Outlook), abrirRascunho(link) => conseguiu abrir?, fechar() }
 */
window.abrirResposta = (o) => {
  addEventListener("keydown", (e) => { if (e.key === "Escape") o.fechar(); });
  preparar(o).catch((e) => mensagem("Não consegui preparar a resposta", e.message, o.fechar));
};

async function preparar({ x, modo, html, anexos: comAnexos, avisos, resposta, obterToken, conta, teste, criado, abrirNoOutlook, abrirRascunho, fechar }) {
  const correio = correioDe(obterToken);

  async function pronto(r, avisos = []) {
    const notas = [...avisos];
    if (r.faltam.length) notas.push("Não consegui juntar: " + r.faltam.join(", ") + ". Junte à mão antes de enviar.");
    criado();
    // Um site não consegue abrir um email na aplicação do Outlook: abre-se numa janela à parte, e o mesmo rascunho está nos Rascunhos.
    const naApp = !!abrirNoOutlook && await abrirNoOutlook(r.id), aberto = naApp || !abrirNoOutlook && abrirRascunho(r.link);
    const b = el("button", "", naApp ? "Não abriu? Abrir noutra janela" : aberto ? "Abrir outra vez" : "Abrir o rascunho");
    b.onclick = () => abrirRascunho(r.link);
    feito.replaceChildren(el("strong", "", "Rascunho criado. Nada foi enviado."),
      el("p", "", (naApp ? "Pedi ao Outlook para o abrir." : aberto ? "Abriu numa janela à parte." : "A janela não abriu sozinha: carregue no botão.") + " Também está na pasta Rascunhos da aplicação do Outlook. Junte a assinatura, confira e envie."), ...notas.map((t) => el("p", "alerta", t)), b);
    feito.hidden = false;
    b.focus();
  }

  if (modo === "texto") {
    mensagem("A criar o rascunho…");
    const alvo = ["follow", "sinal"].includes(x.etapa) ? x.nossa : x.mensagem;
    const r = await correio.criarRascunho({ responderA: alvo.id, para: alvo.para, html, anexos: comAnexos });
    raiz.replaceChildren();
    return await pronto(r, x.etapa === "recibo" ? ["Falta juntar o recibo ao rascunho."] : avisos);
  }

  mensagem("A preparar…", "A ler o email e os documentos da Quinta no SharePoint.");
  const documentos = lerDocumentos(teste ? fonteLocal("/local") : fonteSharePoint(obterToken));
  documentos.catch(() => {});   // o erro mostra-se mais abaixo, no await

  let email = null, anexos = [];   // o email aberto, como no botão
  async function lerEmail(id) {
    const m = await correio.ler(id);
    return { id, assunto: m.subject || "", corpo: (m.body && m.body.content) || "", quando: new Date(m.receivedDateTime), nome: m.from?.emailAddress?.name || "", de: m.from?.emailAddress?.address || "",
      anexos: m.hasAttachments ? await correio.anexos(id) : [] };
  }

  /** A ficha (.docx) nos anexos; também dentro de emails reencaminhados como anexo. */
  async function fichaDoEmail() {
    const docx = anexos.filter((a) => !eEmail(a) && eDocx(a.name)), a = docx.find((y) => normalizar(y.name).includes("ficha")) || docx[0];
    if (a) return { nome: a.name, bytes: await correio.conteudo(email.id, a.id) };
    for (const e of anexos.filter(eEmail)) {
      const d = anexosEml(latin1(await correio.conteudo(email.id, e.id))).find((y) => eDocx(y.nome));
      if (d) return { nome: d.nome, bytes: d.conteudo };
    }
    return null;
  }

  /** Comprovativos: anexos deste email e emails dos noivos na caixa de correio, como no botão. */
  async function procurarComprovativos(enderecos, docs) {
    for (const a of anexos) {
      if (eEmail(a) || !pareceComprovativo(a.name, a.size || 0, email.assunto, email.corpo)) continue;
      juntarSemRepetir(docs, { nome: nomeComprovativo(email.quando, a.name), conteudo: await correio.conteudo(email.id, a.id), descricao: "Comprovativo de " + ddmmaaaa(email.quando) });
    }
    if (enderecos.length) await comprovativosNoCorreio(obterToken, enderecos, docs);
  }

  /** Proposta das contas: resposta a quem enviou a ficha (se foram os noivos) ou email novo. O assunto leva sempre a data do casamento. */
  async function rascunhoContas(p) {
    await pronto(await correio.criarRascunho({ responderA: p.responder && email ? email.id : null, para: p.para, cc: p.cc, assunto: p.assunto, html: p.corpoHtml }));
    return "Rascunho das contas criado. Confira e envie no Outlook.";
  }

  if (modo === "contas") {
    const lidos = await documentos;
    let ficheiro = await fichaDaPasta(lidos, x);
    // Um email dos noivos com a ficha, se a pasta não a tiver ou se for mais recente.
    for (const id of x.comFicha) {
      const m = await lerEmail(id);
      if (ficheiro && m.quando <= ficheiro.quando) break;
      const antes = [email, anexos];
      email = m; anexos = m.anexos;
      const f = await fichaDoEmail();
      if (f && (/ficha/.test(normalizar(f.nome)) || !ficheiro)) { ficheiro = { ...f, aviso: `Ficha usada: "${f.nome}", do email de ${ddmmaaaa(m.quando)}.` }; break; }
      [email, anexos] = antes;
    }
    if (!ficheiro) throw new Error("Não encontrei a ficha preenchida em Word (.docx), nem na pasta do evento nem nos emails com anexos deste casamento. Guarde-a na pasta do evento e tente outra vez.");
    const base = { interno: !email || dominio(email.de) === dominio(conta), emailCliente: email && email.de };
    await abrirContas(raiz, base, lidos, async () => ficheiro, rascunhoContas, procurarComprovativos, !teste, null);
    return;
  }

  const alvo = x.mensagem;
  email = await lerEmail(alvo.id);
  anexos = email.anexos;
  const lidos = await documentos;
  // Nos avisos do Casamentos.pt, e quando a última mensagem é nossa, vale o que a lista já sabe do cliente.
  const daLista = alvo.portal || alvo.para;
  const nome = daLista ? x.nome : email.nome, assunto = daLista ? x.pedidoAssunto : email.assunto, para = alvo.para ? alvo.para[0] : email.de;
  let painel = null;
  const base = {
    pedido: interpretar(assunto, alvo.para ? "" : daLista ? x.pedidoTexto : email.corpo, hojeSemHoras(), nome), nomeCliente: nome, emailCliente: para, assunto,
    interno: !alvo.para && dominio(email.de) === dominio(conta), temFicha: anexos.some((a) => eDocx(a.name)), anexoEmail: anexos.some(eEmail), ...lidos.docs,
    criarResposta: async (corpo, juntar) => {
      const r = await correio.criarRascunho({ responderA: email.id, para: alvo.para, html: corpo, anexos: juntar });
      const notas = painel ? painel.avisos : [];
      raiz.replaceChildren();
      await pronto(r, notas);
    },
  };
  painel = mostrar(raiz, base, lidos, fichaDoEmail, rascunhoContas, procurarComprovativos, !teste);
  if (resposta && !base.temFicha && painel.valores.RESPOSTA !== resposta) { painel.valores.RESPOSTA = resposta; painel.atualizar(); }
  // Se o botão não teria nada para perguntar nem para avisar, cria logo o rascunho. A reserva confirma-se sempre.
  const perguntas = [...painel.cartoes.keys()].filter((c) => c !== "RESPOSTA");
  if (modo === "auto" && ["ementas", "ficha"].includes(painel.resposta) && !painel.botao.disabled && !painel.avisos.length && !perguntas.length) await painel.criar();
}

/** A ficha em Word guardada na pasta do evento (a mais recente), ou null. */
async function fichaDaPasta(lidos, x) {
  const k = chave(x.evento), p03 = numerada(lidos.topo, "03");
  const ano = p03 && (await p03.filhos()).find((p) => p.pasta && p.nome === k.slice(0, 4));
  const pastas = ano ? (await ano.filhos()).filter((p) => p.pasta && p.nome.startsWith(k)) : [];
  if (pastas.length !== 1) return null;   // nenhuma, ou várias no mesmo dia: não se adivinha
  const f = (await pastas[0].filhos()).filter((y) => !y.pasta && eDocx(y.nome) && eFicha(y.nome)).sort((a, b) => b.modificado - a.modificado);
  if (!f.length) return null;
  return { nome: f[0].nome, bytes: new Uint8Array(await f[0].ler()), daPasta: true, quando: f[0].modificado,
    aviso: `Ficha usada: "${f[0].nome}", da pasta do evento, modificada em ${ddmmaaaa(f[0].modificado)}.` + (f.length > 1 ? ` Há ${f.length} fichas na pasta: confirme se é esta.` : "") };
}
