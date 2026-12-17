// Arranque do painel: lê o email aberto no Outlook, os documentos da Quinta no SharePoint, e mostra o painel.
// Fora do Outlook (testes neste computador): um email de exemplo e a pasta sincronizada, sem criar nada.

import { interpretar } from "./pedido.js";
import { Marcacoes } from "./marcacoes.js";
import { minimosSabado } from "./regras.js";
import { fonteSharePoint, fonteLocal, numerada, recolher } from "./fonte.js";
import { obterToken } from "./auth.js";
import { Painel } from "./painel.js";
import { PainelContas } from "./painelContas.js";
import { hojeSemHoras, normalizar } from "./texto.js";
import { lerFicha } from "./ficha.js";
import { recolherRegras, lerCatalogo } from "./catalogo.js";
import { lerConfiguracao } from "./configuracao.js";
import { anexosEml, deBase64 } from "./eml.js";
import { encontrarDestino, descreverDestino, guardar, nomeFicha, nomeComprovativo, pareceComprovativo, juntarSemRepetir } from "./pastaEvento.js";
import { comprovativosNoCorreio } from "./correio.js";
import { ddmmaaaa } from "./texto.js";

const raiz = document.getElementById("app");

function mensagem(titulo, texto) {
  raiz.innerHTML = "";
  const d = document.createElement("div");
  d.className = "mensagem";
  const h = document.createElement("h1"); h.textContent = titulo;
  const p = document.createElement("p"); p.textContent = texto;
  d.append(h, p);
  raiz.append(d);
}

/** Lê o que o painel precisa dos documentos da Quinta. */
async function lerDocumentos(fonte) {
  const topo = await fonte.raiz();
  const p01 = numerada(topo, "01"), p02 = numerada(topo, "02");
  if (!p01 || !p02) throw new Error("Não encontrei as pastas \"01…\" e \"02…\" no SharePoint (Gestão - Documentos).");
  const [marcacoes, f01, f02, regras] = await Promise.all([
    Marcacoes.lerFicheiros(topo.filter((x) => !x.pasta)),
    p01.filhos().then((l) => l.filter((x) => !x.pasta)),
    p02.filhos().then((l) => l.filter((x) => !x.pasta)),
    recolher(p01).then(minimosSabado).catch(() => null),
  ]);
  return { topo, p01, docs: { marcacoes, f01, f02, minimos: regras, pasta01: p01.nome, pasta02: p02.nome } };
}

/** Lê o que as contas precisam: documentos de regras (pasta 01), o catálogo em vigor e o monfalim.ini. */
async function lerParaContas(lidos) {
  const [documentosRegras, cfg] = await Promise.all([recolherRegras(lidos.p01), lerConfiguracao(lidos.topo)]);
  const catalogo = await lerCatalogo(documentosRegras);
  return { documentosRegras, catalogo, cfg };
}

async function base64(buffer) {
  const url = await new Promise((ok) => { const r = new FileReader(); r.onload = () => ok(r.result); r.readAsDataURL(new Blob([buffer])); });
  return url.slice(url.indexOf(",") + 1);
}

function latin1(bytes) {
  let s = "";
  for (let i = 0; i < bytes.length; i += 8192) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 8192));
  return s;
}

/**
 * Mostra o painel de escolha da resposta; "Fazer as contas" troca para o painel das contas.
 * base = contexto do painel; obterFicha = async () => { nome, bytes } | null; criarRascunho = async (proposta) => texto.
 */
function mostrar(base, lidos, obterFicha, criarRascunho, procurarComprovativos, gravar) {
  const ctx = Object.assign({}, base, {
    abrirContas: async () => {
      const ficheiro = await obterFicha();
      if (!ficheiro) throw new Error("não encontrei a ficha do evento (anexo Word .docx) neste email.");
      const [ficha, contas] = await Promise.all([lerFicha(ficheiro.bytes.buffer.slice(ficheiro.bytes.byteOffset, ficheiro.bytes.byteOffset + ficheiro.bytes.byteLength), ficheiro.nome), lerParaContas(lidos)]);
      const remetente = base.interno ? null : base.emailCliente;
      const arrumacao = prepararArrumacao(lidos, ficha, ficheiro, remetente, procurarComprovativos, gravar);
      new PainelContas(raiz, { ficha, ...contas, remetente, criarRascunho, arrumacao,
        voltar: () => mostrar(base, lidos, obterFicha, criarRascunho, procurarComprovativos, gravar) });
    },
  });
  new Painel(raiz, ctx);
}

/**
 * Prepara (sem gravar nada) a arrumação da ficha e dos comprovativos do sinal na pasta do evento (pasta 03), como no Outlook clássico.
 * procurarComprovativos(enderecos, docs) junta os comprovativos encontrados; gravar = false nos testes (só mostra o que faria).
 */
async function prepararArrumacao(lidos, ficha, ficheiro, remetente, procurarComprovativos, gravar) {
  const d = await encontrarDestino(numerada(lidos.topo, "03"), ficha);
  if (d.problema) return { linhas: ["Não vou guardar a ficha na pasta do evento: " + d.problema], guardar: null };
  const docs = [{ nome: nomeFicha(ficha, ficheiro.nome), conteudo: ficheiro.bytes, descricao: "Ficha" }];
  const enderecos = [...new Set([...ficha.emails, ...(remetente ? [remetente] : [])].map((e) => e.trim().toLowerCase()).filter((e) => e))];
  const avisos = [];
  try { await procurarComprovativos(enderecos, docs); }
  catch (e) { avisos.push("(Não consegui procurar comprovativos no correio: " + e.message + ")"); }
  const linhas = ["Ao criar a proposta, guardo na pasta do evento " + descreverDestino(d) + ":", ...docs.map((x) => "• " + x.nome)];
  if (docs.length === 1 && !avisos.length) linhas.push("(Não encontrei comprovativos de pagamento nos emails dos noivos.)");
  linhas.push(...avisos);
  if (!gravar) linhas.push("(Modo de teste: nada é gravado.)");
  return { linhas, guardar: gravar ? () => guardar(d, docs) : async () => ["(teste: nada foi gravado)"] };
}

// ------------------------------------------------------------------ dentro do Outlook

function obterCorpo(item) {
  return new Promise((ok, falha) => item.body.getAsync(Office.CoercionType.Text, (r) =>
    r.status === Office.AsyncResultStatus.Succeeded ? ok(r.value) : falha(new Error(r.error.message))));
}

function conteudoAnexo(item, id) {
  return new Promise((ok, falha) => item.getAttachmentContentAsync(id, (r) =>
    r.status === Office.AsyncResultStatus.Succeeded ? ok(r.value) : falha(new Error(r.error.message))));
}

/** A ficha (.docx) nos anexos; também dentro de emails reencaminhados como anexo. Só é lida neste computador. */
async function fichaDoEmail(item) {
  const anexos = (item.attachments || []).filter((a) => !a.isInline);
  const docx = anexos.filter((a) => a.attachmentType === "file" && /\.docx$/i.test(a.name || ""));
  const escolhido = docx.find((a) => normalizar(a.name).includes("ficha")) || docx[0];
  if (escolhido) return { nome: escolhido.name, bytes: deBase64((await conteudoAnexo(item, escolhido.id)).content) };
  for (const a of anexos) {
    let texto = null;
    if (a.attachmentType === "item") {
      const c = await conteudoAnexo(item, a.id);
      if (c.format === "eml") texto = c.content;
    } else if (/\.eml$/i.test(a.name || "")) {
      texto = latin1(deBase64((await conteudoAnexo(item, a.id)).content));
    }
    if (!texto) continue;
    const d = anexosEml(texto).find((x) => /\.docx$/i.test(x.nome));
    if (d) return { nome: d.nome, bytes: d.conteudo };
  }
  return null;
}

function promessa(chamar) {
  return new Promise((ok, falha) => chamar((r) => r.status === Office.AsyncResultStatus.Succeeded ? ok(r.value) : falha(new Error(r.error.message))));
}

async function noOutlook() {
  const item = Office.context.mailbox.item;
  if (!item || item.itemType !== Office.MailboxEnums.ItemType.Message) return mensagem("Preparar resposta", "Abra ou selecione o email do cliente e carregue outra vez no botão.");
  mensagem("A preparar…", "A ler o email e os documentos da Quinta no SharePoint.");
  const de = item.from || {};
  const dominio = (s) => (s || "").split("@")[1] || "";
  const interno = !!de.emailAddress && dominio(de.emailAddress).toLowerCase() === dominio(Office.context.mailbox.userProfile.emailAddress).toLowerCase();
  const anexos = (item.attachments || []).filter((a) => !a.isInline);
  const temFicha = anexos.some((a) => /\.docx$/i.test(a.name || ""));
  const anexoEmail = anexos.some((a) => a.attachmentType === "item" || /\.eml$/i.test(a.name || ""));
  const corpo = await obterCorpo(item);
  const lidos = await lerDocumentos(fonteSharePoint(obterToken));
  const comAnexos = Office.context.requirements.isSetSupported("Mailbox", "1.15");
  const lerAnexos = Office.context.requirements.isSetSupported("Mailbox", "1.8");

  const base = {
    pedido: interpretar(item.subject, corpo, hojeSemHoras(), de.displayName),
    nomeCliente: de.displayName, emailCliente: de.emailAddress, assunto: item.subject, interno, temFicha, anexoEmail, ...lidos.docs,
    criarResposta: async (html, anexosResp) => {
      const formulario = { htmlBody: html };
      if (anexosResp.length && comAnexos)
        formulario.attachments = await Promise.all(anexosResp.map(async (a) => ({ type: Office.MailboxEnums.AttachmentType.Base64, name: a.nome, base64file: await base64(await a.ler()) })));
      await promessa((cb) => item.displayReplyFormAsync(formulario, cb));
      if (anexosResp.length && !comAnexos) throw new Error("Este Outlook não deixa juntar anexos automaticamente. Junte à mão: " + anexosResp.map((a) => a.nome).join(", "));
    },
  };

  const obterFicha = async () => {
    if (!lerAnexos) throw new Error("este Outlook não deixa ler os anexos. Use o Outlook clássico para as contas.");
    return fichaDoEmail(item);
  };

  // Proposta das contas: resposta a quem enviou a ficha (se foram os noivos) ou email novo para os noivos. Nunca é enviada.
  const criarRascunho = async (p) => {
    if (p.responder) {
      await promessa((cb) => item.displayReplyFormAsync({ htmlBody: p.corpoHtml }, cb));
      const faltam = p.para.filter((x) => x.toLowerCase() !== (de.emailAddress || "").toLowerCase());
      const juntar = [];
      if (faltam.length) juntar.push("Para: " + faltam.join("; "));
      if (p.cc.length) juntar.push("CC: " + p.cc.join("; "));
      return "Resposta aberta. Confira e envie no Outlook." + (juntar.length ? " Acrescente no rascunho — " + juntar.join(" · ") + "." : "");
    }
    Office.context.mailbox.displayNewMessageForm({ toRecipients: p.para, ccRecipients: p.cc, subject: p.assunto, htmlBody: p.corpoHtml });
    return "Email novo aberto para os noivos. Confira e envie no Outlook (se fechar, fica nos Rascunhos).";
  };

  // Comprovativos: anexos deste email + emails dos noivos na caixa de correio (Graph, só leitura).
  const procurarComprovativos = async (enderecos, docs) => {
    if (lerAnexos) {
      const quando = item.dateTimeCreated ? new Date(item.dateTimeCreated) : new Date();
      for (const a of anexos) {
        if (a.attachmentType !== "file" || !pareceComprovativo(a.name, a.size || 0, item.subject, corpo)) continue;
        const conteudo = deBase64((await conteudoAnexo(item, a.id)).content);
        juntarSemRepetir(docs, { nome: nomeComprovativo(quando, a.name), conteudo, descricao: "Comprovativo de " + ddmmaaaa(quando) });
      }
    }
    if (enderecos.length) await comprovativosNoCorreio(obterToken, enderecos, docs);
  };

  mostrar(base, lidos, obterFicha, criarRascunho, procurarComprovativos, true);
}

// ------------------------------------------------------------------ fora do Outlook (testes neste computador)

async function emTeste() {
  raiz.innerHTML = "";
  const f = document.createElement("form");
  f.className = "teste";
  f.innerHTML = "<h1>Modo de teste</h1><p>Fora do Outlook: usa a pasta sincronizada deste computador e mostra a resposta aqui (não cria nada).</p>" +
    "<label>Nome do remetente<input name='nome' value='Marta Silva'></label>" +
    "<label>Assunto<input name='assunto' value='Pedido de informações casamento'></label>" +
    "<label>Mensagem<textarea name='corpo' rows='6'>Olá, somos a Marta e o Pedro e gostaríamos de saber se têm disponível o dia 15 de maio de 2027 ou algum sábado em junho de 2027, cerca de 120 convidados. Obrigada!</textarea></label>" +
    "<label>Ficha do evento (.docx, opcional — só lida neste computador)<input type='file' name='ficha' accept='.docx'></label>" +
    "<button class='principal'>Abrir o painel</button>";
  raiz.append(f);
  f.onsubmit = async (e) => {
    e.preventDefault();
    const v = Object.fromEntries(new FormData(f));
    const ficheiro = v.ficha && v.ficha.size ? v.ficha : (window.__fichaTeste || null);
    mensagem("A preparar…", "A ler os documentos da pasta sincronizada.");
    try {
      const lidos = await lerDocumentos(fonteLocal());
      const mostrarResultado = (html, linhas) => {
        const w = document.getElementById("resultado") || Object.assign(document.createElement("div"), { id: "resultado" });
        w.innerHTML = "<h2>Rascunho (teste)</h2><p class='anexos'>" + linhas.map((l) => l.replace(/&/g, "&amp;").replace(/</g, "&lt;")).join("<br>") + "</p>" + html;
        document.body.append(w);
      };
      const base = {
        pedido: interpretar(v.assunto, v.corpo, hojeSemHoras(), v.nome),
        nomeCliente: v.nome, emailCliente: "cliente@exemplo.invalid", assunto: v.assunto, interno: false, temFicha: !!ficheiro, anexoEmail: false, ...lidos.docs,
        criarResposta: async (html, anexos) => {
          const tam = await Promise.all(anexos.map(async (a) => a.nome + " (" + Math.round((await a.ler()).byteLength / 1024) + " KB)"));
          mostrarResultado(html, ["Anexos: " + (tam.join(", ") || "nenhum")]);
          window.__ultimaResposta = { html, anexos: tam };
        },
      };
      const obterFicha = async () => ficheiro ? { nome: ficheiro.name, bytes: new Uint8Array(await ficheiro.arrayBuffer()) } : null;
      const criarRascunho = async (p) => {
        mostrarResultado(p.corpoHtml, [(p.responder ? "Resposta" : "Email novo"), "Para: " + p.para.join("; "), "CC: " + p.cc.join("; "), "Assunto: " + p.assunto]);
        window.__ultimaProposta = p;
        return "Proposta mostrada em baixo (teste: nada foi criado).";
      };
      // Testes: não procura no correio e nunca grava (a pasta sincronizada é só para ler).
      mostrar(base, lidos, obterFicha, criarRascunho, async () => {}, false);
    } catch (err) { mensagem("Erro", err.message); }
  };
}

// ------------------------------------------------------------------ arranque

if (!window.Office) emTeste();   // sem a biblioteca do Office (testes sem internet)
else Office.onReady((info) => {
  const fora = info.host !== Office.HostType.Outlook || new URLSearchParams(location.search).has("teste");
  (fora ? emTeste() : noOutlook()).catch((e) => mensagem("Não consegui preparar a resposta", e.message));
});
