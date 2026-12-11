// Arranque do painel: lê o email aberto no Outlook, os documentos da Quinta no SharePoint, e mostra o painel.
// Fora do Outlook (testes neste computador): um email de exemplo e a pasta sincronizada, sem criar nada.

import { interpretar } from "./pedido.js";
import { Marcacoes } from "./marcacoes.js";
import { minimosSabado } from "./regras.js";
import { fonteSharePoint, fonteLocal, numerada, recolher } from "./fonte.js";
import { obterToken } from "./auth.js";
import { Painel } from "./painel.js";
import { hojeSemHoras } from "./texto.js";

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
  return { marcacoes, f01, f02, minimos: regras, pasta01: p01.nome, pasta02: p02.nome };
}

async function base64(buffer) {
  const url = await new Promise((ok) => { const r = new FileReader(); r.onload = () => ok(r.result); r.readAsDataURL(new Blob([buffer])); });
  return url.slice(url.indexOf(",") + 1);
}

// ------------------------------------------------------------------ dentro do Outlook

function obterCorpo(item) {
  return new Promise((ok, falha) => item.body.getAsync(Office.CoercionType.Text, (r) =>
    r.status === Office.AsyncResultStatus.Succeeded ? ok(r.value) : falha(new Error(r.error.message))));
}

async function noOutlook() {
  const item = Office.context.mailbox.item;
  if (!item || item.itemType !== Office.MailboxEnums.ItemType.Message) return mensagem("Preparar resposta", "Abra ou selecione o email do cliente e carregue outra vez no botão.");
  mensagem("A preparar…", "A ler o email e os documentos da Quinta no SharePoint.");
  const de = item.from || {};
  const dominio = (s) => (s || "").split("@")[1] || "";
  const interno = !!de.emailAddress && dominio(de.emailAddress).toLowerCase() === dominio(Office.context.mailbox.userProfile.emailAddress).toLowerCase();
  const temFicha = (item.attachments || []).some((a) => /\.docx$/i.test(a.name || ""));
  const corpo = await obterCorpo(item);
  const docs = await lerDocumentos(fonteSharePoint(obterToken));
  const comAnexos = Office.context.requirements.isSetSupported("Mailbox", "1.15");

  new Painel(raiz, {
    pedido: interpretar(item.subject, corpo, hojeSemHoras(), de.displayName),
    nomeCliente: de.displayName, emailCliente: de.emailAddress, assunto: item.subject, interno, temFicha, ...docs,
    criarResposta: async (html, anexos) => {
      const formulario = { htmlBody: html };
      if (anexos.length && comAnexos)
        formulario.attachments = await Promise.all(anexos.map(async (a) => ({ type: Office.MailboxEnums.AttachmentType.Base64, name: a.nome, base64file: await base64(await a.ler()) })));
      await new Promise((ok, falha) => item.displayReplyFormAsync(formulario, (r) =>
        r.status === Office.AsyncResultStatus.Succeeded ? ok() : falha(new Error(r.error.message))));
      if (anexos.length && !comAnexos) throw new Error("Este Outlook não deixa juntar anexos automaticamente. Junte à mão: " + anexos.map((a) => a.nome).join(", "));
    },
  });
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
    "<label><input type='checkbox' name='ficha'> O email traz uma ficha (.docx)</label><button class='principal'>Abrir o painel</button>";
  raiz.append(f);
  f.onsubmit = async (e) => {
    e.preventDefault();
    const v = Object.fromEntries(new FormData(f));
    mensagem("A preparar…", "A ler os documentos da pasta sincronizada.");
    try {
      const docs = await lerDocumentos(fonteLocal());
      new Painel(raiz, {
        pedido: interpretar(v.assunto, v.corpo, hojeSemHoras(), v.nome),
        nomeCliente: v.nome, emailCliente: "cliente@exemplo.invalid", assunto: v.assunto, interno: false, temFicha: !!v.ficha, ...docs,
        criarResposta: async (html, anexos) => {
          const tam = await Promise.all(anexos.map(async (a) => a.nome + " (" + Math.round((await a.ler()).byteLength / 1024) + " KB)"));
          const w = document.getElementById("resultado") || Object.assign(document.createElement("div"), { id: "resultado" });
          w.innerHTML = "<h2>Rascunho (teste)</h2><p class='anexos'>Anexos: " + (tam.join(", ") || "nenhum") + "</p>" + html;
          document.body.append(w);
          window.__ultimaResposta = { html, anexos: tam };
        },
      });
    } catch (err) { mensagem("Erro", err.message); }
  };
}

// ------------------------------------------------------------------ arranque

if (!window.Office) emTeste();   // sem a biblioteca do Office (testes sem internet)
else Office.onReady((info) => {
  const fora = info.host !== Office.HostType.Outlook || new URLSearchParams(location.search).has("teste");
  (fora ? emTeste() : noOutlook()).catch((e) => mensagem("Não consegui preparar a resposta", e.message));
});
