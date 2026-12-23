// Cria rascunhos no correio de quem entrou (Microsoft Graph, "Mail.ReadWrite"). NUNCA envia: não há aqui nenhum pedido de envio.
// O rascunho é uma resposta ao email do cliente, com o texto por cima da conversa anterior e com os anexos.

import { base64 } from "../js/comum.js";

const GRAPH = "https://graph.microsoft.com/v1.0";
const SIMPLES = 2.9 * 1024 * 1024;   // acima disto a Microsoft obriga a mandar o anexo aos bocados
const BOCADO = 10 * 320 * 1024;

export function correioDe(obterToken) {
  async function pedir(url, metodo = "GET", corpo = null, opcoes = {}) {
    const headers = { Authorization: "Bearer " + await obterToken() };
    if (corpo) headers["Content-Type"] = "application/json";
    if (opcoes.texto) headers.Prefer = 'outlook.body-content-type="text"';
    const r = await fetch(GRAPH + url, { method: metodo, headers, body: corpo && JSON.stringify(corpo) });
    if (!r.ok) throw new Error(r.status === 403 ? "a conta não tem autorização para criar rascunhos (Mail.ReadWrite)"
      : r.status === 404 ? "o email já não está onde estava. Feche, carregue em Atualizar e tente outra vez" : "o correio respondeu " + r.status);
    return opcoes.binario ? new Uint8Array(await r.arrayBuffer()) : r.json();
  }
  const msg = (id) => "/me/messages/" + encodeURIComponent(id);
  const pessoas = (l) => l.map((address) => ({ emailAddress: { address } }));

  async function anexar(id, nome, bytes) {
    if (bytes.byteLength < SIMPLES)
      return pedir(msg(id) + "/attachments", "POST", { "@odata.type": "#microsoft.graph.fileAttachment", name: nome, contentBytes: await base64(bytes) });
    const s = await pedir(msg(id) + "/attachments/createUploadSession", "POST", { AttachmentItem: { attachmentType: "file", name: nome, size: bytes.byteLength } });
    for (let i = 0; i < bytes.byteLength; i += BOCADO) {
      const fim = Math.min(i + BOCADO, bytes.byteLength);
      const r = await fetch(s.uploadUrl, { method: "PUT", headers: { "Content-Type": "application/octet-stream", "Content-Range": `bytes ${i}-${fim - 1}/${bytes.byteLength}` }, body: bytes.slice(i, fim) });
      if (!r.ok) throw new Error("o correio respondeu " + r.status);
    }
  }

  return {
    ler: (id) => pedir(msg(id) + "?$select=id,subject,from,receivedDateTime,hasAttachments,body", "GET", null, { texto: true }),
    anexos: async (id) => (await pedir(msg(id) + "/attachments?$select=id,name,size,isInline")).value.filter((a) => !a.isInline),
    conteudo: (id, anexo) => pedir(msg(id) + "/attachments/" + encodeURIComponent(anexo) + "/$value", "GET", null, { binario: true }),

    /**
     * r: { responderA: id da mensagem | null, html, anexos: [{ nome, ler }], para, cc: [endereços] | undefined, assunto }
     * Devolve { id, link, faltam: [nomes dos anexos que não consegui juntar] }.
     */
    async criarRascunho(r) {
      // Os anexos leem-se primeiro: se o SharePoint falhar, não fica um rascunho a meio.
      const ficheiros = await Promise.all((r.anexos || []).map(async (a) => ({ nome: a.nome, bytes: await a.ler() })));
      const campos = {};
      if (r.para && r.para.length) campos.toRecipients = pessoas(r.para);
      if (r.cc) campos.ccRecipients = pessoas(r.cc);
      if (r.assunto) campos.subject = r.assunto;
      let d;
      if (r.responderA) {
        d = await pedir(msg(r.responderA) + "/createReply", "POST");
        const citado = (d.body && d.body.content) || "", corpo = /<body[^>]*>/i.exec(citado);
        const content = corpo ? citado.slice(0, corpo.index + corpo[0].length) + r.html + citado.slice(corpo.index + corpo[0].length) : r.html + citado;
        await pedir(msg(d.id), "PATCH", { ...campos, body: { contentType: "HTML", content } });
      } else d = await pedir("/me/messages", "POST", { ...campos, body: { contentType: "HTML", content: r.html } });
      const faltam = [];
      for (const f of ficheiros) try { await anexar(d.id, f.nome, f.bytes); } catch { faltam.push(f.nome); }
      return { id: d.id, link: endereco(d), faltam };
    },
  };
}

/** Endereço que abre o rascunho já em modo de escrita no Outlook na web. */
function endereco(d) {
  let id = d.id;
  try { id = new URL(d.webLink).searchParams.get("ItemID") || id; } catch { /* sem webLink: serve o id */ }
  id = encodeURIComponent(id);
  return `https://outlook.office.com/mail/deeplink/compose/${id}?ItemID=${id}&exvsurl=1`;
}
