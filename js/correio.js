// Comprovativos de pagamento na caixa de correio (Microsoft Graph, permissão "Mail.Read" delegada):
// procura emails enviados pelos noivos (endereços da ficha e quem enviou este email) com anexos que pareçam comprovativos.
// Igual ao Fluxo.Comprovativos do programa clássico. Só lê; os anexos vão diretamente para a pasta do evento.

import { pareceComprovativo, nomeComprovativo, juntarSemRepetir } from "./pastaEvento.js";
import { ddmmaaaa } from "./texto.js";

const GRAPH = "https://graph.microsoft.com/v1.0";
const MAXIMO_POR_ENDERECO = 300;   // como no programa clássico

export async function comprovativosNoCorreio(obterToken, enderecos, docs) {
  async function pedir(url, binario) {
    const r = await fetch(url.startsWith("http") ? url : GRAPH + url, {
      headers: { Authorization: "Bearer " + await obterToken(), Prefer: "outlook.body-content-type=\"text\"" } });
    if (!r.ok) throw new Error("O correio respondeu " + r.status + (r.status === 403 ? " (sem autorização para ler o correio)" : ""));
    return binario ? new Uint8Array(await r.arrayBuffer()) : r.json();
  }
  for (const e of enderecos) {
    const filtro = "from/emailAddress/address eq '" + e.replace(/'/g, "''") + "'";
    let url = "/me/messages?$filter=" + encodeURIComponent(filtro) + "&$select=id,subject,receivedDateTime,hasAttachments,body&$top=50";
    let vistos = 0;
    while (url && vistos < MAXIMO_POR_ENDERECO) {
      const j = await pedir(url);
      for (const m of j.value) {
        vistos++;
        if (!m.hasAttachments) continue;
        const anexos = (await pedir("/me/messages/" + m.id + "/attachments?$select=id,name,size")).value;
        const quando = new Date(m.receivedDateTime);
        for (const a of anexos) {
          if (a["@odata.type"] !== "#microsoft.graph.fileAttachment") continue;
          if (!pareceComprovativo(a.name, a.size || 0, m.subject, m.body && m.body.content)) continue;
          const conteudo = await pedir("/me/messages/" + m.id + "/attachments/" + a.id + "/$value", true);
          juntarSemRepetir(docs, { nome: nomeComprovativo(quando, a.name), conteudo, descricao: "Comprovativo de " + ddmmaaaa(quando) });
        }
      }
      url = j["@odata.nextLink"] || null;
    }
  }
  return docs;
}
