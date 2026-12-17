// De onde vêm os documentos da Quinta: o SharePoint (através do Microsoft Graph), ou,
// nos testes neste computador, a pasta sincronizada (através do servidor local de testes).
// Cada ficheiro: { nome, pasta: bool, modificado: Date, ler: async () => ArrayBuffer, filhos: async () => [...] }

import { CONFIG } from "./config.js";
import { normalizar } from "./texto.js";

const GRAPH = "https://graph.microsoft.com/v1.0";

/** SharePoint, com um token do Microsoft Graph (pedido por obterToken). */
export function fonteSharePoint(obterToken) {
  let drive = null;
  async function pedir(url, metodo = "GET", corpo = null, tipo = null) {
    const headers = { Authorization: "Bearer " + await obterToken() };
    if (tipo) headers["Content-Type"] = tipo;
    const r = await fetch(url.startsWith("http") ? url : GRAPH + url, { method: metodo, headers, body: corpo });
    if (!r.ok) throw new Error("O SharePoint respondeu " + r.status + (r.status === 403 ? " (sem autorização)" : r.status === 404 ? " (não encontrado)" :
      r.status === 409 ? " (já existe um ficheiro ou pasta com esse nome)" : ""));
    return r.json();
  }
  async function idDrive() {
    if (!drive) drive = (await pedir("/sites/" + CONFIG.site + ":/drive?$select=id")).id;
    return drive;
  }
  function item(d, x) {
    return {
      nome: x.name,
      pasta: !!x.folder,
      modificado: new Date(x.lastModifiedDateTime),
      filhos: () => listar("/drives/" + d + "/items/" + x.id + "/children"),
      ler: async () => {
        const i = await pedir("/drives/" + d + "/items/" + x.id);
        const r = await fetch(i["@microsoft.graph.downloadUrl"]);
        if (!r.ok) throw new Error("Não consegui descarregar " + x.name + " (" + r.status + ")");
        return r.arrayBuffer();
      },
      // Escrita (só pastas de eventos). "fail": nunca substitui nada que já exista.
      criarPasta: async (nome) => item(d, await pedir("/drives/" + d + "/items/" + x.id + "/children", "POST",
        JSON.stringify({ name: nome, folder: {}, "@microsoft.graph.conflictBehavior": "fail" }), "application/json")),
      enviar: async (nome, bytes) => item(d, await pedir("/drives/" + d + "/items/" + x.id + ":/" + encodeURIComponent(nome) +
        ":/content?@microsoft.graph.conflictBehavior=fail", "PUT", bytes, "application/octet-stream")),
    };
  }
  async function listar(url) {
    const d = await idDrive();
    const r = [];
    let proximo = url + "?$select=id,name,folder,file,lastModifiedDateTime&$top=999";
    while (proximo) {
      const j = await pedir(proximo);
      for (const x of j.value) r.push(item(d, x));
      proximo = j["@odata.nextLink"] || null;
    }
    return r;
  }
  return { descricao: "SharePoint", raiz: async () => listar("/drives/" + await idDrive() + "/root/children") };
}

/** Pasta sincronizada neste computador, servida pelo servidor de testes (testes/servidor.ps1). */
export function fonteLocal(base = "/local") {
  function item(caminho, x) {
    const c = caminho ? caminho + "/" + x.nome : x.nome;
    return {
      nome: x.nome,
      pasta: x.pasta,
      modificado: new Date(x.modificado),
      filhos: () => listar(c),
      ler: async () => {
        const r = await fetch(base + "/ler?p=" + encodeURIComponent(c));
        if (!r.ok) throw new Error("Não consegui ler " + c);
        return r.arrayBuffer();
      },
    };
  }
  async function listar(caminho) {
    const r = await fetch(base + "/filhos?p=" + encodeURIComponent(caminho));
    if (!r.ok) throw new Error("Não consegui listar " + caminho);
    return (await r.json()).map((x) => item(caminho, x));
  }
  return { descricao: "pasta local (testes)", raiz: () => listar("") };
}

/** Subpasta cujo nome começa por "01", "02", ... (null se não houver). */
export function numerada(itens, numero) {
  return itens.find((x) => x.pasta && x.nome.startsWith(numero) && (x.nome.length === numero.length || !/\d/.test(x.nome[numero.length]))) || null;
}

/** Todos os ficheiros de uma pasta e subpastas (até 4 níveis), sem as pastas de arquivo ("Versões Antigas"). */
export async function recolher(pasta, nivel = 0) {
  if (nivel > 4) return [];
  const r = [];
  for (const x of await pasta.filhos()) {
    if (!x.pasta) r.push(x);
    else if (!normalizar(x.nome).includes("antig")) r.push(...await recolher(x, nivel + 1));
  }
  return r;
}
