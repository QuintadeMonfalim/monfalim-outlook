// Leitor de documentos Word (.docx) no navegador, sem bibliotecas: um .docx é um ZIP com XML dentro.
// Igual ao LeitorDocx.cs do programa clássico: blocos = parágrafos ou linhas de tabela.

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

/** Lê um ficheiro de dentro de um ZIP (ArrayBuffer). Devolve um Uint8Array, ou null se não existir. */
export async function lerDoZip(buffer, nomeProcurado) {
  const v = new DataView(buffer);
  // Fim do diretório central: assinatura 0x06054b50, nos últimos 64 KB
  let fim = -1;
  for (let i = buffer.byteLength - 22; i >= Math.max(0, buffer.byteLength - 65557); i--) {
    if (v.getUint32(i, true) === 0x06054b50) { fim = i; break; }
  }
  if (fim < 0) throw new Error("Não é um ficheiro ZIP/Word válido.");
  const total = v.getUint16(fim + 10, true);
  let p = v.getUint32(fim + 16, true);
  const dec = new TextDecoder("utf-8");
  for (let k = 0; k < total; k++) {
    if (v.getUint32(p, true) !== 0x02014b50) throw new Error("Diretório do ZIP inválido.");
    const metodo = v.getUint16(p + 10, true);
    const comprimido = v.getUint32(p + 20, true);
    const lenNome = v.getUint16(p + 28, true), lenExtra = v.getUint16(p + 30, true), lenCom = v.getUint16(p + 32, true);
    const local = v.getUint32(p + 42, true);
    const nome = dec.decode(new Uint8Array(buffer, p + 46, lenNome));
    p += 46 + lenNome + lenExtra + lenCom;
    if (nome !== nomeProcurado) continue;
    const ini = local + 30 + v.getUint16(local + 26, true) + v.getUint16(local + 28, true);
    const dados = new Uint8Array(buffer, ini, comprimido);
    if (metodo === 0) return dados.slice();
    if (metodo !== 8) throw new Error("Compressão do ZIP não suportada (" + metodo + ").");
    const fluxo = new Blob([dados]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
    return new Uint8Array(await new Response(fluxo).arrayBuffer());
  }
  return null;
}

/**
 * Lê um .docx. Devolve { blocos: [{ celulas: [..], emTabela, tabela, texto }], paragrafos: [..] }.
 * Para parágrafos, uma célula só. Para linhas de tabela, uma entrada por célula.
 */
export async function lerDocx(buffer) {
  const xml = await lerDoZip(buffer, "word/document.xml");
  if (!xml) throw new Error("Não é um documento Word (.docx) válido: falta word/document.xml.");
  const doc = new DOMParser().parseFromString(new TextDecoder("utf-8").decode(xml), "application/xml");
  if (doc.getElementsByTagName("parsererror").length) throw new Error("O documento Word está danificado.");
  const r = { blocos: [], paragrafos: [] };
  const body = doc.getElementsByTagNameNS(W, "body")[0];
  const estado = { tabela: 0 };
  if (body) percorrer(body, r, estado);
  return r;
}

function bloco(celulas, emTabela, tabela) {
  return { celulas, emTabela, tabela, get texto() { return this.celulas.join(" | "); } };
}

function filhos(n, nome) {
  const r = [];
  for (const c of n.childNodes) if (c.namespaceURI === W && c.localName === nome) r.push(c);
  return r;
}

function percorrer(pai, r, estado) {
  for (const n of pai.childNodes) {
    if (n.namespaceURI !== W) continue;
    if (n.localName === "p") {
      const t = textoParagrafo(n);
      r.blocos.push(bloco([t], false, 0));
      r.paragrafos.push(t);
    } else if (n.localName === "tbl") {
      const esta = ++estado.tabela;
      for (const tr of filhos(n, "tr")) {
        const celulas = [];
        for (const tc of filhos(tr, "tc")) {
          const partes = [];
          for (const p of tc.getElementsByTagNameNS(W, "p")) {
            const t = textoParagrafo(p);
            r.paragrafos.push(t);
            if (t.trim().length > 0) partes.push(t.trim());
          }
          celulas.push(partes.join(" / "));
        }
        r.blocos.push(bloco(celulas, true, esta));
      }
    } else if (n.localName === "sdt" || n.localName === "sdtContent" || n.localName === "customXml") {
      percorrer(n, r, estado);
    }
  }
}

function textoParagrafo(p) {
  const partes = [];
  juntar(p, partes);
  return partes.join("");
}

function juntar(n, partes) {
  for (const c of n.childNodes) {
    if (c.nodeType !== 1) continue;
    if (c.namespaceURI === W) {
      switch (c.localName) {
        case "t": partes.push(c.textContent); continue;
        case "tab": partes.push("\t"); continue;
        case "br": case "cr": partes.push(" / "); continue;
        case "noBreakHyphen": partes.push("-"); continue;
        case "del": case "instrText": continue;   // texto apagado (revisões) e códigos de campo
      }
    }
    if (c.childNodes.length) juntar(c, partes);
  }
}

/** Parágrafos de um modelo de email (linhas de tabela juntas com espaços), como RespostaPedido.LerModelo. */
export async function lerModelo(buffer) {
  const d = await lerDocx(buffer);
  return d.blocos.map((b) => b.emTabela ? b.celulas.map((s) => (s || "").trim()).filter((s) => s.length > 0).join(" ") : (b.texto || ""));
}
