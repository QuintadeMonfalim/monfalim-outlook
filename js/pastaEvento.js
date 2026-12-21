// Pasta de cada evento no SharePoint: "03. Eventos e Clientes\AAAA\AAAA-MM-DD Nomes" — igual ao PastaEvento.cs.
// Encontra a pasta pela data (o resto do nome pode variar); se não existir, cria-a.
// Guarda documentos sem nunca apagar nem substituir: se já existir outro ficheiro com o mesmo nome, acrescenta " (2)".
//
// As pastas são itens da fonte (fonte.js) com, além de nome/pasta/filhos/ler:
//   criarPasta(nome) -> item da pasta nova;  enviar(nome, bytes) -> grava um ficheiro NOVO (falha se já existir).

import { normalizar, ddmmaaaa } from "./texto.js";

/**
 * Encontra (ou prepara o nome de) a pasta do evento desta ficha. Não cria nada.
 * Devolve também o que o funcionário precisa para corrigir: as pastas do ano (pastasDoAno), as do mesmo dia (candidatas),
 * o nome sugerido para uma pasta nova (sugestao) e, se houver várias pastas no dia sem se saber qual é, varias = true.
 */
export async function encontrarDestino(p03, f) {
  const d = { p03, pastaAno: null, ano: null, nome: null, pasta: null, nova: false, problema: null,
              prefixo: null, sugestao: null, pastasDoAno: [], candidatas: [], varias: false };
  if (!p03) { d.problema = "Não encontro a pasta dos eventos (03) no SharePoint."; return d; }
  if (!f || !f.data) { d.problema = "A ficha não tem a data do evento: não sei em que pasta guardar."; return d; }
  d.ano = String(f.data.getFullYear());
  const prefixo = d.prefixo = aaaammdd(f.data);
  d.sugestao = prefixo + " " + nomesDaPasta(f);
  d.pastaAno = (await p03.filhos()).find((x) => x.pasta && x.nome === d.ano) || null;
  d.pastasDoAno = d.pastaAno ? (await d.pastaAno.filhos()).filter((x) => x.pasta).sort((a, b) => a.nome.localeCompare(b.nome)) : [];
  const doDia = d.candidatas = d.pastasDoAno.filter((x) => x.nome.startsWith(prefixo));

  if (doDia.length === 1) { d.pasta = doDia[0]; d.nome = doDia[0].nome; return d; }
  if (doDia.length > 1) {
    // Várias pastas no mesmo dia: escolher a que tem um dos nomes da ficha.
    // Nomes inteiros ("Ana" não conta dentro de "Joana").
    const nomes = primeirosNomes(f).map(normalizar);
    const certas = doDia.filter((p) => { const palavras = normalizar(p.nome).split(/[^a-z0-9]+/); return nomes.some((n) => palavras.includes(n)); });
    if (certas.length === 1) { d.pasta = certas[0]; d.nome = certas[0].nome; return d; }
    d.varias = true;   // o funcionário escolhe
    return d;
  }
  d.nome = d.sugestao;
  d.nova = true;
  return d;
}

/** Ex.: "03. Eventos e Clientes › 2027 › 2027-05-15 Miguel e Francisca (pasta nova)". */
export function descreverDestino(d) {
  if (!d.nome) return "";
  return caminho(d, d.nome) + (d.nova ? " (pasta nova)" : "");
}

/** "03. Eventos e Clientes › 2027 › nome". */
export function caminho(d, nome) {
  return d.p03.nome + " › " + d.ano + (nome ? " › " + nome : "");
}

/** Nome de pasta aceitável: sem caracteres proibidos. Devolve o nome limpo ou null se ficar vazio. */
export function nomePastaValido(nome) {
  const n = limpar(String(nome || ""));
  return n ? n : null;
}

/** Cria a pasta (se preciso) e guarda os documentos [{ nome, conteudo: Uint8Array, descricao }]. Devolve o que aconteceu a cada um. */
export async function guardar(d, docs) {
  if (!d.nome || d.problema) return [];
  return guardarEm(d, d.nome, docs);
}

/**
 * Guarda os documentos na pasta do ano com este nome: usa a que já existir (sem distinguir maiúsculas), senão cria-a
 * (e cria o ano, se faltar). É o que se usa depois de o funcionário confirmar ou corrigir a pasta.
 */
export async function guardarEm(d, nomePasta, docs) {
  const r = [];
  const nome = nomePastaValido(nomePasta);
  if (!nome || !d.p03 || !d.ano) return r;
  let pasta = d.pastasDoAno.find((x) => x.nome.toLowerCase() === nome.toLowerCase()) || null;
  if (!pasta && d.pastaAno) pasta = (await d.pastaAno.filhos()).find((x) => x.pasta && x.nome.toLowerCase() === nome.toLowerCase()) || null;
  if (!pasta) {
    if (!d.pastaAno) d.pastaAno = await d.p03.criarPasta(d.ano);
    pasta = await d.pastaAno.criarPasta(nome);
    d.pastasDoAno.push(pasta);
    r.push("Pasta criada: " + caminho(d, nome));
  }
  d.pasta = pasta; d.nome = pasta.nome; d.nova = false;
  let existentes = (await pasta.filhos()).filter((x) => !x.pasta);
  for (const doc of docs) {
    const nome = limpar(doc.nome);
    const ponto = nome.lastIndexOf(".");
    const base = ponto > 0 ? nome.slice(0, ponto) : nome, ext = ponto > 0 ? nome.slice(ponto) : "";
    let destino = nome, i = 2, igual = false;
    for (;;) {
      const ja = existentes.find((x) => x.nome.toLowerCase() === destino.toLowerCase());
      if (!ja) break;
      if (iguais(new Uint8Array(await ja.ler()), doc.conteudo)) { igual = true; break; }
      destino = base + " (" + i++ + ")" + ext;
    }
    if (igual) { r.push(doc.descricao + ": já lá estava (" + destino + ")"); continue; }
    existentes.push(await pasta.enviar(destino, doc.conteudo));
    r.push(doc.descricao + ": guardado como \"" + destino + "\"");
  }
  return r;
}

/** "Ficha - Miguel Silva e Francisca Costa.docx". */
export function nomeFicha(f, original) {
  const m = /\.[^.\\/]*$/.exec(original || "");
  return "Ficha - " + nomesDaPasta(f) + (m ? m[0] : ".docx");
}

/** "Comprovativo sinal - 2026-03-14.pdf" (data do email). */
export function nomeComprovativo(dataEmail, original) {
  const m = /\.[^.\\/]*$/.exec(original || "");
  return "Comprovativo sinal - " + aaaammdd(dataEmail) + (m ? m[0].toLowerCase() : "");
}

/**
 * Um anexo parece um comprovativo de pagamento? (PDF ou imagem, e o nome do anexo, o assunto ou o texto
 * falam de comprovativo / transferência / pagamento / sinal). Imagens pequenas (assinaturas) não contam.
 */
export function pareceComprovativo(nomeAnexo, tamanho, assunto, corpo) {
  const m = /\.[^.\\/]*$/.exec(nomeAnexo || "");
  const ext = m ? m[0].toLowerCase() : "";
  const pdf = ext === ".pdf";
  const imagem = [".jpg", ".jpeg", ".png", ".heic"].includes(ext);
  if (!pdf && !imagem) return false;
  const n = normalizar(nomeAnexo);
  if (imagem && (tamanho < 30000 || /^image\d+/.test(n))) return false;
  const chaves = ["comprovativ", "transferencia", "pagamento", "sinal", "mbway", "mb way", "talao"];
  return [n, normalizar(assunto || ""), normalizar(corpo || "")].some((t) => chaves.some((c) => t.includes(c)));
}

/** "Joana Devesa e Diogo Lopes" (primeiro e último nome de cada um). */
export function nomesDaPasta(f) {
  const l = [];
  for (const n of [f.nome1, f.nome2]) {
    if (!n || !n.trim()) continue;
    const p = n.trim().split(/ +/);
    l.push(p.length > 1 ? p[0] + " " + p[p.length - 1] : p[0]);
  }
  return l.length ? limpar(l.join(" e ")) : "Evento";
}

/** Junta um documento à lista, se não for igual (byte a byte) a um que já lá está. */
export function juntarSemRepetir(lista, doc) {
  if (!lista.some((d) => iguais(d.conteudo, doc.conteudo))) lista.push(doc);
}

function primeirosNomes(f) {
  return [f.nome1, f.nome2].filter((n) => n && n.trim()).map((n) => n.trim().split(" ")[0]);
}

function limpar(s) {
  // Os mesmos caracteres proibidos do Windows (e do SharePoint).
  return s.replace(/["<>|:*?\\/\u0000-\u001f]/g, "-").trim().replace(/\.+$/, "");
}

function iguais(a, b) {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
}

function aaaammdd(d) {
  return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0");
}
