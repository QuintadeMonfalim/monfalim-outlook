// Leitor simples de emails em formato .eml (MIME): anexos em base64 — igual ao LeitorEml.cs do programa clássico.
// Usado para a ficha que vem dentro de um email reencaminhado como anexo.

/** texto = o email inteiro (um carácter por byte). Devolve [{ nome, tipo, conteudo: Uint8Array }]. */
export function anexosEml(texto) {
  const s = texto;
  const anexos = [];
  for (const ct0 of s.matchAll(/^Content-Type:/gim)) {
    const resto = s.slice(ct0.index);
    const branco = /\r?\n\r?\n/.exec(resto);
    if (!branco) continue;
    const h = resto.slice(0, branco.index);
    const ini = ct0.index + branco.index + branco[0].length;
    const nome = nomeAnexo(h);
    const base64 = /Content-Transfer-Encoding:\s*base64/i.test(h);
    if (nome == null || !base64) continue;
    if (!/Content-Disposition:\s*attachment/i.test(h) && !/\.docx$/i.test(nome)) continue;

    let b64 = "", pos = ini;
    while (pos < s.length) {
      let fl = s.indexOf("\n", pos);
      if (fl < 0) fl = s.length;
      const linha = s.slice(pos, fl).trim();
      if (linha.length === 0 || linha.startsWith("--")) break;
      b64 += linha;
      pos = fl + 1;
    }
    const ct = /Content-Type:\s*([^;\s]+)/i.exec(h);
    try { anexos.push({ nome, tipo: ct ? ct[1] : "", conteudo: deBase64(b64) }); } catch { /* base64 inválido: ignora */ }
  }
  return anexos;
}

export function deBase64(b64) {
  const bin = atob(b64.replace(/\s+/g, ""));
  const r = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) r[i] = bin.charCodeAt(i);
  return r;
}

function nomeAnexo(h) {
  const hh = h.replace(/\r?\n[ \t]+/g, " ");
  let m = /filename\*=([^';]*)'[^']*'([^;\r\n]+)/i.exec(hh);
  if (m) return descodificarPercentagem(m[2].trim().replace(/^"|"$/g, ""), m[1] || "utf-8");
  m = /filename="([^"]+)"/i.exec(hh) || /filename=([^;\s]+)/i.exec(hh) || /name="([^"]+)"/i.exec(hh) || /\bname=([^;\s]+)/i.exec(hh);
  return m ? descodificarPalavras(m[1]) : null;
}

function decodificador(nome) {
  try { return new TextDecoder(nome.trim()); } catch { return new TextDecoder("utf-8"); }
}

function descodificarPercentagem(s, charset) {
  const b = [];
  for (let i = 0; i < s.length; i++) {
    if (s[i] === "%" && i + 2 < s.length) { b.push(parseInt(s.substr(i + 1, 2), 16)); i += 2; }
    else b.push(s.charCodeAt(i) & 255);
  }
  return decodificador(charset).decode(Uint8Array.from(b));
}

/** RFC 2047: =?utf-8?Q?...?= e =?utf-8?B?...?= */
function descodificarPalavras(s) {
  let r = s.replace(/\?=\s+=\?/g, "?==?");
  r = r.replace(/=\?([^?]+)\?([QqBb])\?([^?]*)\?=/g, (todo, cs, tipo, dados) => {
    const dec = decodificador(cs);
    if (tipo.toUpperCase() === "B") { try { return dec.decode(deBase64(dados)); } catch { return todo; } }
    const b = [];
    for (let i = 0; i < dados.length; i++) {
      const c = dados[i];
      if (c === "_") b.push(32);
      else if (c === "=" && i + 2 < dados.length) { b.push(parseInt(dados.substr(i + 1, 2), 16)); i += 2; }
      else b.push(c.charCodeAt(0) & 255);
    }
    return dec.decode(Uint8Array.from(b));
  });
  // Cabeçalhos em UTF-8 "cru" (sem codificação) chegam aqui como Latin-1.
  if (/[ÂÃ][\u0080-¿]/.test(r)) {
    try { r = new TextDecoder("utf-8", { fatal: true }).decode(Uint8Array.from([...r].map((c) => c.charCodeAt(0) & 255))); } catch { /* fica como está */ }
  }
  return r;
}
