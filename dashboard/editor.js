// A caixa onde se altera a resposta. No ecrã fica só o texto; para o Outlook volta a levar a letra dos modelos da Quinta.
// Só passam parágrafos, negrito, itálico, sublinhado e ligações: o resto do que se cole ou escreva fica em texto simples.

const SIMPLES = { B: "b", STRONG: "b", I: "i", EM: "i", U: "u" };
const BLOCO = /^(P|DIV|LI|UL|OL|H[1-6]|BLOCKQUOTE)$/;
const esc = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** Os parágrafos de um elemento, já limpos: [html de cada um]. */
function paragrafos(raiz) {
  const l = []; let atual = "";
  const fecha = (sempre) => { if (atual.trim() || sempre) l.push(atual.replace(/^[ \n]+|[ \n]+$/g, "")); atual = ""; };
  const dentro = (n) => {
    if (n.nodeType === 3) return esc(n.data.replace(/\s*\n\s*/g, " "));
    if (n.nodeType !== 1) return "";
    const t = [...n.childNodes].map(dentro).join("");
    if (n.tagName === "BR") return "\n";
    if (SIMPLES[n.tagName] && t) return `<${SIMPLES[n.tagName]}>${t}</${SIMPLES[n.tagName]}>`;
    if (n.tagName === "A" && /^(https?:|mailto:|tel:)/i.test(n.getAttribute("href") || "")) return `<a href="${esc(n.getAttribute("href"))}">${t}</a>`;
    return t;
  };
  const anda = (e) => {
    for (const n of e.childNodes) {
      if (n.nodeType === 1 && /^(SCRIPT|STYLE)$/.test(n.tagName)) continue;
      if (n.nodeType === 1 && BLOCO.test(n.tagName)) {
        fecha();
        if ([...n.children].some((c) => BLOCO.test(c.tagName))) { anda(n); fecha(); }
        else { atual = dentro(n).replace(/\n$/, ""); fecha(true); }
      } else if (n.nodeType === 3 && !n.data.replace(/[ \r\n]/g, "")) { if (atual) atual += " "; }
      else atual += dentro(n);
    }
  };
  anda(raiz); fecha();
  return l.flatMap((x) => /<[abiu][ >]/.test(x) ? [x.replace(/\n/g, "<br>")] : x.split("\n"));
}
const ler = (html) => new DOMParser().parseFromString(html, "text/html").body;
const vazio = (t) => !t.replace(/&nbsp;|\u00a0|<br>/g, "").trim();

/** Do modelo para o ecrã: sem estilos. */
export const paraEditar = (html) => paragrafos(ler(html)).map((t) => `<p>${vazio(t) ? "<br>" : t}</p>`).join("");

/** Do ecrã para o Outlook, com a letra que o modelo tem. */
export function paraEmail(raiz, modelo) {
  const m = ler(modelo), p = m.querySelector("p"), s = m.querySelector("p span");
  const estilo = (e) => { const v = e && e.getAttribute("style"); return v ? ` style="${esc(v)}"` : ""; };
  return paragrafos(raiz).map((t) => `<p${estilo(p)}><span${estilo(s)}>${vazio(t) ? "&nbsp;" : t}</span></p>\r\n`).join("");
}

export const soTexto = (html) => paragrafos(ler(html)).map((t) => vazio(t) ? "" : ler(t.replace(/<br>/g, "\n")).textContent).join("\n").trim();
