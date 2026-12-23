// Área "Email" do ecrã: as sete listas, o detalhe com a sugestão de resposta e o que foi corrigido à mão.
// As correções guardam-se só neste browser (sem nomes nem textos) e valem até o cliente voltar a escrever.

import { chave, data, diasNoMes, MESES, capitalizar, diaDaSemana } from "../js/texto.js";
import { estadoDoDia } from "./dados.js";
import { entre, PRAZO, DIAS_CONTAS, PRAZO_CONTAS } from "./correio.js";
import { sugerir, comLetra } from "./sugestao.js";
import { paraEditar, paraEmail, soTexto } from "./editor.js";

const $ = (i) => document.getElementById(i);
const esc = (s) => String(s).replace(/[&<>"']/g, (c) => "&#" + c.charCodeAt(0) + ";");
const extenso = (d) => `${d.getDate()} de ${MESES[d.getMonth()]} de ${d.getFullYear()}`;
const longa = (d) => `${diaDaSemana(d)}, ${extenso(d)}`;
const haDias = (d) => d <= 0 ? "Hoje" : `Há ${d} dia${d > 1 ? "s" : ""}`;

const ETAPAS = [
  { id: "responder", n: "Por responder", s: "Clientes à espera", r: "O cliente escreveu por email e ainda ninguém lhe respondeu. Os mais antigos aparecem primeiro.", ha: haDias, lim: 2 },
  { id: "portal", n: "Casamentos.pt", s: "Pedidos do site", r: "Pedidos e mensagens dos últimos 30 dias. As respostas dadas dentro do site não chegam ao email: depois de responder, carregue em Já está tratado.", ha: haDias, lim: 2 },
  { id: "follow", n: "Fazer follow-up", s: `${PRAZO} dias sem resposta`, r: `Já respondemos e o cliente não diz nada há ${PRAZO} dias ou mais.`, ha: haDias, lim: 14 },
  { id: "pedir", n: "Pedir o sinal", s: "Já querem reservar", r: "O cliente disse que quer reservar, mas ainda não seguiu o email de reserva com o pedido do sinal.", ha: haDias, lim: 2 },
  { id: "sinal", n: "À espera do sinal", s: `Prazo de ${PRAZO} dias`, r: `O email de reserva foi enviado e falta o comprovativo. A pré-reserva vale ${PRAZO} dias.`,
    ha: (d) => d < PRAZO ? `Acaba em ${PRAZO - d} dia${PRAZO - d > 1 ? "s" : ""}` : d === PRAZO ? "Acaba hoje" : `Passou há ${d - PRAZO} dia${d > PRAZO + 1 ? "s" : ""}`, lim: PRAZO },
  { id: "recibo", n: "Enviar o recibo", s: "Já pagaram", r: "O cliente enviou o comprovativo e ainda não seguiu o recibo.", ha: haDias, lim: 3 },
  { id: "contas", n: "Enviar as contas", s: `Eventos em ${DIAS_CONTAS} dias`, r: `Eventos dos próximos ${DIAS_CONTAS} dias cujo email das contas ainda não seguiu. O pagamento de 50% deve ser feito até ${PRAZO_CONTAS} dias antes.`,
    ha: (d) => d === 0 ? "É hoje" : d === -1 ? "Falta 1 dia" : `Faltam ${-d} dias`, lim: -PRAZO_CONTAS },
];

// Para estas três situações o botão não tem modelo: texto simples, sem preços, para rever.
const FIM = "\n\nCom os melhores cumprimentos,";
const TEXTO = {
  follow: (x) => x.contas ? `Boa tarde,\n\nTiveram oportunidade de ver as contas que enviámos? Quando fizerem o pagamento, agradecemos o envio do comprovativo.\n\nSe tiverem alguma dúvida, estamos à disposição.${FIM}`
    : `Boa tarde,\n\nTiveram oportunidade de analisar as nossas condições? Ficaram com alguma dúvida?\n\nTeremos todo o gosto em receber-vos para uma visita.${FIM}`,
  sinal: (x) => `Boa tarde,\n\nA pré-reserva${x.evento ? ` de ${extenso(x.evento)}` : ""} é válida por ${PRAZO} dias. Quando fizerem a transferência do sinal, agradecemos o envio do comprovativo e da ficha de reserva preenchida.${FIM}`,
  recibo: (x) => x.contas ? `Boa tarde,\n\nMuito obrigado pela transferência. Enviamos em anexo o recibo.${FIM}`
    : `Boa tarde,\n\nMuito obrigado pela ficha e pela transferência. Enviamos em anexo o recibo e fica assim concluída a vossa reserva${x.evento ? ` de ${extenso(x.evento)}` : ""}.${FIM}`,
};

let lista = null, cal = null, hoje = null, etapa = "responder", aberto = null, busca = "", falha = "", modelos = null, falhaModelos = "", sessao = null, relogio;
const editados = new Map();  // respostas alteradas à mão, enquanto a página estiver aberta: cliente -> html para o ecrã
const sugestoes = new Map(); // o que a sugestão tem agora: cliente -> { html (com a letra dos modelos), anexo, avisos }
const criados = new Set();   // clientes para quem já se criou um rascunho desde que a página abriu

// ------------------------------------------------------------------ correções à mão

// Cada caixa tem as suas correções, mesmo que as duas contas usem o mesmo browser. A da geral@ mantém o nome antigo.
const guarda = () => "dashboard.email" + (sessao && !/^geral@/.test(sessao.conta) ? "." + sessao.conta : "");
const correcoes = () => { try { return JSON.parse(localStorage.getItem(guarda())) || {}; } catch { return {}; } };
function corrigir(x, para) {
  const c = correcoes(), antes = c[x.id];
  if (para === undefined) delete c[x.id]; else c[x.id] = { ultima: x.ultima, etapa: para, dia: chave(hoje) };
  // Limpa o que já não está na caixa.
  for (const k of Object.keys(c)) if (!lista.some((y) => y.id === k)) delete c[k];
  try { localStorage.setItem(guarda(), JSON.stringify(c)); } catch { /* sem armazenamento: só vale enquanto a página estiver aberta */ }
  return antes;
}
// Quem não é cliente (equipa, fornecedores). Guarda-se só uma marca do endereço, e vale para todos os emails dessa pessoa.
const naoClientes = () => { try { return new Set(JSON.parse(localStorage.getItem(guarda() + ".fora")) || []); } catch { return new Set(); } };
const guardarFora = (s) => { try { localStorage.setItem(guarda() + ".fora", JSON.stringify([...s])); } catch { /* como acima */ } };

/** A lista com as correções aplicadas. Uma correção deixa de valer quando chega mensagem nova do cliente. */
function atuais() {
  const c = correcoes(), fora = naoClientes();
  return lista.map((x) => {
    const k = c[x.id];
    if (x.cliente && x.remetentes?.length && x.remetentes.every((r) => fora.has(r))) return { ...x, cliente: false, etapa: null, motivo: "Marcado como não sendo cliente" };
    if (!k || k.ultima !== x.ultima) return x;
    const [a, m, d] = k.dia.split("-").map(Number);
    return { ...x, cliente: true, etapa: k.etapa, motivo: k.etapa ? "" : "Marcado como tratado", desde: k.etapa && k.etapa !== x.etapa ? data(a, m, d) : x.desde };
  });
}

// ------------------------------------------------------------------ datas pedidas

const NOMES = { livre: "Livre", marcado: "Já marcado", fecho: "Fechado" };
/** Linhas com a disponibilidade das datas de que o cliente fala, segundo o documento de marcações. */
function disponibilidade(x) {
  const l = [];
  if (!cal) return l;
  for (const d of x.evento ? [x.evento] : x.datas.dias) {
    const s = cal.anos.includes(d.getFullYear()) ? estadoDoDia(cal, d) : "nd";
    const e = s === "pre" && cal.eventos.get(chave(d));
    l.push({ d, s, t: `${capitalizar(longa(d))}: ${e ? `Em pré-reserva (${e.nome})` : NOMES[s] || (s === "nd" ? "Não está nas marcações" : "Dia útil sem marcação")}` });
  }
  if (!l.length) for (const { ano, mes } of x.datas.meses) {
    const nome = `${capitalizar(MESES[mes - 1])} de ${ano}`;
    if (!cal.anos.includes(ano)) { l.push({ t: `${nome}: Não está nas marcações` }); continue; }
    const livres = Array.from({ length: diasNoMes(ano, mes) }, (_, i) => data(ano, mes, i + 1)).filter((d) => d > hoje && d.getDay() % 6 === 0 && estadoDoDia(cal, d) === "livre");
    const de = (s) => livres.filter((d) => d.getDay() === s).map((d) => d.getDate()).join(", ");
    l.push({ t: `${nome}: ${de(6) ? "Sábados livres " + de(6) : "Sem sábados livres"}. ${de(0) ? "Domingos livres " + de(0) : "Sem domingos livres"}.`, livres, nome });
  }
  return l;
}
// ------------------------------------------------------------------ sugestão de resposta

/** Muda quando chega outro email ou o cliente muda de lista: aí a resposta escrita à mão deixa de servir. */
const edicao = (x) => [x.id, x.etapa, x.ultima].join("|");
/** Põe a caixa de texto no ecrã. Escreve-se diretamente nela, e é esse o texto que vai no rascunho. */
function caixa(z, x) {
  const s = sugestoes.get(x.id), k = edicao(x), r = document.createElement("div"), nota = document.createElement("p"), repor = document.createElement("button");
  r.className = "rasc"; r.contentEditable = "true"; r.spellcheck = true; r.lang = "pt-PT";
  r.setAttribute("role", "textbox"); r.setAttribute("aria-multiline", "true"); r.setAttribute("aria-label", "Resposta para " + x.nome);
  nota.className = "dica"; repor.className = "lig"; repor.textContent = "Repor a sugestão";
  const mostrar = () => { r.innerHTML = editados.get(k) || paraEditar(s.html); avisar(); };
  const avisar = () => { nota.textContent = editados.has(k) ? "Texto alterado por si. É este que vai no rascunho. " : "Pode escrever diretamente no texto. É este que vai no rascunho."; if (editados.has(k)) nota.append(repor); };
  r.addEventListener("input", () => {
    editados.set(k, paraEditar(paraEmail(r, s.html))); avisar();
    // O mesmo cliente pode estar em dois sítios (computador e telemóvel): ficam iguais.
    for (const o of document.querySelectorAll(".rasc")) if (o !== r) { o.innerHTML = editados.get(k); }
  });
  r.addEventListener("paste", (e) => { e.preventDefault(); document.execCommand("insertText", false, e.clipboardData.getData("text/plain")); });
  r.addEventListener("drop", (e) => e.preventDefault());
  repor.onclick = () => { editados.delete(k); desenhar(); };
  mostrar(); z.append(r, nota);
}
/** O texto como vai para o Outlook: o que foi escrito à mão ou a sugestão. */
function textoFinal(x) {
  const s = sugestoes.get(x.id), k = edicao(x);
  if (!s || !s.html) return null;
  if (!editados.has(k)) return { ...s, mudado: false };
  const d = new DOMParser().parseFromString(editados.get(k), "text/html").body;
  return { ...s, html: paraEmail(d, s.html), mudado: true };
}
/** Prepara a sugestão com o código e os modelos do botão, e mostra-a se o cliente ainda estiver aberto. */
async function porSugestao(x) {
  const zonas = () => $("detalhe").dataset.id === x.id ? document.querySelectorAll(".sugestao") : [];
  const mostra = (html, notas, titulo, resto = {}) => {
    if (html) sugestoes.set(x.id, { html, anexo: null, avisos: [], ...resto }); else sugestoes.delete(x.id);
    for (const z of zonas()) {
      z.innerHTML = `<p class="sub">${titulo || "Sugestão de resposta"}</p>${notas.length ? `<ul class="factos">${notas.map((n) => `<li>${esc(n)}</li>`).join("")}</ul>` : ""}`;
      if (html) caixa(z, x);
    }
  };
  const copiar = (sim) => { for (const z of zonas()) { const b = z.parentElement.querySelector('[data-a="copiar"]'); if (b) b.hidden = !sim; } };
  if (x.etapa === "contas") {
    copiar(false);
    return mostra("", [x.ficha === false ? "Falta a ficha preenchida na pasta do evento." : x.ficha ? "A ficha está na pasta do evento." : "Não encontrei a pasta do evento.",
      x.casamento ? "O dashboard lê a ficha em Word, da pasta do evento ou do email dos noivos, faz as contas como o botão e mostra as dúvidas antes de criar o rascunho." : "O botão só faz contas de casamentos. Estas têm de ser feitas à mão."], "O que fazer");
  }
  if (TEXTO[x.etapa]) { copiar(true); return mostra(comLetra(TEXTO[x.etapa](x)), ["Texto simples, sem modelo da Quinta. Reveja antes de enviar.", ...(x.etapa === "recibo" ? ["O recibo tem de ser junto à mão."] : [])]); }
  copiar(false);
  if (!modelos) return mostra("", [falhaModelos ? "Não consegui ler os modelos da Quinta: " + falhaModelos : "A ler os modelos da Quinta…"]);
  try {
    const s = await sugerir(x, modelos, x.etapa === "pedir" ? "reserva" : null);
    // Se entretanto alguém começou a escrever, não se mexe no texto.
    mostra(s.html, [...(s.anexo && s.html ? ["Vai com o anexo: " + s.anexo.nome] : []), ...s.avisos], "", { anexo: s.anexo, avisos: s.avisos });
    if (s.html) copiar(true);
  } catch (e) { mostra("", ["Não consegui preparar a sugestão: " + e.message]); }
}

// ------------------------------------------------------------------ desenhar

export function mostrarEmail(novo) {
  if ("lista" in novo) lista = novo.lista;
  if (novo.sessao) sessao = novo.sessao;
  if ("cal" in novo) cal = novo.cal;
  if ("modelos" in novo) { modelos = novo.modelos; falhaModelos = novo.falhaModelos || ""; }
  falha = novo.falha || ""; hoje = novo.hoje || hoje;
  // Não mexe no ecrã enquanto alguém está a escolher noutra lista.
  if (document.activeElement && (document.activeElement.tagName === "SELECT" || document.activeElement.isContentEditable)) return;
  desenhar();
}
const serve = (x) => !busca || `${x.nome} ${x.assunto} ${x.email || ""}`.toLowerCase().includes(busca);
const seguro = (u) => /^https:\/\/([\w-]+\.)*(outlook\.(office|office365|live)\.com|outlook\.cloud\.microsoft)\//.test(u) ? u : "https://outlook.cloud.microsoft/mail/";
const opcoes = (x) => ETAPAS.filter((o) => o.id !== "contas").map((o) => `<option value="${o.id}"${o.id === x.etapa ? " selected" : ""}>${o.n}</option>`).join("");

function detalhe(x) {
  const datas = x.etapa === "contas" ? [] : disponibilidade(x), factos = [];
  if (x.lixo) factos.push(["Estava no Lixo do Outlook. Confirme que é um pedido verdadeiro.", 1]);
  if (x.lembrete) factos.push(["O Casamentos.pt já enviou um lembrete deste pedido."]);
  if (x.lembretes) factos.push(["Já foi feito um follow-up."]);
  if (x.convidados) factos.push(["Convidados: " + x.convidados]);
  if (x.email || x.telefone) factos.push([[x.email, x.telefone].filter(Boolean).join(" · ")]);
  for (const d of datas) factos.push([d.t]);
  const t = x.texto.length > 420 ? x.texto.slice(0, 400).replace(/\s+\S*$/, "") + "…" : x.texto;
  return `${factos.length ? `<ul class="factos">${factos.map(([f, a]) => `<li${a ? ' class="alerta"' : ""}>${esc(f)}</li>`).join("")}</ul>` : ""}` +
    `${t ? `<p class="sub">Última mensagem do cliente</p><p class="cit">${esc(t)}</p>` : ""}` +
    `<div class="sugestao"></div>${criados.has(x.id) ? '<p class="sub">Já criou um rascunho para este cliente. Está nos Rascunhos do Outlook.</p>' : ""}<div class="acoes">` +
    (x.etapa !== "contas" ? `<button class="bt p" data-a="rascunho">Gerar rascunho no Outlook</button><button class="bt" data-a="rever">Mudar a resposta</button>` : x.casamento ? `<button class="bt p" data-a="rascunho">Fazer as contas</button>` : "") +
    // No Casamentos.pt também se pode responder dentro do site: aí faz falta copiar o texto.
    (x.mensagem && x.mensagem.portal ? `<button class="bt" data-a="copiar" hidden>Copiar resposta</button>` : "") +
    `<a class="bt" href="${esc(seguro(x.link))}" target="_blank" rel="noopener noreferrer">${x.link ? "Ver o email" : "Abrir o Outlook na web"}</a><button class="bt" data-a="tratado">Já está tratado</button>${x.remetentes?.length ? '<button class="bt" data-a="fora">Não é cliente</button>' : ""}` +
    (x.etapa === "contas" ? "</div>" : `<label>Passar para <select>${opcoes(x)}</select></label></div>`);
}

function desenhar() {
  if (!lista) {
    $("etapas").innerHTML = ETAPAS.map((e) => `<button disabled><b>·</b><span>${e.n}</span><small>${e.s}</small></button>`).join("");
    $("e-titulo").textContent = falha ? "Não consegui ler o correio" : "A ler o correio…"; $("e-regra").textContent = falha;
    $("lista").innerHTML = $("detalhe").innerHTML = ""; $("detalhe").hidden = $("procura").hidden = true;
    for (const d of document.querySelectorAll(".resto")) d.hidden = true;
    return;
  }
  $("procura").hidden = $("detalhe").hidden = false;
  const tudo = atuais(), e = ETAPAS.find((o) => o.id === etapa);
  const l = tudo.filter((x) => x.etapa === etapa && serve(x)).sort((a, b) => a.desde - b.desde);
  $("etapas").innerHTML = ETAPAS.map((o) => `<button data-e="${o.id}" aria-pressed="${o.id === etapa}"><b>${tudo.filter((x) => x.etapa === o.id && serve(x)).length}</b><span>${o.n}</span><small>${o.s}</small></button>`).join("");
  $("e-titulo").textContent = e.n; $("e-regra").textContent = e.r;
  if (aberto !== "" && !l.some((x) => x.id === aberto)) aberto = l.length ? l[0].id : null;
  $("lista").innerHTML = l.map((x) => {
    const d = entre(x.desde, hoje), a = x.id === aberto;
    return `<div class="item" data-id="${esc(x.id)}"><button data-a="abrir" aria-expanded="${a}"><span class="nome">${esc(x.nome)}</span><span class="d">${esc((x.lixo ? "No Lixo. " : "") + x.assunto)}</span><span class="ha${d >= e.lim ? " tarde" : ""}">${e.ha(d)}</span></button>${a ? `<div class="abre">${detalhe(x)}</div>` : ""}</div>`;
  }).join("") || `<p class="vazio">${busca ? "Nenhum cliente encontrado nesta lista." : "Nada pendente aqui."}</p>`;
  const x = l.find((y) => y.id === aberto);
  $("detalhe").dataset.id = x ? x.id : "";
  $("detalhe").innerHTML = x ? `<h3>${esc(x.nome)}</h3>${detalhe(x)}` : "<p>Escolha um cliente para ver a sugestão de resposta.</p>";
  if (x) porSugestao(x);

  const linha = (y, t) => `<li data-id="${esc(y.id)}"><span><b>${esc(y.nome)}</b><small>${esc(t)}</small></span><a href="${esc(seguro(y.link))}" target="_blank" rel="noopener noreferrer">Ver o email</a><button class="lig" data-a="rever">Preparar resposta</button><label><select aria-label="Passar ${esc(y.nome)} para uma lista"><option value="">Passar para…</option>${opcoes(y)}</select></label></li>`;
  const dia = (d) => `${d.getDate()} ${MESES[d.getMonth()].slice(0, 3)}`;
  const parados = tudo.filter((y) => y.cliente && !y.etapa && serve(y)).sort((a, b) => b.ultima - a.ultima);
  const outros = tudo.filter((y) => !y.cliente && serve(y) && entre(new Date(y.ultima), hoje) <= 30).sort((a, b) => b.ultima - a.ultima);
  $("r-clientes").textContent = `Clientes sem nada pendente agora (${parados.length})`;
  $("l-clientes").innerHTML = parados.map((y) => linha(y, `${y.motivo}, ${dia(y.desde)}`)).join("");
  $("r-outros").textContent = `Emails que não parecem de clientes, últimos 30 dias (${outros.length})`;
  $("l-outros").innerHTML = outros.map((y) => linha(y, `${y.assunto}, ${dia(new Date(y.ultima))}`)).join("");
  for (const d of document.querySelectorAll(".resto")) d.hidden = false;
}

// ------------------------------------------------------------------ botões

function avisa(texto, anular) {
  const a = $("aviso"), b = a.querySelector("button");
  a.hidden = false; a.querySelector("span").textContent = texto;
  b.hidden = !anular; b.onclick = () => { a.hidden = true; anular(); };
  clearTimeout(relogio); relogio = setTimeout(() => { a.hidden = true; }, 7000);
}
function mudar(x, para, texto) {
  const antes = corrigir(x, para);
  aberto = null; desenhar();
  avisa(texto, () => { const c = correcoes(); if (antes) c[x.id] = antes; else delete c[x.id]; localStorage.setItem(guarda(), JSON.stringify(c)); desenhar(); });
}
/** O painel do botão, ao lado da lista. É ele que cria o rascunho (resposta.js). */
function abrirPainel(x, modo) {
  const t = modo === "rever" || modo === "contas" ? null : textoFinal(x);
  // Um texto escrito à mão vai tal como está, com o anexo da sugestão.
  if (t && t.mudado) modo = "texto";
  const d = $("painel"), f = document.createElement("iframe");
  f.title = "Preparar resposta"; f.src = "resposta.html";
  $("p-titulo").textContent = x.nome;
  d.querySelector("iframe")?.remove(); d.append(f);
  f.onload = () => f.contentWindow.abrirResposta({ x, modo, html: modo === "texto" ? (t ? t.html : comLetra(TEXTO[x.etapa](x))) : null, anexos: modo === "texto" && t && t.anexo ? [t.anexo] : [], avisos: modo === "texto" && t ? t.avisos : [], resposta: x.etapa === "pedir" ? "reserva" : null, ...sessao,
    criado: () => criados.add(x.id), abrirNoOutlook: window.dashboardOutlook ? window.dashboardOutlook.abrir : null, abrirRascunho: (link) => { // Uma janela pequena só com o rascunho, como quando o Outlook abre um email à parte.
      const l = Math.min(1000, screen.availWidth), a = Math.min(820, screen.availHeight);
      const w = window.open(link, "_blank", `popup,width=${l},height=${a},left=${Math.round((screen.availWidth - l) / 2)},top=${Math.round((screen.availHeight - a) / 2)}`); if (w) w.opener = null; return !!w; }, fechar: () => d.close() });
  d.showModal();
}
$("p-fechar").onclick = () => $("painel").close();
$("painel").addEventListener("close", () => { $("painel").querySelector("iframe")?.remove(); if (lista) desenhar(); });
const cliente = (e) => { const c = e.target.closest("[data-id]"); return c && atuais().find((x) => x.id === c.dataset.id); };

$("v-email").addEventListener("click", async (e) => {
  // Dentro do Outlook, "Ver o email" abre-o na aplicação.
  const v = window.dashboardOutlook && e.target.closest("[data-id] a[target]"), vx = v && cliente(e);
  if (vx && vx.mensagem) { e.preventDefault(); if (!await window.dashboardOutlook.abrir(vx.mensagem.id)) window.open(v.href, "_blank", "noopener"); return; }
  const b = e.target.closest("button");
  if (!b) return;
  if (b.dataset.e) { etapa = b.dataset.e; aberto = null; desenhar(); $("etapas").querySelector(`[data-e=${etapa}]`).focus(); return; }
  const x = cliente(e), a = b.dataset.a;
  if (!x || !a) return;
  if (a === "abrir") { aberto = aberto === x.id ? "" : x.id; desenhar(); [...document.querySelectorAll("#lista .item")].find((i) => i.dataset.id === x.id)?.querySelector("button").focus(); }
  if (a === "copiar") { try { const { html } = textoFinal(x);
    await navigator.clipboard.write([new ClipboardItem({ "text/html": new Blob([html], { type: "text/html" }), "text/plain": new Blob([soTexto(html)], { type: "text/plain" }) })]); avisa("Resposta copiada. Cole-a no Outlook e reveja antes de enviar."); } catch { avisa("Não consegui copiar. Selecione o texto e copie à mão."); } }
  if (a === "rascunho" || a === "rever") abrirPainel(x, a === "rever" ? "rever" : x.etapa === "contas" ? "contas" : TEXTO[x.etapa] ? "texto" : "auto");
  if (a === "fora") {
    const s = naoClientes(); for (const r of x.remetentes) s.add(r);
    guardarFora(s); aberto = null; desenhar();
    avisa(`${x.nome}: não volta a aparecer como cliente.`, () => { const s2 = naoClientes(); for (const r of x.remetentes) s2.delete(r); guardarFora(s2); desenhar(); });
  }
  if (a === "tratado") mudar(x, null, x.nome + ": tratado.");
});
$("v-email").addEventListener("change", (e) => {
  if (e.target.tagName !== "SELECT" || !e.target.value) return;
  const x = cliente(e), o = ETAPAS.find((y) => y.id === e.target.value);
  e.target.blur();
  // Se estava marcado como não sendo cliente, volta a ser.
  if (x && x.remetentes) { const s = naoClientes(); if (x.remetentes.some((r) => s.delete(r))) guardarFora(s); }
  if (x && o) mudar(x, o.id, `${x.nome} passou para "${o.n}".`);
});
$("procura").oninput = (e) => {
  busca = e.target.value.trim().toLowerCase();
  if (!lista) return;
  const tem = (id) => atuais().some((x) => x.etapa === id && serve(x));
  if (busca && !tem(etapa)) etapa = (ETAPAS.find((o) => tem(o.id)) || { id: etapa }).id;
  desenhar();
};
