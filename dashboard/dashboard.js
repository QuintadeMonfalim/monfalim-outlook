// Ecrã do dashboard. Este ficheiro só lê. Só se escreve (rascunhos e pasta do evento) quando alguém o pede no painel da resposta (resposta.js).

import { fonteSharePoint, fonteLocal } from "../js/fonte.js";
import { data, chave, diasNoMes, MESES, capitalizar, diaDaSemana, epocaAlta, hojeSemHoras } from "../js/texto.js";
import { lerCalendario, lerPastas, diferencas, feriados, estadoDoDia, contar, paraData } from "./dados.js";
import { lerCorreio, pendentes, confirmarComPastas, contasPorEnviar } from "./correio.js";
import { mostrarEmail } from "./ecraEmail.js";
import { lerModelos } from "./sugestao.js";
import { lerConfiguracao } from "../js/configuracao.js";
import * as sessao from "./sessao.js";

const DE_5_EM_5_MINUTOS = 5 * 60 * 1000;
const $ = (i) => document.getElementById(i);
const esc = (s) => String(s).replace(/[&<>"']/g, (c) => "&#" + c.charCodeAt(0) + ";");
const longa = (d) => `${diaDaSemana(d)}, ${d.getDate()} de ${MESES[d.getMonth()]} de ${d.getFullYear()}`;
const curta = (d) => `${d.getDate()} ${MESES[d.getMonth()].slice(0, 3)}`;
const plural = (n, um, varios) => `${n} ${n === 1 ? um : varios}`;

const teste = ["localhost", "127.0.0.1"].includes(location.hostname) && new URLSearchParams(location.search).has("local");
// Caixas que o dashboard trata. Cada pessoa entra com a sua conta e só se lê a caixa dessa conta.
const CAIXAS = ["geral@quintademonfalim.com", "filipa@quintademonfalim.com"];
const conta = () => (teste ? new URLSearchParams(location.search).get("conta") || CAIXAS[0] : sessao.conta()).toLowerCase();
let fonte, cal = null, pastas = null, ano = null, filtro = "todos", lidoEm = null, aLer = false, erro = "";
let modelos = null, erroModelos = "", correio = null;
let emails = null, erroEmail = "", aLerEmail = false;   // o Email e o Calendário leem-se em separado: se um falhar, o outro continua
const hoje = () => hojeSemHoras();

// ------------------------------------------------------------------ mensagens e áreas

function mensagem(titulo, texto, botao, acao) {
  $("m-titulo").textContent = titulo; $("m-texto").textContent = texto || "";
  $("m-botao").hidden = !botao; $("m-botao").textContent = botao || ""; $("m-botao").onclick = acao || null;
  $("v-mensagem").hidden = false; $("v-email").hidden = $("v-calendario").hidden = $("abas").hidden = true;
}
function vista() {
  fecha();
  if (!cal) return;
  const email = location.hash !== "#calendario";
  $("v-mensagem").hidden = true; $("abas").hidden = false;
  $("v-email").hidden = !email; $("v-calendario").hidden = email;
  for (const a of document.querySelectorAll(".abas a"))
    if (a.hash === (email ? "#email" : "#calendario")) a.setAttribute("aria-current", "page"); else a.removeAttribute("aria-current");
}
const pedirEntrada = () => mensagem("Bem-vindo", "Entre com a sua conta Microsoft da Quinta (geral@ ou filipa@) para ver os seus emails pendentes e o calendário.", "Entrar com a conta da Quinta",
  () => sessao.entrar().catch((e) => mensagem("Não consegui iniciar a sessão", e.message, "Tentar outra vez", pedirEntrada)));

// ------------------------------------------------------------------ ler

async function atualizar() {
  if (aLer) return;
  aLer = true; botaoAtualizar();
  if (cal) dizer("A atualizar…"); else mensagem("A ler as marcações…");
  try {
    const novo = await lerCalendario(fonte);
    if (!cal) pastas = undefined;   // ainda a ver
    cal = novo;
    if (!cal.anos.includes(ano)) ano = cal.anos.find((a) => a >= hoje().getFullYear()) || cal.anos[cal.anos.length - 1];
    desenhar(); vista();
    atualizarEmail();
    atualizarModelos();
    pastas = await lerPastas(cal.topo, cal.anos, hoje());
    lidoEm = new Date(); erro = "";
  } catch (e) {
    if (e.precisaEntrar) { cal = null; pedirEntrada(); return; }
    if (!cal) { mensagem("Não consegui ler as marcações", e.message, "Tentar outra vez", atualizar); return; }
    if (pastas === undefined) pastas = null;
    erro = e.message;
  } finally { aLer = false; botaoAtualizar(); }
  desenhar();
}

async function atualizarEmail() {
  if (aLerEmail) return;
  aLerEmail = true; botaoAtualizar();
  try {
    if (!CAIXAS.includes(conta())) throw new Error(`Entrou com ${conta()}. Carregue em Sair e entre com a conta geral@ ou filipa@ para ver os pedidos.`);
    // Sem a configuração, a equipa reconhece-se só pelos nomes.
    const [novo, cfg] = await Promise.all([lerCorreio(teste ? async () => "teste" : sessao.obterToken, new Date()), lerConfiguracao(cal.topo).catch(() => ({ equipaCC: [] }))]);
    correio = novo;
    emails = pendentes(correio, new Date(), cfg.equipaCC);
    erroEmail = "";
  } catch (e) {
    if (e.precisaEntrar) { cal = null; pedirEntrada(); return; }
    erroEmail = e.message;
  } finally { aLerEmail = false; botaoAtualizar(); }
  if (cal) desenhar();
}
const desenharEmail = () => mostrarEmail({ lista: emails && [...confirmarComPastas(emails, pastas), ...(cal ? contasPorEnviar(cal.eventos, correio, pastas, hoje()) : [])],
  cal, modelos, falhaModelos: erroModelos, sessao: { obterToken: teste ? async () => "teste" : sessao.obterTokenRascunho, conta: conta(), teste }, hoje: hoje(), falha: erroEmail });
async function atualizarModelos() {
  try { modelos = await lerModelos(cal.topo, cal.marcacoes); erroModelos = ""; }
  catch (e) { erroModelos = e.message; }
  if (cal) desenharEmail();
}
const dizer = (t) => { for (const e of document.querySelectorAll(".quando")) e.textContent = t; };
const botaoAtualizar = () => { for (const b of document.querySelectorAll(".atualizar")) b.disabled = aLer || aLerEmail; };

// ------------------------------------------------------------------ desenhar

function desenhar() {
  fecha();
  const h = hoje();
  $("hoje").textContent = capitalizar(longa(h));
  const hora = lidoEm && lidoEm.toLocaleTimeString("pt-PT", { hour: "2-digit", minute: "2-digit" });
  dizer(erro ? (hora ? `Não consegui atualizar. Está a ver os dados das ${hora}.` : "Não consegui ver as pastas dos eventos.") + ` (${erro})`
    : hora ? `Atualizado às ${hora}` : "A ver as pastas dos eventos…");
  if (emails && erroEmail) document.querySelector("#v-email .quando").textContent = `Não consegui atualizar o correio. Está a ver a lista anterior. (${erroEmail})`;
  document.querySelector("#v-calendario .quando").classList.toggle("mal", !!erro);
  document.querySelector("#v-email .quando").classList.toggle("mal", !!(erro || emails && erroEmail));
  $("caixa").textContent = conta();
  desenharEmail();

  const a = h.getFullYear();
  $("nums").innerHTML = [[contar(cal, a, (d) => d < h), "Realizados em " + a, a], [contar(cal, a, (d) => d >= h), "Ainda por realizar em " + a, a],
    [contar(cal, a + 1), "Marcados para " + (a + 1), a + 1], [contar(cal, a + 2), "Marcados para " + (a + 2), a + 2]]
    .map(([n, t]) => `<div>${n === null ? '<b class="sem">Sem documento</b>' : `<b>${n}</b>`}<span>${t}</span></div>`).join("");

  const futuros = [...cal.eventos].filter(([k, e]) => e.casamento && paraData(k) >= h).sort((x, y) => x[0].localeCompare(y[0]));
  $("prox").innerHTML = futuros.slice(0, 5).map(([k, e]) => {
    const d = paraData(k), n = Math.round((d - h) / 864e5), f = ficha(k);
    return `<li><span class="dia"><b>${d.getDate()}</b>${capitalizar(MESES[d.getMonth()].slice(0, 3))}</span><div><h3>${esc(e.nome)}</h3>` +
      `<small>${capitalizar(diaDaSemana(d))}, ${n === 0 ? "é hoje" : n === 1 ? "é amanhã" : `daqui a ${n} dias`}</small>${f ? `<small class="${f.falta ? "falta" : ""}">${f.texto}</small>` : ""}</div></li>`;
  }).join("") || "<li><span></span><div>Nenhum casamento marcado.</div></li>";

  const livres = (s, alta) => {
    const r = [], fim = data(cal.anos[cal.anos.length - 1], 12, 31);
    for (let d = data(a, h.getMonth() + 1, h.getDate() + 1); r.length < 4 && d <= fim; d = data(d.getFullYear(), d.getMonth() + 1, d.getDate() + 1))
      if (d.getDay() === s && (!alta || epocaAlta(d.getFullYear(), d.getMonth() + 1)) && estadoDoDia(cal, d) === "livre") r.push(d);
    return r.map((d, i) => curta(d) + (i === r.length - 1 || r[i + 1].getFullYear() !== d.getFullYear() ? " " + d.getFullYear() : "")).join(", ") || "Nenhuma";
  };
  $("livres").innerHTML = [["Sábados", 6, false], ["Domingos", 0, false], ["Sábados, época alta", 6, true], ["Domingos, época alta", 0, true]]
    .map(([t, s, al]) => `<dt>${t}</dt><dd>${livres(s, al)}</dd>`).join("");

  const difs = diferencas(cal, pastas, h).map((x) => {
    const q = capitalizar(longa(paraData(x.k))), n = esc(x.nome);
    return { semMarcacao: `${q}: há uma pasta de ${n}, mas o documento de marcações não tem casamento nesse dia.`,
      semPasta: `${q}: ${n} está nas marcações, mas não encontrei a pasta do evento.`,
      preComSinal: `${q}: ${n} ainda está como pré-reserva, mas a pasta já tem recibo ou comprovativo do sinal.`,
      nomes: `${q}: as marcações dizem ${n} e a pasta diz ${esc(x.pasta || "")}.` }[x.tipo];
  }).concat(cal.problemas.map(esc));
  $("conf").hidden = !difs.length;
  $("conf-lista").innerHTML = difs.map((t) => `<li>${t}</li>`).join("");
  meses();
}

/** Ficha na pasta do evento: { texto, falta }, ou null se ainda não se sabe. */
function ficha(k) {
  if (!pastas) return null;
  const p = pastas.get(k);
  return !p ? { texto: "Sem pasta do evento", falta: true } : p.ficha ? { texto: "Ficha na pasta", falta: false } : { texto: "Falta a ficha na pasta", falta: true };
}

function meses() {
  const botoes = (id, o, v) => { $(id).innerHTML = o.map(([k, t]) => `<button data-v="${k}" aria-pressed="${k === v}">${t}</button>`).join(""); };
  botoes("anos", cal.anos.map((a) => [a, a]), ano);
  botoes("dias", [["todos", "Todos"], ["6", "Sábados"], ["0", "Domingos"]], filtro);
  const h = hoje();
  const dias = (m, f) => Array.from({ length: diasNoMes(ano, m) }, (_, i) => data(ano, m, i + 1)).filter(f);
  const livresAlta = (s) => [5, 6, 7, 8, 9, 10].flatMap((m) => dias(m, (d) => d.getDay() === s && d > h && estadoDoDia(cal, d) === "livre")).length;
  $("resumo").textContent = `Época alta de ${ano} (maio a outubro): ${plural(livresAlta(6), "sábado", "sábados")} e ${plural(livresAlta(0), "domingo", "domingos")} livres.`;
  const celula = (d) => {
    const s = estadoDoDia(cal, d), apagado = d < h || (filtro !== "todos" && d.getDay() !== +filtro), util = d.getDay() % 6;
    return `<button class="c ${s}${apagado ? " apagado" : ""}" data-d="${chave(d)}" aria-label="${esc(detalhe(d).join(". "))}">${util ? capitalizar(diaDaSemana(d).slice(0, 3)) + ". " : ""}${d.getDate()}</button>`;
  };
  $("meses").innerHTML = MESES.map((nome, i) => {
    const linha = (t, f, z = "") => { const l = dias(i + 1, f); return l.length ? `<div class="lin ${z}"><span>${t}</span>${l.map(celula).join("")}</div>` : ""; };
    return `<div><h3>${capitalizar(nome)}</h3>${linha("Sáb.", (d) => d.getDay() === 6)}${linha("Dom.", (d) => d.getDay() === 0)}${linha("Outros", (d) => d.getDay() % 6 && estadoDoDia(cal, d), "mais")}</div>`;
  }).join("");
}

/** Linhas de texto sobre um dia (a primeira é a data). */
function detalhe(d) {
  const k = chave(d), e = cal.eventos.get(k), l = [capitalizar(longa(d))], fer = feriados(d.getFullYear()).get(k);
  if (!e) l.push(estadoDoDia(cal, d) === "nd" ? "Não está no documento de marcações" : "Livre", epocaAlta(d.getFullYear(), d.getMonth() + 1) ? "Época alta" : "Época baixa");
  else {
    l.push(e.estado === "pre" ? "Pré-reserva de " + e.nome : e.estado === "fecho" ? e.nome : (e.casamento ? "Casamento" : e.tipo) + " de " + e.nome);
    const f = e.estado === "marcado" && d >= hoje() && ficha(k);
    if (f) l.push(f.texto);
    if (e.obs) l.push(e.obs.length > 90 ? e.obs.slice(0, 88) + "…" : e.obs);
  }
  if (fer) l.push("Feriado: " + fer);
  return l;
}

// ------------------------------------------------------------------ janelinha por cima da data

const pop = $("pop");
let dono = null, largura = innerWidth;
function fecha() { pop.hidden = true; dono = null; }
function mostra(b) {
  if (!b || b === dono) return;
  dono = b;
  const [titulo, ...resto] = detalhe(paraData(b.dataset.d));
  pop.style.left = 0;
  pop.innerHTML = `<b>${esc(titulo)}</b>` + resto.map((t) => `<span>${esc(t)}</span>`).join("");
  pop.hidden = false;
  const c = b.getBoundingClientRect(), w = pop.offsetWidth, a = pop.offsetHeight, meio = c.left + c.width / 2;
  const x = Math.max(8, Math.min(meio - w / 2, document.documentElement.clientWidth - w - 8)), baixo = c.top < a + 16;
  pop.style.left = x + scrollX + "px";
  pop.style.top = (baixo ? c.bottom + 9 : c.top - a - 9) + scrollY + "px";
  pop.style.setProperty("--x", meio - x + "px");
  pop.classList.toggle("baixo", baixo);
}
const cela = (e) => e.target.closest(".c");
$("meses").addEventListener("mouseover", (e) => cela(e) ? mostra(cela(e)) : fecha());
$("meses").addEventListener("mouseleave", fecha);
$("meses").addEventListener("focusin", (e) => mostra(cela(e)));
$("meses").addEventListener("focusout", fecha);
document.addEventListener("click", (e) => { const c = cela(e); if (c) mostra(c); else fecha(); });
addEventListener("keydown", (e) => { if (e.key === "Escape") fecha(); });
addEventListener("resize", () => { if (innerWidth !== largura) { largura = innerWidth; fecha(); } });

// ------------------------------------------------------------------ botões e arranque

$("anos").onclick = (e) => { if (e.target.dataset.v) { ano = +e.target.dataset.v; meses(); } };
$("dias").onclick = (e) => { if (e.target.dataset.v) { filtro = e.target.dataset.v; meses(); } };
for (const b of document.querySelectorAll(".atualizar")) b.onclick = atualizar;
for (const b of document.querySelectorAll(".sair")) b.onclick = () => sessao.sair();
addEventListener("hashchange", vista);
const seVelho = () => { if (cal && !document.hidden && Date.now() - (lidoEm || 0) >= DE_5_EM_5_MINUTOS) atualizar(); };
setInterval(seVelho, 60 * 1000);
document.addEventListener("visibilitychange", seVelho);

(async () => {
  try {
    if (teste) { fonte = fonteLocal("/local"); for (const b of document.querySelectorAll(".sair")) b.hidden = true; }
    else {
      const comConta = await sessao.iniciar();
      fonte = fonteSharePoint(sessao.obterToken);
      if (!comConta) { pedirEntrada(); return; }
    }
    await atualizar();
  } catch (e) { mensagem("Não consegui abrir o dashboard", e.message, "Tentar outra vez", () => location.reload()); }
})();
