// A sugestão de resposta é feita pelo próprio painel do botão "Preparar resposta" (js/painel.js), sem o mostrar:
// mesmos modelos Word, mesmas frases, mesma leitura das datas e mesmos avisos. Não há aqui um segundo conjunto de regras.
// O painel entrega o texto a "criarResposta"; aqui só se guarda para mostrar. O rascunho cria-se em resposta.js.

import { Painel } from "../js/painel.js";
import { gerar } from "../js/resposta.js";
import { interpretar } from "../js/pedido.js";
import { minimosSabado } from "../js/regras.js";
import { numerada, recolher } from "../js/fonte.js";
import { hojeSemHoras } from "../js/texto.js";

/** Os documentos de que o botão precisa (pastas 01 e 02). Os ficheiros só se descarregam quando fazem falta, uma vez por versão. */
const lidos = new Map();
const comMemoria = (x) => ({ ...x, ler: () => {
  const k = x.nome + "|" + +x.modificado;
  if (!lidos.has(k)) lidos.set(k, x.ler().catch((e) => { lidos.delete(k); throw e; }));
  return lidos.get(k);
} });
export async function lerModelos(topo, marcacoes) {
  const p01 = numerada(topo, "01"), p02 = numerada(topo, "02");
  if (!p01 || !p02) throw new Error("Não encontrei as pastas \"01…\" e \"02…\" no SharePoint.");
  const so = (l) => l.filter((x) => !x.pasta).map(comMemoria);
  const [f01, f02, minimos] = await Promise.all([p01.filhos().then(so), p02.filhos().then(so), recolher(p01).then((l) => minimosSabado(l.map(comMemoria))).catch(() => null)]);
  return { marcacoes, f01, f02, minimos, pasta01: p01.nome, pasta02: p02.nome };
}

/** Um texto simples com a letra e a saudação dos modelos. */
export const comLetra = (texto) => gerar(texto.split("\n"), "", new Date(), null);

/** O que o botão percebe de um email. */
export const lerPedido = (x) => interpretar(x.pedidoAssunto, x.pedidoTexto, hojeSemHoras(), x.nome);

/**
 * Prepara a resposta a um cliente. resposta: null (o painel escolhe, como no botão) ou "reserva".
 * Devolve { html, resposta, anexo: { nome, ler } | null, avisos: [...] }; html é null se o botão também não conseguisse sem perguntar.
 */
export async function sugerir(x, docs, resposta) {
  let html = null;
  const painel = new Painel(document.createElement("div"), {
    pedido: lerPedido(x), nomeCliente: x.nome, emailCliente: x.email, assunto: x.pedidoAssunto, interno: false, temFicha: false, anexoEmail: false, ...docs,
    criarResposta: async (h) => { html = h; },
  });
  if (resposta && painel.valores.RESPOSTA !== resposta) { painel.valores.RESPOSTA = resposta; painel.atualizar(); }
  const perguntas = () => [...painel.cartoes.values()].filter((c) => c.classList.contains("falta")).map((c) => "O botão vai perguntar: " + c.querySelector("h2").textContent);
  const r = { resposta: painel.resposta, anexo: painel.anexo, avisos: [...painel.bloqueios, ...perguntas(), ...painel.avisos] };
  await painel.criar();
  if (!html && !r.avisos.length) r.avisos.push(painel.estado.textContent);
  return { ...r, html };
}
