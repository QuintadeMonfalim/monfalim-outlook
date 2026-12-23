// Partes comuns ao botão do Outlook (app.js) e ao dashboard (dashboard/resposta.js): ler os documentos da Quinta,
// mostrar o painel da resposta e o das contas, e preparar a arrumação na pasta do evento.
// Aqui não se fala com o Outlook: quem chama diz como se lê a ficha e como se cria o rascunho.

import { Marcacoes } from "./marcacoes.js";
import { minimosSabado } from "./regras.js";
import { numerada, recolher } from "./fonte.js";
import { Painel } from "./painel.js";
import { PainelContas } from "./painelContas.js";
import { lerFicha } from "./ficha.js";
import { recolherRegras, lerCatalogo } from "./catalogo.js";
import { lerConfiguracao } from "./configuracao.js";
import { encontrarDestino, guardarEm, nomeFicha } from "./pastaEvento.js";

/** Lê o que o painel precisa dos documentos da Quinta. */
export async function lerDocumentos(fonte) {
  const topo = await fonte.raiz();
  const p01 = numerada(topo, "01"), p02 = numerada(topo, "02");
  if (!p01 || !p02) throw new Error("Não encontrei as pastas \"01…\" e \"02…\" no SharePoint (Gestão - Documentos).");
  const [marcacoes, f01, f02, regras] = await Promise.all([
    Marcacoes.lerFicheiros(topo.filter((x) => !x.pasta)),
    p01.filhos().then((l) => l.filter((x) => !x.pasta)),
    p02.filhos().then((l) => l.filter((x) => !x.pasta)),
    recolher(p01).then(minimosSabado).catch(() => null),
  ]);
  return { topo, p01, docs: { marcacoes, f01, f02, minimos: regras, pasta01: p01.nome, pasta02: p02.nome } };
}

/** Lê o que as contas precisam: documentos de regras (pasta 01), o catálogo em vigor e o monfalim.ini. */
async function lerParaContas(lidos) {
  const [documentosRegras, cfg] = await Promise.all([recolherRegras(lidos.p01), lerConfiguracao(lidos.topo)]);
  const catalogo = await lerCatalogo(documentosRegras);
  return { documentosRegras, catalogo, cfg };
}

export async function base64(buffer) {
  const url = await new Promise((ok) => { const r = new FileReader(); r.onload = () => ok(r.result); r.readAsDataURL(new Blob([buffer])); });
  return url.slice(url.indexOf(",") + 1);
}

export function latin1(bytes) {
  let s = "";
  for (let i = 0; i < bytes.length; i += 8192) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 8192));
  return s;
}

/**
 * Mostra o painel de escolha da resposta; "Fazer as contas" troca para o painel das contas.
 * raiz = elemento da página; base = contexto do painel; obterFicha = async () => { nome, bytes } | null; criarRascunho = async (proposta) => texto.
 */
export function mostrar(raiz, base, lidos, obterFicha, criarRascunho, procurarComprovativos, gravar) {
  const voltar = () => mostrar(raiz, base, lidos, obterFicha, criarRascunho, procurarComprovativos, gravar);
  return new Painel(raiz, Object.assign({}, base, { abrirContas: () => abrirContas(raiz, base, lidos, obterFicha, criarRascunho, procurarComprovativos, gravar, voltar) }));
}

/** Lê a ficha e os preços e mostra o painel das contas. A ficha pode trazer daPasta (já está guardada) e aviso (texto a mostrar). */
export async function abrirContas(raiz, base, lidos, obterFicha, criarRascunho, procurarComprovativos, gravar, voltar) {
  const ficheiro = await obterFicha();
  if (!ficheiro) throw new Error("não encontrei a ficha do evento (anexo Word .docx) neste email.");
  const [ficha, contas] = await Promise.all([lerFicha(ficheiro.bytes.buffer.slice(ficheiro.bytes.byteOffset, ficheiro.bytes.byteOffset + ficheiro.bytes.byteLength), ficheiro.nome), lerParaContas(lidos)]);
  const remetente = base.interno ? null : base.emailCliente;
  const arrumacao = prepararArrumacao(lidos, ficha, ficheiro, remetente, procurarComprovativos, gravar);
  return new PainelContas(raiz, { ficha, ...contas, remetente, criarRascunho, arrumacao, voltar });
}

/**
 * Prepara (sem gravar nada) a arrumação da ficha e dos comprovativos do sinal na pasta do evento (pasta 03), como no Outlook clássico.
 * procurarComprovativos(enderecos, docs) junta os comprovativos encontrados; gravar = false nos testes (só mostra o que faria).
 */
async function prepararArrumacao(lidos, ficha, ficheiro, remetente, procurarComprovativos, gravar) {
  const d = await encontrarDestino(numerada(lidos.topo, "03"), ficha);
  if (d.problema) return { problema: d.problema };
  const docs = ficheiro.daPasta ? [] : [{ nome: nomeFicha(ficha, ficheiro.nome), conteudo: ficheiro.bytes, descricao: "Ficha" }], soFicha = docs.length;
  const enderecos = [...new Set([...ficha.emails, ...(remetente ? [remetente] : [])].map((e) => e.trim().toLowerCase()).filter((e) => e))];
  const avisos = ficheiro.aviso ? [ficheiro.aviso] : [];
  const antes = avisos.length;
  try { await procurarComprovativos(enderecos, docs); }
  catch (e) { avisos.push("Não consegui procurar comprovativos no correio: " + e.message); }
  if (docs.length === soFicha && avisos.length === antes) avisos.push("Não encontrei comprovativos de pagamento nos emails dos noivos.");
  if (!docs.length) return { problema: avisos.join("\n"), nada: true };   // a ficha já lá está e não há comprovativos: nada para guardar
  if (!gravar) avisos.push("Modo de teste: nada é gravado.");
  // O painel mostra a pasta e os documentos; o funcionário confirma ou corrige antes de gravar.
  return {
    destino: d, docs, avisos, teste: !gravar,
    guardar: gravar ? (nomePasta, escolhidos) => guardarEm(d, nomePasta, escolhidos)
      : async (nomePasta, escolhidos) => escolhidos.map((x) => "• " + x.nome),
  };
}
