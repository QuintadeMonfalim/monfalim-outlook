// O que o dashboard sabe do calendário. Só lê:
//  - documentos "Marcações AAAA" (Word), a fonte oficial das datas;
//  - pastas "03. Eventos e Clientes\AAAA\AAAA-MM-DD Nomes", para ver se a ficha e o sinal já lá estão.
// Não há aqui nenhum acesso à internet nem ao ecrã: recebe a "fonte" (SharePoint, ou pasta local nos testes).

import { Marcacoes } from "../js/marcacoes.js";
import { lerDocx } from "../js/docx.js";
import { numerada } from "../js/fonte.js";
import { normalizar, data, chave } from "../js/texto.js";

export const paraData = (k) => { const [a, m, d] = k.split("-").map(Number); return data(a, m, d); };

/** Lê os documentos de marcações. Devolve { eventos: Map(chave -> evento), listadas: Set(chave), anos: [..], problemas, topo }. */
export async function lerCalendario(fonte) {
  const topo = await fonte.raiz();
  const lidos = new Map();
  const ficheiros = topo.filter((x) => !x.pasta).map((x) => ({
    nome: x.nome, modificado: x.modificado,
    ler: () => { if (!lidos.has(x.nome)) lidos.set(x.nome, x.ler()); return lidos.get(x.nome); },
  }));
  const m = await Marcacoes.lerFicheiros(ficheiros);
  const anos = [...m.documentoDoAno.keys()].sort();
  if (!anos.length) throw new Error("Não encontrei nenhum documento de marcações no SharePoint.");
  // O tipo de evento (4.ª coluna) não é lido pelo botão do Outlook; lê-se aqui.
  const tipos = new Map();
  for (const ano of anos) {
    const nome = m.documentoDoAno.get(ano);
    if (!lidos.has(nome)) continue;
    try {
      for (const b of (await lerDocx(await lidos.get(nome))).blocos) {
        const d = b.emTabela && /^\s*(\d{1,2})\s*\/\s*(\d{1,2})/.exec(b.celulas[0] || "");
        if (d) tipos.set(chave(data(ano, +d[2], +d[1])), (b.celulas[3] || "").trim());
      }
    } catch { /* já está em m.problemas */ }
  }
  const eventos = new Map();
  for (const [k, l] of m.linhas) {
    const e = classificar(l.nome, l.observacoes, tipos.get(k) || "");
    if (e) eventos.set(k, e);
  }
  return { marcacoes: m, eventos, listadas: new Set(m.linhas.keys()), anos, problemas: m.problemas, topo };
}

/** Uma linha do documento: null se estiver livre; senão { estado: "marcado"|"pre"|"fecho", nome, casamento, obs }. */
export function classificar(nome, observacoes, tipo) {
  const obs = /^feriado|^carnaval/i.test(observacoes) ? "" : observacoes;
  const n = normalizar(nome);
  if (!n) return /reserva|ocupad|fechad/.test(normalizar(observacoes)) ? { estado: "fecho", nome: observacoes, casamento: false, obs: "" } : null;
  if (/^pre[- ]?reserva/.test(n)) return { estado: "pre", nome: nome.replace(/^pr[eé][- ]?reserva\s*[-:·]?\s*/i, "") || "sem nome", casamento: false, obs };
  if (/^(ferias|provas?|fechad|encerrad|obras)\b/.test(n)) return { estado: "fecho", nome: nome === nome.toUpperCase() ? nome[0] + nome.slice(1).toLowerCase() : nome, casamento: false, obs };
  const t = normalizar(tipo);
  return { estado: "marcado", nome, tipo, casamento: !t || t.includes("casamento"), obs };
}

/** Vê as pastas dos eventos a partir de "hoje". Devolve Map(chave -> { nomes: [..], ficha, sinal }), ou null se não houver pasta 03. */
export async function lerPastas(topo, anos, hoje) {
  const p03 = numerada(topo, "03");
  if (!p03) return null;
  const r = new Map(), fila = [];
  for (const ano of (await p03.filhos()).filter((x) => x.pasta && anos.includes(+x.nome)))
    for (const p of await ano.filhos()) {
      const k = p.pasta && (/^\d{4}-\d\d-\d\d/.exec(p.nome) || [])[0];
      if (k && paraData(k) >= hoje) fila.push([k, p]);
    }
  async function trabalhador() {
    for (let x; (x = fila.shift());) {
      const [k, p] = x, nomes = (await p.filhos()).filter((f) => !f.pasta).map((f) => f.nome);
      const v = r.get(k) || { nomes: [], ficha: false, sinal: false };
      v.nomes.push(p.nome.slice(10).trim());
      v.ficha ||= nomes.some(eFicha);
      v.sinal ||= nomes.some(eSinal);
      r.set(k, v);
    }
  }
  await Promise.all(Array.from({ length: 6 }, trabalhador));
  return r;
}

/** A ficha guardada como documento. Um email (.msg) sobre a ficha não conta: pode ser só o envio dela em branco. */
export const eFicha = (nome) => /\bficha\b/.test(normalizar(nome).replace(/_/g, " ")) && /\.(docx?|pdf|odt)$/i.test(nome);
/** Recibo, comprovativo ou fatura do sinal (documento ou email). */
export const eSinal = (nome) => /recibo|comprovat|fatura|transferencia|^sinal\b/.test(normalizar(nome));

/** O que não bate certo entre o documento de marcações e as pastas. */
export function diferencas(cal, pastas, hoje) {
  const r = [];
  if (!pastas) return r;
  const palavras = (s) => normalizar(s).split(/[^a-z]+/).filter((x) => x.length > 1 && !["da", "de", "do", "dos"].includes(x));
  for (const [k, p] of pastas) {
    const e = cal.eventos.get(k);
    if (!e || e.estado === "fecho") r.push({ k, tipo: "semMarcacao", nome: p.nomes.join(" / ") });
    else if (!palavras(e.nome).some((x) => p.nomes.some((n) => palavras(n).includes(x)))) r.push({ k, tipo: "nomes", nome: e.nome, pasta: p.nomes.join(" / ") });
    else if (e.estado === "pre" && p.sinal) r.push({ k, tipo: "preComSinal", nome: e.nome });
  }
  for (const [k, e] of cal.eventos)
    if (e.estado === "marcado" && paraData(k) >= hoje && !pastas.has(k)) r.push({ k, tipo: "semPasta", nome: e.nome });
  return r.sort((a, b) => a.k.localeCompare(b.k));
}

// ------------------------------------------------------------------ feriados

const memoria = new Map();
/** Map(chave -> nome) dos feriados de um ano, incluindo os que dependem da Páscoa e o municipal (Ascensão, como no documento). */
export function feriados(ano) {
  if (memoria.has(ano)) return memoria.get(ano);
  const a = ano % 19, b = Math.floor(ano / 100), c = ano % 100, d = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25);
  const g = Math.floor((b - f + 1) / 3), h = (19 * a + b - d - g + 15) % 30, i = Math.floor(c / 4), k = c % 4;
  const l = (32 + 2 * e + 2 * i - h - k) % 7, m = Math.floor((a + 11 * h + 22 * l) / 451), n = h + l - 7 * m + 114;
  const mes = Math.floor(n / 31), dia = (n % 31) + 1;
  const r = new Map(), pascoa = (mais, nome) => r.set(chave(data(ano, mes, dia + mais)), nome);
  pascoa(-2, "Sexta-feira Santa"); pascoa(0, "Páscoa"); pascoa(39, "Ascensão (feriado municipal)"); pascoa(60, "Corpo de Deus");
  for (const [me, di, nome] of [[1, 1, "Ano Novo"], [4, 25, "Dia da Liberdade"], [5, 1, "Dia do Trabalhador"], [6, 10, "Dia de Portugal"],
    [8, 15, "Assunção de Nossa Senhora"], [10, 5, "Implantação da República"], [11, 1, "Todos os Santos"],
    [12, 1, "Restauração da Independência"], [12, 8, "Imaculada Conceição"], [12, 25, "Natal"]]) r.set(chave(data(ano, me, di)), nome);
  memoria.set(ano, r);
  return r;
}

/**
 * Estado de um dia: "marcado", "pre", "fecho", "livre", "nd" (fim de semana que falta no documento) ou null (não se mostra).
 * Dias úteis só se mostram se tiverem evento; livres, só os feriados colados ao fim de semana (sexta ou segunda).
 */
export function estadoDoDia(cal, d) {
  const k = chave(d), e = cal.eventos.get(k), s = d.getDay();
  if (e) return e.estado;
  if (s === 0 || s === 6) return cal.listadas.has(k) ? "livre" : "nd";
  return (s === 1 || s === 5) && feriados(d.getFullYear()).has(k) ? "livre" : null;
}

/** Contagem de casamentos num ano, ou null se não houver documento desse ano. */
export function contar(cal, ano, serve = () => true) {
  if (!cal.anos.includes(ano)) return null;
  return [...cal.eventos].filter(([k, e]) => e.casamento && +k.slice(0, 4) === ano && serve(paraData(k))).length;
}
