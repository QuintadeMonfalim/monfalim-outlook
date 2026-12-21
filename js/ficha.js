// Lê a "Ficha de Evento" (modelo Word da Quinta) por código, sem IA — igual ao LeitorFicha.cs do programa clássico.
// Procura os rótulos conhecidos nas tabelas; o valor é o texto das células seguintes até ao próximo rótulo conhecido.
// O que não perceber fica em "problemas".

import { lerDocx } from "./docx.js";
import { normalizar, normalizarRotulo, lerSimNao, diaDaSemana, ddmmaaaa, data as novaData, diasNoMes } from "./texto.js";

const MESES_FICHA = ["janeiro", "fevereiro", "marco", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"];

const ROTULOS = [
  ["evento", "evento", true, "Evento"],
  ["data", "data", true, "Data"],
  ["nome1", "nome 1", true, "Nome 1"],
  ["nome2", "nome 2", true, "Nome 2"],
  ["email", "e-mail", true, "E-mail"],
  ["email", "email", true, "E-mail"],
  ["adultos", "n.o de adultos", false, "N.º de adultos"],
  ["criancas50", "n.o de criancas a 50%", false, "N.º de crianças a 50%"],
  ["criancas0", "n.o de criancas a 0%", false, "N.º de crianças a 0%"],
  ["horaextra", "hora extra", false, "Hora extra"],
  ["staff", "n.o de refeicoes staff", false, "Refeições staff"],
  ["mesas", "n.o de mesas de convidados", false, "Mesas de convidados"],
  ["baloico", "baloico de flores", false, "Baloiço de flores"],
  ["marcadores", "pratos marcadores", false, "Pratos marcadores"],
  ["almofadas", "almofada nas cadeiras", false, "Almofada nas cadeiras"],
  ["quartos", "quartos para convidados", false, "Quartos para convidados"],
  ["pagquartos", "pagamento dos quartos", false, "Pagamento dos quartos"],
  ["ementa", "ementa", true, "Ementa"],
  ["presunto", "presunto", false, "Presunto (extra)"],
  ["tiragosto", "tira-gosto", false, "Tira-gosto"],
  ["ceia", "ceia", false, "Ceia"],
  ["candybar", "candy bar", false, "Candy bar"],
  ["fogopreso", "fogo preso", false, "Fogo preso"],
  ["sparkles", "sparkles", false, "Sparkles"],
  ["vinho", "vinho", true, "Vinho"],
  ["obsextras", "observacoes extras", false, "Observações/extras"],
].map(([chave, texto, exato, nome]) => ({ chave, texto, exato, nome }));

function corresponde(r, n) {
  if (r.exato) return n === r.texto;
  return n === r.texto || n.startsWith(r.texto + " ") || n.startsWith(r.texto + ":");
}

function encontrar(n) {
  if (n.length === 0) return null;
  return ROTULOS.find((r) => corresponde(r, n)) || null;
}

/** Ficha vazia (todos os campos por ler = null). */
export function novaFicha() {
  return {
    ficheiro: null, tipoEventoTexto: null, eCasamento: null, data: null, diaSemanaEscrito: null,
    nome1: null, nome2: null, emails: [],
    convidadosFinal: null, pagantesFinal: null, adultos: null, criancas50: null, criancasGratis: null, cadeirasBebe: null,
    ementa: null, ceiaTexto: null, tiraGosto: null, tiraGostoTexto: null, presunto: null, candyBar: null, fogoPreso: null,
    sparkles: null, baloico: null, pratosMarcadores: null, pratosMarcadoresTexto: null, almofadas: null, almofadasTexto: null,
    horaExtra: null, horaExtraTexto: null, refeicoesStaff: null, quartosConvidados: null, quartosTexto: null, camasExtra: null,
    quartosPagosPelosNoivos: null, cerimoniaCivil: null, vinhoTexto: null, observacoesExtras: null,
    campos: [], problemas: [], avisos: [],
  };
}

/** Lê a ficha de um .docx (ArrayBuffer). */
export async function lerFicha(buffer, nomeFicheiro) {
  const f = interpretarFicha(await lerDocx(buffer));
  f.ficheiro = nomeFicheiro;
  return f;
}

/** doc = resultado de lerDocx. */
export function interpretarFicha(doc) {
  const f = novaFicha();
  const valores = new Map();

  for (const b of doc.blocos) {
    if (!b.emTabela) continue;
    let atual = null, partes = null;
    for (const celula of b.celulas) {
      const r = encontrar(normalizarRotulo(celula));
      if (r) {
        guardar(f, valores, atual, partes);
        atual = r;
        partes = [];
      } else if (atual && celula.trim().length > 0) {
        partes.push(celula.trim());
      }
    }
    guardar(f, valores, atual, partes);
  }

  interpretar(f, valores);
  lerTotais(f, doc);
  verificar(f, valores);
  return f;
}

function guardar(f, valores, r, partes) {
  if (!r) return;
  const v = partes.join(" | ");
  if (!valores.has(r.chave)) valores.set(r.chave, []);
  valores.get(r.chave).push(v);
  f.campos.push({ rotulo: r.nome, valor: v });
}

function primeiro(v, chave) { const l = v.get(chave); return l && l.length ? l[0] : null; }

function primeiroQueNaoSejaHora(v, chave) {
  const l = v.get(chave);
  if (!l) return null;
  return l.find((s) => !/^\d{1,2}\s*[h:]\s*\d{0,2}$/.test(s.trim())) ?? null;
}

function limpo(s) { return s == null ? null : s.trim(); }

function inteiro(s) {
  if (s == null) return null;
  const m = /\d+/.exec(s);
  return m ? parseInt(m[0], 10) : null;
}

function interpretar(f, v) {
  f.tipoEventoTexto = primeiro(v, "evento");
  if (f.tipoEventoTexto != null) {
    const n = normalizar(f.tipoEventoTexto);
    if (n.includes("casamento")) f.eCasamento = true;
    else if (n.includes("batizado") || n.includes("baptizado")) f.eCasamento = false;
  }

  const dt = primeiro(v, "data");
  if (dt != null) {
    let m = /(\d{1,2})\s*[\/.-]\s*(\d{1,2})\s*[\/.-]\s*(\d{4})/.exec(dt);
    // Também por extenso: "28 Novembro 2026", "28 de novembro de 2026"
    if (!m) {
      const x = /(\d{1,2})\s*(?:de\s+)?(janeiro|fevereiro|marco|abril|maio|junho|julho|agosto|setembro|outubro|novembro|dezembro)\s*(?:de\s+)?(\d{4})/.exec(normalizar(dt));
      if (x) m = [x[0], x[1], String(MESES_FICHA.indexOf(x[2]) + 1), x[3]];
    }
    if (m) {
      const a = +m[3], me = +m[2], di = +m[1];
      if (me >= 1 && me <= 12 && di >= 1 && di <= diasNoMes(a, me)) f.data = novaData(a, me, di);
      else f.problemas.push("Data inválida: \"" + dt + "\".");
    }
    const dia = /\[([^\]]+)\]/.exec(dt);
    if (dia) f.diaSemanaEscrito = dia[1].trim();
  }

  f.nome1 = limpo(primeiro(v, "nome1"));
  f.nome2 = limpo(primeiro(v, "nome2"));
  for (const e of v.get("email") || []) {
    for (const m of e.matchAll(/[\w.+-]+@[\w-]+(\.[\w-]+)+/g)) f.emails.push(m[0]);
  }

  f.adultos = inteiro(primeiro(v, "adultos"));
  f.criancas50 = inteiro(primeiro(v, "criancas50"));
  f.criancasGratis = inteiro(primeiro(v, "criancas0"));
  f.refeicoesStaff = inteiro(primeiro(v, "staff"));
  f.quartosTexto = limpo(primeiro(v, "quartos"));
  const qt = f.quartosTexto || "";
  const camas = /camas? extra\s*:?\s*(\d+)/.exec(normalizar(qt));
  if (camas) f.camasExtra = parseInt(camas[1], 10);
  // Só o que está antes de "Camas extra" conta para o n.º de quartos.
  const pc = normalizar(qt).indexOf("cama");
  const antes = pc > 0 ? qt.slice(0, pc) : qt;
  const nums = antes.match(/\d+/g) || [];
  // Vários números = a linha ficou por preencher ("Não / 1 / 2 / 3 / 4"): não se sabe (pergunta-se).
  if (nums.length === 1) f.quartosConvidados = parseInt(nums[0], 10);
  else if (nums.length === 0 && lerSimNao(antes.replace(/^[ \/|]+|[ \/|]+$/g, "")) === false) f.quartosConvidados = 0;
  else if (nums.length > 1) f.problemas.push("Quartos para convidados: a linha tem várias opções (\"" + antes.trim() + "\"). Confirme quantos quartos.");
  const pq = normalizar(primeiro(v, "pagquartos") || "");
  if (pq.includes("noivos") && !pq.includes("convidados")) f.quartosPagosPelosNoivos = true;
  else if (pq.includes("convidados") && !pq.includes("noivos")) f.quartosPagosPelosNoivos = false;
  if (f.tipoEventoTexto != null) {
    const ev = normalizar(f.tipoEventoTexto);
    if (ev.includes("civil") && !ev.includes("religioso")) f.cerimoniaCivil = true;
    else if (ev.includes("religioso") && !ev.includes("civil")) f.cerimoniaCivil = false;
  }

  const mesas = primeiro(v, "mesas");
  if (mesas != null) {
    const nm = normalizar(mesas), pos = nm.indexOf("cadeiras de bebe");
    if (pos >= 0) {
      let soma = 0;
      for (const m of nm.slice(pos).matchAll(/(\d+)\s+na mesa/g)) soma += parseInt(m[1], 10);
      f.cadeirasBebe = soma;
    }
  }

  f.ementa = limpo(primeiro(v, "ementa"));
  // "Ceia" também aparece nos horários (ex.: "Ceia | 00h30"): ignorar valores que são horas.
  f.ceiaTexto = limpo(primeiroQueNaoSejaHora(v, "ceia"));
  f.tiraGostoTexto = limpo(primeiro(v, "tiragosto"));
  f.tiraGosto = lerSimNao(f.tiraGostoTexto);
  f.presunto = lerSimNao(primeiro(v, "presunto"));
  f.candyBar = lerSimNao(primeiro(v, "candybar"));
  f.fogoPreso = lerSimNao(primeiro(v, "fogopreso"));
  f.sparkles = lerSimNao(primeiro(v, "sparkles"));
  f.baloico = lerSimNao(primeiro(v, "baloico"));
  f.pratosMarcadoresTexto = limpo(primeiro(v, "marcadores"));
  f.pratosMarcadores = lerSimNao(f.pratosMarcadoresTexto);
  f.almofadasTexto = limpo(primeiro(v, "almofadas"));
  f.almofadas = lerSimNao(f.almofadasTexto);
  f.horaExtraTexto = limpo(primeiro(v, "horaextra"));
  f.horaExtra = lerSimNao(f.horaExtraTexto);
  f.vinhoTexto = limpo(primeiro(v, "vinho"));
  f.observacoesExtras = limpo(primeiro(v, "obsextras"));
}

function lerTotais(f, doc) {
  for (const p of doc.paragrafos) {
    const n = normalizar(p);
    if (!n.includes("final") || !n.includes("convidados")) continue;
    const c = /(\d+)\s*convidados/.exec(n);
    if (c) f.convidadosFinal = parseInt(c[1], 10);
    const pg = /(\d+(?:[.,]\d+)?)\s*pagantes/.exec(n);   // pode ter meio: "114,5 pagantes"
    if (pg) f.pagantesFinal = pg[1].replace(",", ".");
    f.campos.unshift({ rotulo: "Totais", valor: p.trim().replace(/^N\.?º?\s*final\s*\(vinculativo\):\s*/i, "") });
    break;
  }
}

function verificar(f, v) {
  const obrigatorio = (ok, nome) => { if (!ok) f.problemas.push("Não encontrei: " + nome + "."); };
  obrigatorio(f.tipoEventoTexto != null, "Tipo de evento");
  obrigatorio(f.data != null, "Data do evento");
  obrigatorio(!!f.nome1 || !!f.nome2, "Nomes dos noivos");
  obrigatorio(f.adultos != null, "N.º de adultos");
  obrigatorio(f.criancas50 != null, "N.º de crianças a 50%");
  obrigatorio(f.criancasGratis != null, "N.º de crianças a 0%");
  obrigatorio(!!f.ementa, "Ementa");
  if (f.emails.length === 0) f.problemas.push("Não encontrei emails dos noivos na ficha.");

  if (f.tipoEventoTexto != null && f.eCasamento == null) f.problemas.push("Não percebi o tipo de evento: \"" + f.tipoEventoTexto + "\".");

  const simNao = (chave, valor, nome) => {
    if (!v.has(chave)) { f.problemas.push("Não encontrei a linha \"" + nome + "\" na ficha."); return; }
    if (valor == null) f.problemas.push("Não percebi se \"" + nome + "\" é Sim ou Não: \"" + primeiro(v, chave) + "\".");
  };
  simNao("presunto", f.presunto, "Presunto");
  simNao("candybar", f.candyBar, "Candy bar");
  simNao("fogopreso", f.fogoPreso, "Fogo preso");
  simNao("sparkles", f.sparkles, "Sparkles");
  simNao("baloico", f.baloico, "Baloiço de flores");
  simNao("marcadores", f.pratosMarcadores, "Pratos marcadores");
  simNao("almofadas", f.almofadas, "Almofada nas cadeiras");
  simNao("horaextra", f.horaExtra, "Hora extra");
  simNao("tiragosto", f.tiraGosto, "Tira-gosto");
  if (!v.has("ceia")) f.problemas.push("Não encontrei a linha \"Ceia\" na ficha.");

  if (f.data && f.diaSemanaEscrito) {
    const calculado = normalizar(diaDaSemana(f.data));
    const escrito = normalizar(f.diaSemanaEscrito);
    if (!calculado.startsWith(escrito.length >= 3 ? escrito.slice(0, 3) : escrito))
      f.avisos.push("A ficha diz \"" + f.diaSemanaEscrito + "\", mas " + ddmmaaaa(f.data) + " é " + calculado + ".");
  }

  if (f.adultos != null && f.criancas50 != null && f.criancasGratis != null && f.convidadosFinal != null) {
    const soma = f.adultos + f.criancas50 + f.criancasGratis;
    if (soma !== f.convidadosFinal)
      f.avisos.push("Convidados: a ficha diz " + f.convidadosFinal + ", mas " + f.adultos + " adultos + " + f.criancas50 + " + " + f.criancasGratis + " crianças = " + soma + ".");
  }
}
