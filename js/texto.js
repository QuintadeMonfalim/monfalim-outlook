// Utilitários de texto e datas (português), iguais aos do programa clássico (Texto.cs, InterpretadorPedido).

/** Sem acentos ("º" -> "o", "ª" -> "a"), com o mesmo comprimento para letras acentuadas comuns. */
export function semAcentos(s) {
  if (s == null) return "";
  return String(s).replace(/º/g, "o").replace(/ª/g, "a").normalize("NFD").replace(/\p{Mn}/gu, "").normalize("NFC");
}

/** Minúsculas, sem acentos, espaços únicos (mantém pontuação). */
export function normalizar(s) {
  if (s == null) return "";
  return semAcentos(s).toLowerCase().replace(/ /g, " ").replace(/\s+/g, " ").trim();
}

/**
 * Para comparar rótulos: minúsculas, sem acentos, sem texto entre parênteses, "/" e "|" como espaço.
 * "N.º de Adultos / (Inclui os noivos)" -> "n.o de adultos"
 */
export function normalizarRotulo(s) {
  if (s == null) return "";
  return semAcentos(String(s).replace(/\([^)]*\)/g, " ")).toLowerCase().replace(/[\/| ]/g, " ").replace(/\s+/g, " ").trim();
}

/** Sim/Não no início do texto. null = não percebido. */
export function lerSimNao(s) {
  const n = normalizar(s);
  if (n.length === 0) return null;
  if (/^sim\b/.test(n)) return true;
  if (/^(nao|n\.a\.?|n\/a|-|0)(\b|$)/.test(n)) return false;
  return null;
}

export function capitalizar(s) {
  return !s ? s : s.charAt(0).toUpperCase() + s.slice(1);
}

/** Expressão regular sem distinção de maiúsculas só nesta parte: "sou a" -> "[Ss][Oo][Uu] [Aa]". */
export function ci(s) {
  return s.replace(/\p{L}/gu, (c) => {
    const u = c.toUpperCase(), l = c.toLowerCase();
    return u === l ? c : "[" + u + l + "]";
  });
}

// ------------------------------------------------------------------ datas (sempre à meia-noite, hora local)

export const MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"];
const DIAS = ["domingo", "segunda-feira", "terça-feira", "quarta-feira", "quinta-feira", "sexta-feira", "sábado"];

export function data(ano, mes, dia) { return new Date(ano, mes - 1, dia); }
export function hojeSemHoras(agora) { const d = agora || new Date(); return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
export function diasNoMes(ano, mes) { return new Date(ano, mes, 0).getDate(); }
export function mesmoDia(a, b) { return a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate(); }
export function chave(d) { return d.getFullYear() + "-" + dois(d.getMonth() + 1) + "-" + dois(d.getDate()); }
export function dois(n) { return (n < 10 ? "0" : "") + n; }
export function ddmmaaaa(d) { return dois(d.getDate()) + "/" + dois(d.getMonth() + 1) + "/" + d.getFullYear(); }
export function contem(lista, d) { return lista.some((x) => mesmoDia(x, d)); }
export function ordenarDatas(l) { return l.sort((a, b) => a - b); }

export function diaDaSemana(d) { return DIAS[d.getDay()]; }
export function nomeMes(m) { return MESES[m - 1]; }

/** "20 de março de 2027 (sábado)" */
export function dataPorExtenso(d) {
  return d.getDate() + " de " + nomeMes(d.getMonth() + 1) + " de " + d.getFullYear() + " (" + diaDaSemana(d) + ")";
}

/** "20/03/2027", "20/3/2027", "20-3-2027" ou "2027-03-20". null se não for uma data válida. */
export function lerData(s) {
  const t = (s || "").trim();
  let m = /^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/.exec(t), a, me, di;
  if (m) { di = +m[1]; me = +m[2]; a = +m[3]; }
  else if ((m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(t))) { a = +m[1]; me = +m[2]; di = +m[3]; }
  else return null;
  if (me < 1 || me > 12 || di < 1 || di > diasNoMes(a, me)) return null;
  return data(a, me, di);
}

/** Época alta: maio a outubro (Regras Monfalim, secção 1). */
export function epocaAlta(ano, mes) { return mes >= 5 && mes <= 10; }
