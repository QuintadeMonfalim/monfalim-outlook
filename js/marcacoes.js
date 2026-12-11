// Documento de marcações (ex.: "Marcacoes_2027_Quinta_de_Monfalim.docx"), igual a Marcacoes.cs do programa clássico.
// Cada mês é uma tabela: Data | Noivos / Evento | Angariação | Tipo | Contacto | Estado | Observações.
//  - linha com nome (evento, pré-reserva, provas de catering, férias) = ocupada;
//  - linha sem nada = livre no documento;
//  - data que não está no documento, ou ano sem documento = não sei (pergunta-se ao funcionário).

import { normalizar, data, diasNoMes, chave } from "./texto.js";
import { lerDocx } from "./docx.js";

export const Estado = { Livre: "livre", Ocupada: "ocupada", NaoListada: "naolistada", SemDocumento: "semdocumento" };

export class Marcacoes {
  constructor() {
    this.linhas = new Map();          // "aaaa-mm-dd" -> { nome, observacoes, fonte }
    this.documentoDoAno = new Map();  // ano -> nome do ficheiro
    this.problemas = [];
  }

  /**
   * Lê todos os documentos "Marcações AAAA" (.docx) de uma lista de ficheiros da pasta.
   * @param ficheiros [{ nome, modificado: Date, ler: async () => ArrayBuffer }]
   */
  static async lerFicheiros(ficheiros) {
    const m = new Marcacoes();
    const porAno = new Map();
    for (const f of ficheiros) {
      if (f.nome.startsWith("~$") || !/\.docx$/i.test(f.nome)) continue;
      if (!normalizar(f.nome).includes("marcac")) continue;
      const a = /(20\d\d)/.exec(f.nome);
      if (!a) continue;
      const ano = +a[1];
      const outro = porAno.get(ano);
      if (outro) {
        m.problemas.push("Há mais do que um documento de marcações de " + ano + " (" + outro.nome + ", " + f.nome + "). Usei o mais recente.");
        if (outro.modificado >= f.modificado) continue;
      }
      porAno.set(ano, f);
    }
    for (const [ano, f] of porAno) {
      try { m.lerDocumento(await lerDocx(await f.ler()), ano, f.nome); }
      catch (e) { m.problemas.push("Não consegui ler " + f.nome + ": " + e.message); }
    }
    return m;
  }

  lerDocumento(doc, ano, nomeFicheiro) {
    this.documentoDoAno.set(ano, nomeFicheiro);
    let n = 0;
    for (const b of doc.blocos) {
      if (!b.emTabela || b.celulas.length < 2) continue;
      const d = /^\s*(\d{1,2})\s*\/\s*(\d{1,2})/.exec(b.celulas[0] || "");
      if (!d) continue;
      const dia = +d[1], mes = +d[2];
      if (mes < 1 || mes > 12 || dia < 1 || dia > diasNoMes(ano, mes)) {
        this.problemas.push(nomeFicheiro + ": data inválida \"" + b.celulas[0] + "\".");
        continue;
      }
      this.linhas.set(chave(data(ano, mes, dia)), {
        nome: (b.celulas[1] || "").trim(),
        observacoes: b.celulas.length >= 7 ? (b.celulas[6] || "").trim() : "",
        fonte: nomeFicheiro,
      });
      n++;
    }
    if (n === 0) this.problemas.push(nomeFicheiro + ": não encontrei nenhuma linha de datas.");
  }

  temAno(ano) { return this.documentoDoAno.has(ano); }

  /** { data, estado, registo, fonte } — o registo é só para o ecrã; nunca vai para o email. */
  consultar(d) {
    const i = { data: d, estado: null, registo: "", fonte: null };
    const doc = this.documentoDoAno.get(d.getFullYear());
    if (!doc) { i.estado = Estado.SemDocumento; i.registo = "Não há documento de marcações de " + d.getFullYear() + "."; return i; }
    i.fonte = doc;
    const l = this.linhas.get(chave(d));
    if (!l) { i.estado = Estado.NaoListada; i.registo = "Esta data não aparece no documento de marcações."; return i; }
    const reservaNasObs = /reserva|ocupad|fechad/.test(normalizar(l.observacoes));
    if (l.nome.length > 0 || reservaNasObs) {
      i.estado = Estado.Ocupada;
      i.registo = [l.nome, l.observacoes].filter((x) => x.length > 0).join(" · ");
    } else {
      i.estado = Estado.Livre;
      i.registo = "Sem evento registado" + (l.observacoes.length > 0 ? " (" + l.observacoes + ")" : "") + ".";
    }
    return i;
  }

  /** Datas (a partir de "desde") cuja linha tem todos estes nomes (ex.: "Rebeca", "João"). */
  procurarNomes(nomes, desde) {
    const r = [];
    if (!nomes || nomes.length === 0) return r;
    for (const [k, l] of this.linhas) {
      const [a, me, di] = k.split("-").map(Number);
      const d = data(a, me, di);
      if (d < desde || l.nome.length === 0) continue;
      const n = " " + normalizar(l.nome).replace(/[^a-z0-9]+/g, " ") + " ";
      if (nomes.every((x) => n.includes(" " + normalizar(x) + " "))) r.push(d);
    }
    return r.sort((a, b) => a - b);
  }

  /** Sábados e domingos livres no documento, nesse mês, depois de "desde". dias = [6] / [0] / null (ambos). */
  finsDeSemanaLivres(ano, mes, desde, dias) {
    const r = [];
    if (!this.temAno(ano)) return r;
    for (let d = 1; d <= diasNoMes(ano, mes); d++) {
      const dt = data(ano, mes, d);
      if (dt <= desde) continue;
      const s = dt.getDay();
      if (s !== 6 && s !== 0) continue;
      if (dias && dias.length > 0 && !dias.includes(s)) continue;
      if (this.consultar(dt).estado === Estado.Livre) r.push(dt);
    }
    return r;
  }
}
