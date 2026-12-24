// Definições da Quinta usadas no email das contas (IBAN, CC, contacto dos extras, preço do presunto, feriados extra).
// Lidas do mesmo "monfalim.ini" do programa clássico, no SharePoint ("99. Automatismos\Programa"):
// assim há um só sítio para mudar, e nada disto fica no GitHub.

import { lerDecimal } from "./decimal.js";
import { numerada } from "./fonte.js";
import { lerData } from "./texto.js";

/** topo = itens da raiz do SharePoint (Gestão - Documentos). Devolve a configuração (com problemas, se não a encontrar). */
export async function lerConfiguracao(topo) {
  const cfg = { iban: null, contactoExtras: null, equipaCC: [], equipa: [], naoClientes: [], precoPresunto: null, feriadosExtra: [], problemas: [] };
  try {
    const p99 = numerada(topo, "99");
    const prog = p99 ? (await p99.filhos()).find((x) => x.pasta && x.nome.toLowerCase() === "programa") : null;
    const ini = prog ? (await prog.filhos()).find((x) => !x.pasta && x.nome.toLowerCase() === "monfalim.ini") : null;
    if (!ini) { cfg.problemas.push("Não encontrei o monfalim.ini em \"99. Automatismos\\Programa\" no SharePoint."); return cfg; }
    interpretarIni(new TextDecoder("utf-8").decode(await ini.ler()), cfg);
  } catch (e) {
    cfg.problemas.push("Não consegui ler o monfalim.ini: " + e.message);
  }
  return cfg;
}

export function interpretarIni(texto, cfg) {
  for (const linha of texto.replace(/^﻿/, "").split(/\r?\n/)) {
    const t = linha.trim();
    if (!t || t.startsWith("#") || t.startsWith(";")) continue;
    const i = t.indexOf("=");
    if (i <= 0) continue;
    const k = t.slice(0, i).trim().toLowerCase(), v = t.slice(i + 1).trim();
    if (k === "iban") cfg.iban = v || null;
    else if (k === "contactoextras") cfg.contactoExtras = v || null;
    else if (k === "precopresunto") {
      if (!v) continue;
      const d = lerDecimal(v.replace(",", "."));
      if (d) cfg.precoPresunto = d; else cfg.problemas.push("PrecoPresunto inválido na configuração: \"" + v + "\".");
    } else if (k === "equipacc") {
      for (const m of v.split(/[;,]/)) if (m.trim()) cfg.equipaCC.push(m.trim());
    } else if (k === "equipa" || k === "naoclientes") {
      // Só para o dashboard: endereços da equipa fora do domínio da Quinta, e fornecedores que não são clientes.
      const l = k === "equipa" ? cfg.equipa : cfg.naoClientes;
      for (const m of v.split(/[;,]/)) if (m.trim()) l.push(m.trim().toLowerCase());
    } else if (k === "feriadosextra") {
      for (const d of v.split(/[;,]/)) {
        if (!d.trim()) continue;
        const dt = /^\d{1,2}\/\d{1,2}\/\d{4}$/.test(d.trim()) ? lerData(d.trim()) : null;
        if (dt) cfg.feriadosExtra.push(dt); else cfg.problemas.push("Feriado extra inválido na configuração: \"" + d + "\" (use dd/mm/aaaa).");
      }
    }
  }
  return cfg;
}
