// Mínimo de adultos ao sábado, lido dos documentos de regras em Word (pasta 01 e subpastas, sem "Versões Antigas").
// Frase das Regras: "Época alta: mínimo 120 adultos ao sábado / mínimo 80 adultos ao domingo".
// Se dois documentos disserem valores diferentes, não se usa nenhum (como no programa clássico).
// Fase 1: só Word. (O programa clássico também lê os PDF das ementas.)

import { normalizar } from "./texto.js";
import { lerDocx } from "./docx.js";

/** ficheiros: [{ nome, ler }] já sem arquivo. Devolve { alta: n|null, baixa: n|null, problemas: [] }. */
export async function minimosSabado(ficheiros) {
  const vistos = { alta: new Set(), baixa: new Set() };
  const problemas = [];
  for (const f of ficheiros) {
    if (f.nome.startsWith("~$") || !/\.docx$/i.test(f.nome)) continue;
    const n = normalizar(f.nome);
    if (n.startsWith("mail") || n.includes(" mail ") || n.includes("bapti") || n.includes("batiz")) continue;
    try {
      const doc = await lerDocx(await f.ler());
      for (const l of doc.paragrafos) {
        const m = /^epoca (alta|baixa): minimo (\d+) adultos ao sabado\s*\/\s*minimo (\d+) adultos ao domingo/.exec(normalizar(l));
        if (m) vistos[m[1]].add(+m[2]);
      }
    } catch (e) { problemas.push("Não consegui ler " + f.nome + ": " + e.message); }
  }
  const um = (s) => s.size === 1 ? [...s][0] : null;
  for (const ep of ["alta", "baixa"]) if (vistos[ep].size > 1) problemas.push("Os documentos de regras têm mínimos de sábado diferentes para a época " + ep + ".");
  return { alta: um(vistos.alta), baixa: um(vistos.baixa), problemas };
}
