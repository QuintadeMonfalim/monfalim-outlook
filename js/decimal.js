// Números exatos para dinheiro (como o "decimal" do programa clássico): sem erros de vírgula flutuante.
// Guarda o valor como inteiro (BigInt) com 8 casas decimais.

const CASAS = 8;
const ESC = 10n ** BigInt(CASAS);

export class Dec {
  constructor(v) { this.v = v; }   // BigInt × 10^8

  /** De número inteiro, texto "123.45" (ponto decimal) ou Dec. */
  static de(x) {
    if (x instanceof Dec) return x;
    if (typeof x === "bigint") return new Dec(x * ESC);
    if (typeof x === "number") {
      if (Number.isInteger(x)) return new Dec(BigInt(x) * ESC);
      x = String(x);
    }
    const m = /^\s*([+-]?)(\d*)(?:\.(\d*))?\s*$/.exec(String(x));
    if (!m || (m[2] === "" && !m[3])) throw new Error("Número inválido: " + x);
    const frac = (m[3] || "").slice(0, CASAS).padEnd(CASAS, "0");
    const v = BigInt(m[2] || "0") * ESC + BigInt(frac);
    return new Dec(m[1] === "-" ? -v : v);
  }

  mais(o) { return new Dec(this.v + Dec.de(o).v); }
  menos(o) { return new Dec(this.v - Dec.de(o).v); }
  vezes(o) { return new Dec((this.v * Dec.de(o).v) / ESC); }
  divide(o) { return new Dec((this.v * ESC) / Dec.de(o).v); }
  cmp(o) { const b = Dec.de(o).v; return this.v < b ? -1 : this.v > b ? 1 : 0; }
  igual(o) { return this.cmp(o) === 0; }
  menor(o) { return this.cmp(o) < 0; }
  maior(o) { return this.cmp(o) > 0; }
  get zero() { return this.v === 0n; }
  get inteiro() { return this.v % ESC === 0n; }
  static max(a, b) { return Dec.de(a).cmp(b) >= 0 ? Dec.de(a) : Dec.de(b); }

  /** Para baixo (como Math.Floor). */
  piso() {
    const r = this.v % ESC;
    return new Dec(this.v - r - (r < 0n ? ESC : 0n));
  }

  /** Arredonda a n casas, meio para longe do zero (MidpointRounding.AwayFromZero). */
  arredondar(n) {
    const f = 10n ** BigInt(CASAS - n);
    const neg = this.v < 0n, a = neg ? -this.v : this.v;
    const q = (a + f / 2n) / f * f;
    return new Dec(neg ? -q : q);
  }
  aoCentimo() { return this.arredondar(2); }

  /** Parte inteira (trunca), como número JS. */
  get int() { return Number(this.v / ESC); }

  /** Texto com ponto decimal, sem zeros inúteis ("94.5"). */
  toString() {
    const neg = this.v < 0n, a = neg ? -this.v : this.v;
    const i = (a / ESC).toString(), f = (a % ESC).toString().padStart(CASAS, "0").replace(/0+$/, "");
    return (neg ? "-" : "") + i + (f ? "." + f : "");
  }

  // ---------------------------------------------------------------- formatação portuguesa

  /** Até `max` casas e pelo menos `min`, com "." nos milhares se `grupos`. */
  formatar(min, max, grupos) {
    const r = this.arredondar(max);
    const neg = r.v < 0n, a = neg ? -r.v : r.v;
    let i = (a / ESC).toString();
    let f = (a % ESC).toString().padStart(CASAS, "0").slice(0, max);
    while (f.length > min && f.endsWith("0")) f = f.slice(0, -1);
    if (grupos) i = i.replace(/\B(?=(\d{3})+(?!\d))/g, ".");
    return (neg ? "-" : "") + i + (f ? "," + f : "");
  }
  /** 8445.5 -> "8.445,50 €" */
  euros() { return this.formatar(2, 2, true) + " €"; }
  /** 1.4 -> "1,40" */
  duasCasas() { return this.formatar(2, 2, false); }
  /** 95 -> "95", 94.5 -> "94,5", 1500 -> "1.500" */
  numero() { return this.formatar(0, 2, true); }
}

export function dec(x) { return Dec.de(x); }

/** "1.234,56", "94,00", "2000", "1.500" -> Dec; null se não for número (como Texto.LerDecimal). */
export function lerDecimal(s) {
  if (s == null) return null;
  let t = String(s).trim().replace(/[  ]/g, "");
  if (t.length === 0) return null;
  if (t.includes(",")) t = t.replace(/\./g, "").replace(",", ".");
  else if (/^\d{1,3}(\.\d{3})+$/.test(t)) t = t.replace(/\./g, "");
  if (!/^[+-]?(\d+(\.\d*)?|\.\d+)$/.test(t)) return null;
  return Dec.de(t);
}
