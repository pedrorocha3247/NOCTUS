/**
 * Remessas e Conversão de Arquivos — NOCTUS (28/12/2026).
 *
 * As regras vieram do conferencia.app, escrito em Python. Estes são os pontos em que o Python e o JavaScript
 * se comportam diferente (arredondamento, espaços, quebras de linha, número virando texto). Ficam aqui, num
 * lugar só, para o resultado sair igual ao do sistema original.
 */
const ESPACO = "[\\s\\x1c-\\x1f\\x85]";
const RE_PONTAS = new RegExp(`^${ESPACO}+|${ESPACO}+$`, "g");
/** str.strip() */
export const strip = (s) => String(s).replace(RE_PONTAS, "");

/** str.splitlines() */
export function splitlines(s) {
  const l = String(s).split(/\r\n|[\n\r\x0b\x0c\x1c-\x1e\x85\u2028\u2029]/);
  if (l[l.length - 1] === "") l.pop();
  return l;
}

/** int(round(x)): meio arredonda para o par */
export function arredondar(x) {
  const f = Math.floor(x), d = x - f;
  if (d < 0.5) return f;
  if (d > 0.5) return f + 1;
  return f % 2 === 0 ? f : f + 1;
}

/** round(x, 2) */
export function round2(x) {
  if (Number.isInteger(x * 8) && !Number.isInteger(x * 4)) return arredondar(x * 100) / 100;   // empate exato (…,125)
  return Number(x.toFixed(2));
}

/** str(v) de um número: ponto flutuante inteiro leva ".0" */
export function textoNumero(v, comoFloat = true) {
  if (Number.isInteger(v) && Math.abs(v) < 1e16) return comoFloat ? `${v}.0` : String(v);
  let s = String(v);
  if (/e/.test(s)) return s.replace(/e([+-])(\d)$/, "e$10$2");
  if (v !== 0 && Math.abs(v) < 1e-4) s = v.toExponential().replace(/e([+-])(\d)$/, "e$10$2");
  return s;
}

/** Compara textos pela ordem dos códigos, como o Python (localeCompare mudaria a ordem). */
export const ordem = (a, b) => (a < b ? -1 : a > b ? 1 : 0);
